#Requires -Version 5.1
<#
.SYNOPSIS
    Génère un rapport HTML des activations de produits Microsoft sur un serveur KMS.

.DESCRIPTION
    Lit les évènements d'activation (ID 12290) du journal « Key Management Service » d'un serveur KMS,
    conserve un historique sur la durée voulue (180 jours par défaut) et génère un rapport HTML
    avec le module PSWriteHTML :
      - Liste    : dernière demande de chaque poste pour chaque produit ;
      - Graph    : postes distincts par jour et par catégorie de produit, total par produit ;
      - Doublons : CMID partagés par plusieurs postes (clones non généralisés).

    Les postes sont comptés par nom (FQDN) et non par CMID : des postes clonés sans
    « sysprep /generalize » partagent le même CMID et seraient comptés une seule fois.

    Fichiers utilisés dans -DataPath (dossier du script par défaut) :
      AppsId.csv               Liste des produits (Activation ID, nom, catégorie, fin de support). Fourni.
      KMS_All.csv              Historique de toutes les demandes sur la période de rétention.
      KMS_Activations.csv      Dernière demande par poste et par produit.

.PARAMETER KMSHost
    Nom du serveur KMS dont le journal est lu (défaut : localhost).

.PARAMETER RetentionPeriod
    Durée de conservation de l'historique, en jours (défaut : 180, durée de validité d'une activation KMS).

.PARAMETER WarningLicence
    Nombre de jours avant la fin du support à partir duquel un produit apparaît en orange (défaut : 365).

.PARAMETER DailyAct
    Nombre de jours affichés sur le graphique journalier (défaut : 90).

.PARAMETER RapportHTML
    Chemin du rapport HTML généré (défaut : kms.html dans le dossier du script).

.PARAMETER DataPath
    Dossier des fichiers CSV (défaut : dossier du script).

.PARAMETER Offline
    Intègre les scripts et feuilles de style dans le rapport (consultation sans accès Internet).
    Le fichier est alors plus volumineux. Par défaut, ils sont chargés depuis un CDN.

.PARAMETER EventLogFile
    Lit les évènements dans un fichier .evtx exporté du journal « Key Management Service »
    au lieu du journal du serveur -KMSHost (analyse depuis un autre poste).

.PARAMETER SkipCollection
    Ne lit pas le journal d'évènements : régénère le rapport à partir des CSV existants (tests).

.EXAMPLE
    .\Get-KMSRepport.ps1

.EXAMPLE
    .\Get-KMSRepport.ps1 -KMSHost kms01 -DailyAct 30 -RapportHTML 'D:\Rapports\kms.html'

.NOTES
    FileName :      Get-KMSRepport.ps1
    Auteur :        Alexis Texier (Nantes Université)
    Contact :       alexis.texier@univ-nantes.fr
    Créé :          23/04/2025
    Mise à jour :   11/12/2026
    Prérequis :     Windows PowerShell 5.1 ou PowerShell 7, module PSWriteHTML (1.45.0 recommandé),
                    droit de lecture sur le journal « Key Management Service » du serveur KMS.

    Historique des versions :
    1.0.0 - (23/04/2025) Version initiale
    1.0.1 - (29/04/2025) On ne garde que la dernière activation par catégorie de produit dans le rapport HTML
    1.1.0 - (12/05/2025) Corrige le calcul du nombre d'activations par produit
                         Coloration du nom du produit en fonction de la date de fin de support
                         Choix du nombre de jours à conserver pour le graph d'activations journalières
    1.1.1 - (22/05/2025) Correction du tri sur les colonnes de dates
    1.2.0 - (05/06/2025) Ajout de la gestion des erreurs courantes dans le rapport HTML
    2.0.0 - (11/12/2026) Lecture des champs de l'évènement (EventData) au lieu du texte du message :
                         fonctionne quelle que soit la langue et même si le message ne peut pas être affiché (issue #1)
                         Date de l'évènement = heure du serveur KMS (TimeCreated) et non l'horloge du client
                         Historique cumulatif de toutes les demandes sur la période de rétention (KMS_All.csv,
                         lecture incrémentale du journal) ; graph journalier alimenté depuis cet historique
                         Détection des CMID dupliqués et onglet Doublons CMID (Olivier SCHMIDT, Université Paris 1 Panthéon-Sorbonne)
                         Postes comptés par FQDN et non par CMID (les clones partagent un CMID)
                         Dernière demande par poste et par produit (et non plus par catégorie)
                         Graph journalier : postes distincts par jour (un poste en échec réessaie toutes les 2 h)
                         Doublons CMID calculés sur le CMID actuel de chaque poste (un poste réinstallé n'est plus signalé)
                         Dates futures (horloge client) écartées
                         Paramètres en ligne de commande, cartes de synthèse, section des produits inactifs
                         Performances : tables de hachage au lieu de Group-Object / Where-Object imbriqués
                         Compatible PowerShell 7
#>

[CmdletBinding()]
param(
    [string]$KMSHost = 'localhost',
    [ValidateRange(1, 3650)][int]$RetentionPeriod = 180,
    [ValidateRange(0, 3650)][int]$WarningLicence = 365,
    [ValidateRange(1, 3650)][int]$DailyAct = 90,
    [string]$RapportHTML = (Join-Path $PSScriptRoot 'kms.html'),
    [string]$DataPath = $PSScriptRoot,
    [switch]$Offline,
    [string]$EventLogFile,
    [switch]$SkipCollection
)

$ErrorActionPreference = 'Stop'
$Culture = [System.Globalization.CultureInfo]::InvariantCulture
$DateFormat = 'dd/MM/yyyy HH:mm:ss'
$LogName = 'Key Management Service'
$KmsEventId = 12290

$AppsIdPath = Join-Path $DataPath 'AppsId.csv'
$AllCsvPath = Join-Path $DataPath 'KMS_All.csv'
$ActivationsCsvPath = Join-Path $DataPath 'KMS_Activations.csv'
###############
## Fonctions ##
###############

function Write-Log {
    param([string]$Message, [ValidateSet('INFO', 'WARN', 'ERROR')][string]$Level = 'INFO')
    $color = switch ($Level) { 'WARN' { 'Yellow' } 'ERROR' { 'Red' } default { 'Green' } }
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')][$Level] $Message" -ForegroundColor $color
}

function Get-ClientKey {
    # Clé d'un poste : FQDN en minuscules, sans point final.
    param([AllowNull()][string]$Fqdn)
    return ([string]$Fqdn).Trim().TrimEnd('.').ToLowerInvariant()
}

function ConvertFrom-KmsEvent {
    <#
    .SYNOPSIS
        Convertit un évènement KMS 12290 en objet.

    .DESCRIPTION
        Les champs sont lus dans les données de l'évènement (EventData) et non dans le texte du message :
        le message dépend de la langue du système et peut être illisible si la description de l'évènement
        n'est pas disponible (« La description de l'ID d'évènement 12290 est introuvable »).
        Données : [0] tous les champs séparés par des virgules, puis [1] code résultat, [2] seuil d'activation,
        [3] nom DNS du client, [4] CMID, [5] horodatage du client, [6] VM, [7] état de licence,
        [8] durée de validité en minutes, [9] Activation ID.
    #>
    param([Parameter(Mandatory)]$EventRecord)

    $values = @($EventRecord.Properties | ForEach-Object { [string]$_.Value })
    if ($values.Count -ge 10) {
        $fields = $values[1..9]
    } elseif ($values.Count -ge 1 -and @($values[0] -split ',').Count -ge 9) {
        $fields = @($values[0] -split ',')
    } else {
        return $null
    }
    $fields = @($fields | ForEach-Object { ([string]$_).Trim() })

    # Heure du serveur KMS. L'horodatage du client ([5]) peut être faux (horloge décalée, dates en 2046...).
    $date = if ($EventRecord.TimeCreated) {
        [datetime]$EventRecord.TimeCreated
    } else {
        [datetime]::ParseExact($fields[4], 'yyyy/MM/dd HH:mm', $Culture)
    }
    # Les secondes et fractions sont tronquées pour que la date relue depuis le CSV soit identique.
    $date = $date.AddTicks(-($date.Ticks % [TimeSpan]::TicksPerSecond))

    [PSCustomObject]@{
        Result     = $fields[0]
        MinAct     = $fields[1]
        FQDN       = $fields[2]
        CMID       = $fields[3]
        Date       = $date
        VM         = $fields[5]
        State      = $fields[6]
        Expiration = $fields[7]
        AppId      = $fields[8]
    }
}

function Get-KmsEvents {
    <#
    .SYNOPSIS
        Lit les évènements 12290 depuis le journal d'un serveur KMS ou depuis un fichier .evtx.
    .NOTES
        EventLogReader ne met pas en forme le texte des messages, contrairement à Get-WinEvent :
        la lecture est plus rapide et ne dépend pas de la description de l'évènement.
    #>
    param(
        [string]$ComputerName = 'localhost',
        [string]$Path,
        [Parameter(Mandatory)][datetime]$StartTime
    )
    $since = $StartTime.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss.fffZ', $Culture)
    $xpath = "*[System[(EventID=$KmsEventId) and TimeCreated[@SystemTime>='$since']]]"
    if ($Path) {
        $query = [System.Diagnostics.Eventing.Reader.EventLogQuery]::new($Path, [System.Diagnostics.Eventing.Reader.PathType]::FilePath, $xpath)
        $source = $Path
    } else {
        $query = [System.Diagnostics.Eventing.Reader.EventLogQuery]::new($LogName, [System.Diagnostics.Eventing.Reader.PathType]::LogName, $xpath)
        if ($ComputerName -notin @('localhost', '127.0.0.1', '.', $env:COMPUTERNAME)) {
            $query.Session = [System.Diagnostics.Eventing.Reader.EventLogSession]::new($ComputerName)
        }
        $source = "journal '$LogName' sur $ComputerName"
    }

    $result = [System.Collections.Generic.List[object]]::new()
    $ignored = 0
    $reader = $null
    try {
        $reader = [System.Diagnostics.Eventing.Reader.EventLogReader]::new($query)
        while ($null -ne ($evt = $reader.ReadEvent())) {
            try {
                $item = ConvertFrom-KmsEvent -EventRecord $evt
            } catch {
                $item = $null
            } finally {
                $evt.Dispose()
            }
            if ($item) { $result.Add($item) } else { $ignored++ }
        }
    } catch {
        throw "Lecture impossible ($source) : $($_.Exception.Message)"
    } finally {
        if ($reader) { $reader.Dispose() }
    }
    if ($ignored -gt 0) { Write-Log "$ignored évènement(s) au format inattendu ignoré(s)" -Level WARN }
    Write-Log "$($result.Count) évènement(s) lu(s) depuis le $($StartTime.ToString($DateFormat, $Culture))"
    return $result.ToArray()
}

function Import-KmsCsv {
    # Importe un historique CSV et convertit les dates. Les lignes illisibles sont ignorées.
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return @() }
    $rows = [System.Collections.Generic.List[object]]::new()
    $ignored = 0
    foreach ($row in (Import-Csv -LiteralPath $Path -Encoding UTF8)) {
        try {
            $row.Date = [datetime]::ParseExact($row.Date, $DateFormat, $Culture)
            $rows.Add($row)
        } catch {
            $ignored++
        }
    }
    if ($ignored -gt 0) { Write-Log "$(Split-Path $Path -Leaf) : $ignored ligne(s) à la date illisible ignorée(s)" -Level WARN }
    return $rows.ToArray()
}

function Export-KmsCsv {
    param([Parameter(Mandatory)][AllowEmptyCollection()][object[]]$InputObject, [Parameter(Mandatory)][string]$Path)
    $InputObject |
        Select-Object Result, MinAct, FQDN, CMID, @{ N = 'Date'; E = { ([datetime]$_.Date).ToString($DateFormat, $Culture) } }, VM, State, Expiration, AppId |
        Export-Csv -LiteralPath $Path -NoTypeInformation -Force -Encoding UTF8
}

#########################
## Module PSWriteHTML  ##
#########################

$RecommendedPSWriteHTML = [version]'1.45.0'
$installed = Get-Module -ListAvailable -Name PSWriteHTML | Sort-Object Version -Descending | Select-Object -First 1
if (-not $installed) {
    Write-Log 'Installation du module PSWriteHTML'
    Install-Module -Name PSWriteHTML -MinimumVersion $RecommendedPSWriteHTML -Scope AllUsers -Force
} elseif ($installed.Version -lt $RecommendedPSWriteHTML) {
    Write-Log "PSWriteHTML $($installed.Version) installé, $RecommendedPSWriteHTML recommandé : Update-Module PSWriteHTML" -Level WARN
}
Import-Module PSWriteHTML -Force

#######################
## Liste des produits ##
#######################

Write-Log 'Chargement de la liste des produits'
if (-not (Test-Path -LiteralPath $AppsIdPath)) { throw "Fichier introuvable : $AppsIdPath" }
$today = Get-Date
$AppById = @{}
foreach ($app in (Import-Csv -LiteralPath $AppsIdPath -Encoding UTF8)) {
    if ([string]::IsNullOrWhiteSpace($app.AppId)) { continue }
    $eol = ''
    try {
        $eolDate = [datetime]::ParseExact($app.EOL.Trim(), 'dd/MM/yyyy', $Culture)
        if ($today -ge $eolDate) { $eol = 'critical' }
        elseif ($eolDate -le $today.AddDays($WarningLicence)) { $eol = 'warning' }
    } catch {
        Write-Log "AppsId.csv : date de fin de support illisible pour '$($app.Nom)'" -Level WARN
    }
    $AppById[$app.AppId.Trim().ToLowerInvariant()] = [PSCustomObject]@{ Nom = $app.Nom; CAT = $app.CAT; EOL = $eol }}

function Get-AppInfo {
    param([string]$AppId)
    $id = ([string]$AppId).Trim()
    $info = $AppById[$id.ToLowerInvariant()]
    if ($info) { return $info }
    return [PSCustomObject]@{ Nom = $id; CAT = 'Inconnu'; EOL = '' }
}

##############################
## Historique des demandes  ##
##############################

$now = Get-Date
$retentionStart = $now.AddDays(-$RetentionPeriod)
# Une horloge client fausse a pu produire des dates futures dans les CSV des versions précédentes.
$futureLimit = $now.AddDays(1)

Write-Log "Chargement de l'historique (KMS_All.csv)"
$existing = @(Import-KmsCsv -Path $AllCsvPath)
# Les dernières demandes (KMS_Activations.csv) complètent l'historique lors d'une mise à jour depuis une version précédente.
# Ensuite, ce sont des copies de lignes de KMS_All.csv, éliminées par le dédoublonnage.
$existing += @(Import-KmsCsv -Path $ActivationsCsvPath)

$newEvents = @()
if ($SkipCollection) {
    Write-Log 'SkipCollection : le journal des évènements n''est pas lu' -Level WARN
} else {
    $lastDate = $null
    foreach ($e in $existing) { if ($e.Date -le $now -and ($null -eq $lastDate -or $e.Date -gt $lastDate)) { $lastDate = $e.Date } }
    $startTime = if ($lastDate -and $lastDate -gt $retentionStart) { $lastDate.AddMinutes(-1) } else { $retentionStart }
    if ($EventLogFile) {
        Write-Log "Lecture du fichier $EventLogFile"
        $newEvents = @(Get-KmsEvents -Path $EventLogFile -StartTime $startTime)
    } else {
        Write-Log "Lecture du journal '$LogName' sur $KMSHost"
        $newEvents = @(Get-KmsEvents -ComputerName $KMSHost -StartTime $startTime)
    }
}

$future = @($existing | Where-Object { $_.Date -gt $futureLimit }).Count
if ($future -gt 0) { Write-Log "$future demande(s) datée(s) dans le futur écartée(s) (horloge client)" -Level WARN }

# Dédoublonnage : la relecture du journal chevauche la précédente d'une minute.
$seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$history = [System.Collections.Generic.List[object]]::new()
foreach ($e in ($existing + $newEvents)) {
    if ($e.Date -lt $retentionStart -or $e.Date -gt $futureLimit) { continue }
    $key = '{0}|{1}|{2}|{3}|{4}' -f $e.CMID, (Get-ClientKey $e.FQDN), $e.Date.ToString('yyyyMMddHHmmss', $Culture), ([string]$e.AppId).Trim(), $e.Result
    if ($seen.Add($key)) { $history.Add($e) }
}
$AllHistory = @($history | Sort-Object -Property Date)
Write-Log "Historique : $($AllHistory.Count) demande(s) sur $RetentionPeriod jours ($($newEvents.Count) lue(s) dans le journal)"
if ($AllHistory.Count -eq 0) { throw "Aucune demande d'activation : rien à publier." }
Export-KmsCsv -InputObject $AllHistory -Path $AllCsvPath

## Enrichissement : poste, produit, catégorie
$Entries = foreach ($e in $AllHistory) {
    $app = Get-AppInfo $e.AppId
    [PSCustomObject]@{
        Client = Get-ClientKey $e.FQDN
        Source = $e
        Date   = $e.Date
        Nom    = $app.Nom
        CAT    = $app.CAT
        EOL    = $app.EOL
    }
}
$Entries = @($Entries | Where-Object { $_.Client })

#######################################
## Dernière demande par poste/produit ##
#######################################

Write-Log 'Dernière demande par poste et par produit'
$latest = @{}
foreach ($e in $Entries) {
    $key = $e.Client + '|' + $e.Nom
    if (-not $latest.ContainsKey($key) -or $e.Date -gt $latest[$key].Date) { $latest[$key] = $e }
}
$LatestEntries = @($latest.Values | Sort-Object -Property Date -Descending)
Export-KmsCsv -InputObject @($LatestEntries | ForEach-Object { $_.Source }) -Path $ActivationsCsvPath

$Rapport = foreach ($e in $LatestEntries) {
    $s = $e.Source
    $minutes = 0.0
    [void][double]::TryParse([string]$s.Expiration, [System.Globalization.NumberStyles]::Float, $Culture, [ref]$minutes)
    [PSCustomObject]@{
        Result     = $s.Result
        Client     = $s.FQDN
        CMID       = $s.CMID
        Produit    = $e.Nom
        Date       = $e.Date.ToString($DateFormat, $Culture)
        Expiration = $e.Date.AddMinutes($minutes).ToString($DateFormat, $Culture)
        CAT        = $e.CAT
        EOL        = $e.EOL
    }
}
$Rapport = @($Rapport)

## Total par produit
$productStats = @{}
foreach ($r in $Rapport) {
    if (-not $productStats.ContainsKey($r.Produit)) {
        $productStats[$r.Produit] = [PSCustomObject]@{ Produit = $r.Produit; OK = 0; KO = 0; Total = 0; EOL = $r.EOL }
    }
    $stat = $productStats[$r.Produit]
    if ($r.Result -eq '0x0') { $stat.OK++ } else { $stat.KO++ }
    $stat.Total++
}
$ProductCounts = @($productStats.Values | Sort-Object -Property Produit)

#####################
## Doublons CMID   ##
#####################

# CMID de la dernière demande de chaque poste, partagé par plusieurs postes.
# Un poste réinstallé change de CMID : ses anciennes demandes ne créent pas de faux doublon.
$latestByClient = @{}
foreach ($e in $Entries) {
    if ([string]::IsNullOrWhiteSpace($e.Source.CMID)) { continue }
    if (-not $latestByClient.ContainsKey($e.Client) -or $e.Date -gt $latestByClient[$e.Client].Date) { $latestByClient[$e.Client] = $e }
}
$byCmid = @{}
foreach ($e in $latestByClient.Values) {
    $cmid = $e.Source.CMID.ToLowerInvariant()
    if (-not $byCmid.ContainsKey($cmid)) { $byCmid[$cmid] = [System.Collections.Generic.List[object]]::new() }
    $byCmid[$cmid].Add($e)
}
# Une ligne par poste : filtrable et exportable (CSV, Excel) pour la correction.
$DuplicateCMID = @(
    foreach ($cmid in $byCmid.Keys) {
        $group = $byCmid[$cmid]
        if ($group.Count -lt 2) { continue }
        foreach ($e in $group) {
            [PSCustomObject]@{
                CMID                  = $cmid
                Poste                 = $e.Source.FQDN
                'Postes avec ce CMID' = $group.Count
                'Dernière demande'    = $e.Date.ToString($DateFormat, $Culture)
            }
        }
    }
) | Sort-Object -Property @{ Expression = 'Postes avec ce CMID'; Descending = $true }, CMID, Poste
$DuplicateCMID = @($DuplicateCMID)
$duplicatedCmidCount = @($DuplicateCMID | ForEach-Object { $_.CMID } | Sort-Object -Unique).Count
$duplicatedClients = $DuplicateCMID.Count
Write-Log "Doublons CMID : $duplicatedCmidCount CMID partagé(s) par $duplicatedClients poste(s)"

############################
## Graphique journalier   ##
############################

Write-Log 'Postes distincts par jour et par catégorie'
$catDisplayNames = @{
    'EXCEL_APP'      = 'Excel'
    'WORD_APP'       = 'Word'
    'POWERPOINT_APP' = 'PowerPoint'
    'PROJECT_APP'    = 'Project'
    'VISIO_APP'      = 'Visio'
    'OFFICE_SUITE'   = 'Suite Office'
    'WIN_CLIENT'     = 'Client Windows'
    'WIN_SERV'       = 'Serveur Windows'
}
$catColors = @{
    'EXCEL_APP'      = 'SeaGreen'
    'WORD_APP'       = 'RoyalBlue'
    'POWERPOINT_APP' = 'OrangeRed'
    'PROJECT_APP'    = 'MediumSeaGreen'
    'VISIO_APP'      = 'SlateBlue'
    'OFFICE_SUITE'   = 'DarkOrange'
    'WIN_CLIENT'     = 'DodgerBlue'
    'WIN_SERV'       = 'DimGray'
}
$firstDay = $now.Date.AddDays(1 - $DailyAct)
$dailySets = @{}
foreach ($e in $Entries) {
    if ($e.Date -lt $firstDay -or $e.CAT -eq 'Inconnu') { continue }
    $k = $e.Date.ToString('yyyyMMdd', $Culture) + '|' + $e.CAT
    if (-not $dailySets.ContainsKey($k)) { $dailySets[$k] = [System.Collections.Generic.HashSet[string]]::new() }
    [void]$dailySets[$k].Add($e.Client)
}
$dailyCats = @($Entries | Where-Object { $_.Date -ge $firstDay -and $_.CAT -ne 'Inconnu' } | ForEach-Object { $_.CAT } | Sort-Object -Unique)
$days = @(for ($d = $firstDay; $d -le $now.Date; $d = $d.AddDays(1)) { $d })
$DailyLabels = @($days | ForEach-Object { $_.ToString('dd/MM/yyyy', $Culture) })
$DailySeries = @(
    foreach ($cat in $dailyCats) {
        [PSCustomObject]@{
            Name   = if ($catDisplayNames.ContainsKey($cat)) { $catDisplayNames[$cat] } else { $cat }
            Color  = if ($catColors.ContainsKey($cat)) { $catColors[$cat] } else { 'Gray' }
            Values = @($days | ForEach-Object {
                    $k = $_.ToString('yyyyMMdd', $Culture) + '|' + $cat
                    if ($dailySets.ContainsKey($k)) { $dailySets[$k].Count } else { 0 }
                })
        }
    }
)

#####################
## Rapport HTML    ##
#####################

$okCount = @($Rapport | Where-Object { $_.Result -eq '0x0' }).Count
$koCount = $Rapport.Count - $okCount
$clientCount = @($Rapport | ForEach-Object { Get-ClientKey $_.Client } | Sort-Object -Unique).Count
$KMSHostDisplay = if ($EventLogFile) { Split-Path $EventLogFile -Leaf } elseif ($KMSHost -in @('localhost', '127.0.0.1', '.')) { [System.Net.Dns]::GetHostName() } else { $KMSHost }

Write-Log "Génération du rapport HTML : $RapportHTML"
$reportFolder = Split-Path -Path $RapportHTML -Parent
if ($reportFolder -and -not (Test-Path -LiteralPath $reportFolder)) { New-Item -ItemType Directory -Path $reportFolder -Force | Out-Null }

$htmlParams = @{ TitleText = 'Activations KMS'; FilePath = $RapportHTML; Encoding = 'UTF8' }
if (-not $Offline) { $htmlParams['Online'] = $true }

New-HTML @htmlParams {
    New-HTMLHeader {
        New-HTMLSection -Invisible {
            New-HTMLPanel -Invisible {
                New-HTMLText -Text "Activations sur le serveur KMS $KMSHostDisplay" -Color DarkBlue -FontWeight bold -FontSize 25 -Alignment center
                New-HTMLText -Text "Rapport généré le $($now.ToString('dddd dd MMMM yyyy à HH:mm', [System.Globalization.CultureInfo]::GetCultureInfo('fr-FR')))" -Color Black -Alignment right
            } -AlignContentText center
        }
        # Hors onglet, le contenu n'est pas affiché quand le rapport a des onglets : les cartes vont dans l'en-tête.
        New-HTMLSection -Invisible {
            New-HTMLInfoCard -Title 'Activations OK' -Number $okCount -IconSolid check-circle -IconColor ForestGreen -Subtitle 'dernière demande par poste et produit'
            New-HTMLInfoCard -Title 'Activations KO' -Number $koCount -IconSolid times-circle -IconColor Red -Subtitle 'dernière demande par poste et produit'
            New-HTMLInfoCard -Title 'Postes' -Number $clientCount -IconSolid desktop -IconColor DarkBlue -Subtitle "actifs sur $RetentionPeriod jours"
            New-HTMLInfoCard -Title 'Produits' -Number $ProductCounts.Count -IconSolid cubes -IconColor DarkBlue
            New-HTMLInfoCard -Title 'CMID dupliqués' -Number $duplicatedCmidCount -IconSolid clone -IconColor DarkOrange -Subtitle "$duplicatedClients poste(s) concerné(s)"
        }
    }
    New-HTMLTabStyle -SlimTabs -Transition -SelectorColor DarkGray

    New-HTMLTab -Name 'Liste' -IconRegular list-alt {
        New-HTMLPanel {
            New-HTMLTableOption -DataStore JavaScript -ArrayJoin -BoolAsString
            New-HTMLTable -DataTable $Rapport -ScrollCollapse -ExcludeProperty 'CMID', 'CAT' -DateTimeSortingFormat 'DD/MM/YYYY HH:mm:ss' -DefaultSortColumn 'Date' -DefaultSortOrder Descending -PagingLength 25 -Filtering -FilteringLocation Bottom {
                New-TableHeader -Names 'Result', 'Client', 'Produit', 'Date', 'Expiration' -BackGroundColor DarkBlue -Color White
                New-TableCondition -Name 'Result' -ComparisonType 'string' -Operator ne -Value '0x0' -Color Red -FontWeight bold
                New-TableCondition -Name 'EOL' -ComparisonType 'string' -Operator eq -Value 'critical' -Color Red -FontWeight bold -HighlightHeaders 'Produit'
                New-TableCondition -Name 'EOL' -ComparisonType 'string' -Operator eq -Value 'warning' -Color DarkOrange -FontWeight bold -HighlightHeaders 'Produit'
                New-TableColumnOption -ColumnIndex 5 -Hidden $true -Searchable $false
            }
            New-HTMLText -Text "Produit en rouge : fin de support dépassée. En orange : fin de support dans moins de $WarningLicence jours." -FontSize 12
            New-HTMLHeading -Heading h2 -HeadingText 'Erreurs courantes'
            New-HTMLList -Type Unordered {
                New-HTMLListItem -Text '<b style="color:red">0xC004F042</b> : ce serveur KMS ne peut pas activer ce produit (clé KMS hôte absente ou d''une génération antérieure au produit).'
                New-HTMLListItem -Text '<b style="color:red">0xC004F06C</b> : horodatage de la demande invalide ; l''horloge du client est décalée (service de temps Windows).'
                New-HTMLListItem -Text '<b style="color:red">0xC004F038</b> : nombre de postes insuffisant sur le serveur KMS (25 postes clients ou 5 serveurs minimum).'
            }
        }
    }

    New-HTMLTab -Name 'Graph' -IconSolid chart-line {
        New-HTMLSection -Invisible {
            New-HTMLPanel {
                New-HTMLChart -Title "Postes distincts par jour et par catégorie sur les $DailyAct derniers jours" -SubTitle 'Cliquer sur la légende pour afficher ou masquer une catégorie' -TitleAlignment left {
                    New-ChartDataLabel -Enabled:$false
                    New-ChartAxisX -Names $DailyLabels
                    foreach ($serie in $DailySeries) { New-ChartLine -Name $serie.Name -Value $serie.Values -Color $serie.Color -Width 2 }
                }
            }
            New-HTMLPanel {
                New-HTMLTable -DataTable $ProductCounts -DefaultSortColumn 'Produit' -DefaultSortOrder Ascending -PagingLength 25 {
                    New-TableHeader -Names 'Produit' -BackGroundColor DarkBlue -Color WhiteSmoke
                    New-TableHeader -Title 'Postes (dernière demande)' -Names 'OK', 'KO', 'Total' -BackGroundColor DarkBlue -Color WhiteSmoke -Alignment center
                    New-TableCondition -Name 'EOL' -ComparisonType 'string' -Operator eq -Value 'critical' -Color Red -FontWeight bold -HighlightHeaders 'Produit'
                    New-TableCondition -Name 'EOL' -ComparisonType 'string' -Operator eq -Value 'warning' -Color DarkOrange -FontWeight bold -HighlightHeaders 'Produit'
                    New-TableContent -ColumnName 'OK', 'KO', 'Total' -Alignment center
                    New-TableColumnOption -ColumnIndex 4 -Hidden $true -Searchable $false
                } -Title 'Postes par produit'
            }
        }
    }

    New-HTMLTab -Name 'Doublons CMID' -IconSolid clone {
        New-HTMLPanel {
            New-HTMLTable -DataTable $DuplicateCMID -ScrollCollapse -PagingLength 25 -DefaultSortColumn 'Postes avec ce CMID' -DefaultSortOrder Descending -DateTimeSortingFormat 'DD/MM/YYYY HH:mm:ss' -Filtering -FilteringLocation Bottom -TextWhenNoData 'Aucun CMID dupliqué' {
                New-TableHeader -Names 'CMID', 'Poste', 'Postes avec ce CMID', 'Dernière demande' -BackGroundColor DarkBlue -Color White
                New-TableContent -ColumnName 'Postes avec ce CMID' -Alignment center
            } -Title "Postes dont le CMID actuel est partagé ($duplicatedCmidCount CMID, $duplicatedClients postes)"
            New-HTMLHeading -Heading h2 -HeadingText 'Origine et correction'
            New-HTMLText -Text 'Ces postes ont été clonés sans « sysprep /generalize ». Le serveur KMS les compte comme un seul poste pour son seuil d''activation.'
            New-HTMLList -Type Ordered {
                New-HTMLListItem -Text 'Sur chaque poste du groupe sauf un, exécuter <b>slmgr /rearm</b> dans une invite de commandes administrateur.'
                New-HTMLListItem -Text 'Redémarrer le poste : un nouveau CMID est généré et le poste se réactive auprès du serveur KMS.'
                New-HTMLListItem -Text 'Pour les déploiements suivants, généraliser l''image avec <b>sysprep /generalize</b>.'
            }
        }
    }
}

Write-Log "Terminé. Postes : $clientCount | Lignes : $($Rapport.Count) | Produits : $($ProductCounts.Count) | CMID dupliqués : $duplicatedCmidCount"
