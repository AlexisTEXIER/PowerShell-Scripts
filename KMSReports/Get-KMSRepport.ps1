<#
.Synopsis
    Script de génération d'un rapport HTML sur les activations de produits Microsoft sur un serveur KMS.

.DESCRIPTION
    Script exportant les informations d'activations des produits Microsoft depuis le journal des évènements d'un serveur KMS.
    Conserve un historique sur la durée voulue (180 jours par défaut).
    Ne conserve que la dernière tentative d'activation de chaque produit par machine.
    Génère un rapport HTML en utilisant le module PSWriteHTML.

.EXAMPLE
    .\Get-KMSReport.ps1

.NOTES
    FileName :      Get-KMSReport.ps1
    Auteur :        Alexis Texier (Nantes Université)
    Contact :       alexis.texier@univ-nantes.fr
    Créé :          23/04/2025
    Mise à jour :   22/05/2025

    Historique des versions :
    1.0.0 - (23/04/2025) Version initiale
    1.0.1 - (29/04/2025) On ne garde que la dernière activation par catégorie de produit dans le rapport HTML
    1.1.0 - (12/05/2025) Corrige le calcul du nombre d'activations par produit
                         Coloration du nom du produit en fonction de la date de fin de support
                         Choix du nombre de jours à conserver pour le graph d'activations journalières
    1.1.1 - (22/05/2025) Correction du tri sur les colonnes de dates
#>


##############################
## Définition des variables ##
##############################

$KMSHost = "localhost" # Nom ou adresse IP du serveur KMS
[int]$RetentionPeriod = 180 # Période de rétention des activations en jours
$RapportHTML = "$PSScriptRoot\kms.html" # Chemin du rapport HTML à générer
[int]$WarningLicence = 365 # Nombre de jours avant la fin du support pour passer un produit en orange sur le rapport
[int]$DailyAct = 8 # Nombres de jours a conserver pour le graph de suivi du nombre d'activations

##########################################################################
## Installe le module PowerShell PSWriteHTML si nécessaire et l'importe ##
##########################################################################

if (-not (Get-Module -ListAvailable -Name PSWriteHTML)) {
    Write-Host -ForegroundColor Green -Object "INFO: Installation du module PSWriteHTML"
    Install-Module -Name PSWriteHTML -Force
}
Write-Host -ForegroundColor Green -Object "INFO: Import du module PSWriteHTML"
Import-Module PSWriteHTML -Force

############################################
## Traitement du journal d'évènements KMS ##
############################################


## Importe la liste des applications
Write-Host -ForegroundColor Green -Object "INFO: Chargement de la liste des Produits"
$AppsId = Import-Csv -Path $PSScriptRoot\AppsId.csv
foreach ($AppId in $AppsId) {
    $AppId.EOL = [Datetime]::ParseExact($AppId.EOL, 'dd/MM/yyyy', $null)
    if (($AppId.EOL -ge (Get-Date)) -and ($AppId.EOL -le (Get-Date).AddDays($WarningLicence))) {$AppId.EOL = [string]'warning'}
    elseif ((Get-Date) -ge $AppId.EOL) {$AppId.EOL = [string]'critical'}
}

## Détecte si un historique d'activations existe
if (Test-Path -Path $PSScriptRoot\KMS_Activations.csv) {
    Write-Host -ForegroundColor Green -Object "INFO: Chargement de l'historique des activations"
    $Activations = Import-Csv -Path $PSScriptRoot\KMS_Activations.csv
    ## Détermine la date de l'activation la plus recente dans l'historique
    foreach ($ligne in $Activations) {
        $ligne.Date = [Datetime]::ParseExact($ligne.Date, 'dd/MM/yyyy HH:mm:ss', $null)
    }
    $DateReprise = ($Activations | Sort-Object -Property Date -Descending | Select-Object -First 1).Date.AddMinutes(-1)
} else {
    Write-Host -ForegroundColor Green -Object "INFO: Première execution du script"
    $Activations = @()
    ## Définit la date de reprise à la date actuelle moins la période de rétention
    $DateReprise = (Get-Date).AddDays(-$RetentionPeriod)
}

## Récupère les activations depuis le journal des évènements depuis la dernière activation connue
Write-Host -ForegroundColor Green -Object "INFO: Récupère les dernières activations depuis le journal des évènements"
$events = (Get-EventLog -After $DateReprise -LogName 'Key Management Service' -ComputerName $KMSHost | Select-Object -Property Message).Message
## On ne garde que le troisième ligne de chaque message de l'event d'activation
$events = $events -split "`n"
$events = $events | Select-Object -Skip 2 | Where-Object { ($events.IndexOf($_) - 2) % 3 -eq 0 }

## On transforme en tableau les messages d'activation
Write-Host -ForegroundColor Green -Object "INFO: Traitement du journal des évènements"
foreach ($ligne in $events) {
    $act = $ligne -split ","
    $d = [Datetime]::ParseExact($act[4], 'yyyy/MM/dd HH:mm', $null)
    $ActInfo = New-Object PSObject
    $ActInfo | Add-Member -MemberType NoteProperty -Name "Result" -Value $act[0]
    $ActInfo | Add-Member -MemberType NoteProperty -Name "MinAct" -Value $act[1]
    $ActInfo | Add-Member -MemberType NoteProperty -Name "FQDN" -Value $act[2]
    $ActInfo | Add-Member -MemberType NoteProperty -Name "CMID" -Value $act[3]
    $ActInfo | Add-Member -MemberType NoteProperty -Name "Date" -Value $d
    $ActInfo | Add-Member -MemberType NoteProperty -Name "VM" -Value $act[5]
    $ActInfo | Add-Member -MemberType NoteProperty -Name "State" -Value $act[6]
    $ActInfo | Add-Member -MemberType NoteProperty -Name "Expiration" -Value $act[7]
    $ActInfo | Add-Member -MemberType NoteProperty -Name "AppId" -Value $act[8]
    $Activations += $ActInfo
}

## On supprime les activations au delà de la période de rétention
Write-Host -ForegroundColor Green -Object "INFO: Suppression des activations au delà de la période de rétention"
$Activations = $Activations | Where-Object { $_.Date -ge (Get-Date).AddDays(-$RetentionPeriod) }

# Filtrer pour ne conserver que l'enregistrement le plus récent pour chaque combinaison CMID + AppId
Write-Host -ForegroundColor Green -Object "INFO: Suppression des activations antèrieures de chaque produit par client"
$FilteredActivations = @{}
foreach ($Activation in $Activations) {
    $key = "$($Activation.CMID)-$($Activation.AppId)"
    if (-not $FilteredActivations.ContainsKey($key) -or [DateTime]$Activation.Date -gt [DateTime]$FilteredActivations[$key].Date) {
        $FilteredActivations[$key] = $Activation
    }
}
# Convertir le dictionnaire en tableau
$Activations = $FilteredActivations.Values

## On sauvegarde l'historique d'activations
Write-Host -ForegroundColor Green -Object "INFO: Sauvegarde de l'historique des activations"
$Activations | Export-Csv -Path $PSScriptRoot\KMS_Activations.csv -NoTypeInformation -Force -Encoding UTF8

################################
## Génération du Rapport HTML ##
################################

## On crée un tableau avec un nom d'application compréhensible
Write-Host -ForegroundColor Green -Object "INFO: Génération du tableau avec des données lisibles"
$Rapport = @()
foreach ($Activation in $Activations) {
    # Trouver l'entrée correspondante dans $AppsId
    $matchingAppId = $AppsId | Where-Object { $_.AppId -eq $Activation.AppId }

    if ($matchingAppId) {
        # Créer un nouvel objet sans la colonne AppId et avec Nom et CAT ajoutés
        $UpdatedActivation = [PSCustomObject]@{
            Result      = $Activation.Result
            Client      = $Activation.FQDN
            CMID        = $Activation.CMID
            Produit     = $matchingAppId.Nom
            Date        = $Activation.Date
            Expiration  = ($Activation.Date).AddMinutes($Activation.Expiration)
            CAT         = $matchingAppId.CAT
            EOL         = $matchingAppId.EOL
        } 
        $Rapport += $UpdatedActivation
    }
    else {
        $UpdatedActivation = [PSCustomObject]@{
            Result      = $Activation.Result
            Client      = $Activation.FQDN
            CMID        = $Activation.CMID
            Produit     = $Activation.AppId
            Date        = $Activation.Date
            Expiration  = ($Activation.Date).AddMinutes($Activation.Expiration)
            CAT         = "Inconnu"
        }
        $Rapport += $UpdatedActivation
    }
}


##  On ne garde que la dernière activation par catégorie de produit
Write-Host -ForegroundColor Green -Object "INFO: On ne conserve que la dernière activation pour chaque catégorie de produit par client"
$FilteredRapport = @{}
foreach ($Activation in $Rapport) {
    $key = "$($Activation.CMID)-$($Activation.CAT)"
    if (-not $FilteredRapport.ContainsKey($key) -or [DateTime]$Activation.Date -gt [DateTime]$FilteredRapport[$key].Date) {
        $FilteredRapport[$key] = $Activation
    }
}
# Convertir le dictionnaire en tableau
$Rapport = $FilteredRapport.Values


## Nombre d'activation unique par jour
Write-Host -ForegroundColor Green -Object "INFO: Calcul des Activations par Jour et Catégorie"
$uniqueDays = $Rapport | Where-Object { $_.Date -ge (Get-Date).AddDays(-$DailyAct) } | Select-Object -ExpandProperty Date | ForEach-Object { $_.Date } | Sort-Object -Unique
# Obtenir la liste unique des catégories
$uniqueCategories = $Rapport | Select-Object -ExpandProperty CAT | Sort-Object -Unique
# Construire le tableau avec les jours comme clés et les catégories comme colonnes
$DailyCATReport = @()
foreach ($day in $uniqueDays) {
    # Initialiser un objet pour chaque jour
    $dayReport = [PSCustomObject]@{
        Jour = $day.ToString('dd/MM/yyyy') # Formater la date
    }

    # Ajouter une colonne pour chaque catégorie avec le nombre d'entrées
    foreach ($category in $uniqueCategories) {
        $count = ($Rapport | Where-Object { $_.Date.Date -eq $day -and $_.CAT -eq $category }).Count
        if ($null -eq $count) {$count = 0}
        $dayReport | Add-Member -MemberType NoteProperty -Name $category -Value $count
    }

    # Ajouter l'objet au tableau final
    $DailyCATReport += $dayReport
}
## Nombre d'activations par produit
Write-Host -ForegroundColor Green -Object "INFO: Calcul des Activations par produit"
$ProductCounts = $Rapport | Group-Object -Property Produit | ForEach-Object {
    $successfulActivations = $_.Group | Where-Object { $_.Result -eq '0x0' } | Measure-Object | Select-Object -ExpandProperty Count
    $failedActivations = $_.Group | Where-Object { $_.Result -ne '0x0' } | Measure-Object | Select-Object -ExpandProperty Count
    $Produit = $_.Name
    $eolValue = ($AppsId | Where-Object { $_.Nom -eq $Produit } | Select-Object -First 1).EOL

    [PSCustomObject]@{
        Produit              = $_.Name   # Nom du produit
        OK                   = $successfulActivations # Nombre d'activations réussies
        KO                   = $failedActivations     # Nombre d'activations échouées
        Total                = $_.Count  # Nombre total d'occurrences
        EOL                  = $eolValue # Valeur EOL correspondante
    }
}

## Génération du rapport HTML
Write-Host -ForegroundColor Green -Object "INFO: Génération du rapport HTML"
New-HTML -Encoding UTF8 -TitleText 'Activations KMS' -Online -FilePath $RapportHTML {
    New-HTMLHeader {
        New-HTMLSection -Invisible {
            New-HTMLPanel -Invisible {
                New-HTMLText -Text "Activations sur le Serveur KMS" -Color DarkBlue -FontWeight bold -FontSize 25 -Alignment center
                New-HTMLText -Text "Rapport généré le $(Get-Date -UFormat "%A %d %B %Y à %T")" -Color Black -Alignment right
            } -AlignContentText center
        }
    }
    New-HTMLTabStyle -SlimTabs -Transition -SelectorColor DarkGray
    New-HTMLTab -Name 'Liste' -IconRegular list-alt  {
        New-HTMLPanel {
            New-HTMLTableOption -DataStore HTML -ArrayJoin -BoolAsString
            New-HTMLTable -DataTable $Rapport -ScrollCollapse -ExcludeProperty 'CMID','CAT' -DateTimeSortingFormat 'DD/MM/YYYY HH:mm:ss' -PagingLength 25 -Filtering -FilteringLocation Bottom {
                New-TableHeader -Names 'Result' -BackGroundColor DarkBlue -Color White
                New-TableCondition -Name 'Result' -ComparisonType 'string' -Operator ne -Value '0x0' -Color Red -Inline -FontWeight bold
                New-TableHeader -Names 'Client' -BackGroundColor DarkBlue -Color White
                New-TableHeader -Names 'Produit' -BackGroundColor DarkBlue -Color White
                New-TableCondition -Name 'EOL' -ComparisonType 'string' -Operator contains -Value 'critical' -Color Red -FontWeight bold -Inline -HighlightHeaders 'Produit','EOL'
                New-TableCondition -Name 'EOL' -ComparisonType 'string' -Operator contains -Value 'warning' -Color Orange -FontWeight bold -Inline -HighlightHeaders 'Produit','EOL'
                New-TableColumnOption -ColumnIndex 5 -Hidden $true -Searchable $false
                New-TableHeader -Names 'Date' -BackGroundColor DarkBlue -Color White
                New-TableHeader -Names 'Expiration' -BackGroundColor DarkBlue -Color White
            }
        }
    }
    New-HTMLTab -Name 'Graph' -IconSolid image {
        New-HTMLSection -Invisible {
            New-HTMLPanel {
                New-HTMLChart -Title "Activations journalières sur les $DailyAct derniers jours" -TitleAlignment left {
                    New-ChartAxisX -Name $DailyCATReport.Jour
                    New-ChartLine -Name 'Client Windows' -Value $DailyCATReport.WIN_CLIENT
                    New-ChartLine -Name 'Suite Office' -Value $DailyCATReport.OFFICE_SUITE
                }
            }
            New-HTMLPanel {
                New-HTMLTable -DataTable $ProductCounts -DefaultSortColumn 'Produit' -PagingLength 25 {
                    New-TableHeader -Names 'Produit','OK','KO','Total' -BackGroundColor DarkBlue -Color WhiteSmoke -Alignment center
                    New-TableCondition -Name 'EOL' -ComparisonType 'string' -Operator contains -Value 'critical' -Color Red -FontWeight bold -Inline -HighlightHeaders 'Produit','EOL'
                    New-TableCondition -Name 'EOL' -ComparisonType 'string' -Operator contains -Value 'warning' -Color Orange -FontWeight bold -Inline -HighlightHeaders 'Produit','EOL'
                    <#
                    New-TableCondition -Name 'Produit' -ComparisonType 'string' -Operator like -Value '*2008*' -Color Red -FontWeight bold -Inline
                    New-TableCondition -Name 'Produit' -ComparisonType 'string' -Operator like -Value '*2010*' -Color Red -FontWeight bold -Inline
                    New-TableCondition -Name 'Produit' -ComparisonType 'string' -Operator like -Value '*2012*' -Color Red -FontWeight bold -Inline
                    New-TableCondition -Name 'Produit' -ComparisonType 'string' -Operator like -Value '*2013*' -Color Red -FontWeight bold -Inline
                    New-TableCondition -Name 'Produit' -ComparisonType 'string' -Operator like -Value '*2016*' -Color Orange -FontWeight bold -Inline
                    New-TableCondition -Name 'Produit' -ComparisonType 'string' -Operator like -Value '*2019*' -Color Orange -FontWeight bold -Inline
                    #>
                    New-TableHeader -Title 'Activations' -Names 'OK','KO','Total' -BackGroundColor DarkBlue -Color WhiteSmoke -Alignment center
                    New-TableContent -ColumnName 'Produit' -Alignment left
                    New-TableContent -ColumnName 'OK','KO','Total' -Alignment center
                    New-TableColumnOption -ColumnIndex 4 -Hidden $true -Searchable $false
                } -Title "Total d'activations par produit"
            }
        }
    }
}
