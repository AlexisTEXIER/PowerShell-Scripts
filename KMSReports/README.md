# KMS Reports

Script PowerShell qui lit le journal d'évènements d'un serveur KMS et génère un rapport HTML des activations de produits Microsoft (Windows, Office, Project, Visio), avec le module [PSWriteHTML](https://github.com/EvotecIT/PSWriteHTML).

## Fonctionnalités

- **Liste** : dernière demande de chaque poste pour chaque produit, avec le résultat, la date et l'expiration de l'activation.
- **Graph** : nombre de postes distincts par jour et par catégorie de produit, et nombre de postes par produit.
- **Doublons CMID** : postes dont le CMID est partagé avec d'autres postes, une ligne par poste, avec export CSV ou Excel.
- Produits colorés selon leur fin de support : rouge si elle est dépassée, orange si elle est proche.
- Historique conservé sur la durée voulue, 180 jours par défaut.

### Pourquoi compter par nom de poste et non par CMID ?

Des postes clonés sans `sysprep /generalize` partagent le même CMID (Client Machine ID). Le serveur KMS les compte comme un seul poste pour son seuil d'activation. Un rapport qui compte les CMID sous-estime donc le parc. Ce script compte les postes par nom DNS (FQDN) et liste les CMID partagés dans l'onglet **Doublons CMID**.

Pour corriger un groupe de clones, exécuter `slmgr /rearm` dans une invite de commandes administrateur sur chaque poste sauf un, puis redémarrer. Le poste génère un nouveau CMID et se réactive auprès du serveur KMS.

## Prérequis

- Windows PowerShell 5.1 ou PowerShell 7.
- Module PSWriteHTML, version 1.45.0 recommandée. Le script l'installe s'il est absent. Pour une version déjà installée : `Update-Module PSWriteHTML`.
- Droit de lecture sur le journal « Key Management Service » du serveur KMS. Le script s'exécute de préférence sur le serveur KMS lui-même.

## Installation

1. Copier `Get-KMSRepport.ps1` et `AppsId.csv` dans un même dossier du serveur KMS, par exemple `C:\Scripts\KMS`.
2. Lancer le script une première fois :

   ```powershell
   .\Get-KMSRepport.ps1
   ```

3. Planifier une exécution quotidienne. Le script lit le journal de façon incrémentale :

   ```powershell
   $action  = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument '-NoProfile -ExecutionPolicy Bypass -File "C:\Scripts\KMS\Get-KMSRepport.ps1"' -WorkingDirectory 'C:\Scripts\KMS'
   $trigger = New-ScheduledTaskTrigger -Daily -At 6am
   Register-ScheduledTask -TaskName 'Rapport KMS' -Action $action -Trigger $trigger -User 'SYSTEM' -RunLevel Highest
   ```

   Sous PowerShell 7, remplacer `powershell.exe` par `C:\Program Files\PowerShell\7\pwsh.exe`.

> [!IMPORTANT]
> Le script ne voit que les évènements encore présents dans le journal « Key Management Service ». Les évènements écrasés avant son exécution sont perdus pour le rapport. À titre d'exemple, un journal de 20 Mo couvre environ 5 jours pour un parc de 9 000 postes. Vérifier sa taille avec `wevtutil gl "Key Management Service"` et l'augmenter si besoin, par exemple à 100 Mo :
>
> ```cmd
> wevtutil sl "Key Management Service" /ms:104857600
> ```

## Paramètres

| Paramètre | Défaut | Description |
| --- | --- | --- |
| `-KMSHost` | `localhost` | Serveur KMS dont le journal est lu. |
| `-RetentionPeriod` | `180` | Durée de conservation de l'historique, en jours. |
| `-WarningLicence` | `365` | Nombre de jours avant la fin du support à partir duquel le produit apparaît en orange. |
| `-DailyAct` | `90` | Nombre de jours affichés sur le graphique journalier. |
| `-RapportHTML` | `.\kms.html` | Chemin du rapport généré. |
| `-DataPath` | dossier du script | Dossier des fichiers CSV. |
| `-Offline` | | Intègre scripts et styles dans le rapport, pour une consultation sans accès Internet. |
| `-EventLogFile` | | Lit un fichier `.evtx` exporté au lieu du journal du serveur. |
| `-SkipCollection` | | Régénère le rapport à partir des CSV, sans lire le journal. |

Exemple : lire le journal d'un serveur distant et publier le rapport sur un partage web.

```powershell
.\Get-KMSRepport.ps1 -KMSHost kms01 -DailyAct 30 -RapportHTML '\\web01\rapports$\kms.html'
```

## Fichiers

| Fichier | Rôle |
| --- | --- |
| `AppsId.csv` | Liste des produits : Activation ID, nom, catégorie, date de fin de support. Fourni, à compléter si un produit apparaît sous la forme d'un GUID dans le rapport. |
| `KMS_All.csv` | Toutes les demandes d'activation sur la période de rétention. |
| `KMS_Activations.csv` | Dernière demande par poste et par produit. |

Les dates de fin de support de `AppsId.csv` sont à tenir à jour, notamment celles de Windows 10/11 qui dépendent de la version installée.

## Mise à jour depuis une version 1.x

Remplacer le script et `AppsId.csv`, en conservant les fichiers CSV existants. La version 2 reprend `KMS_Activations.csv` dans son historique au premier lancement.

Les chiffres augmentent après la mise à jour : les postes clonés sont désormais comptés séparément. Le graphique journalier, lui, baisse : il compte des postes et non plus des demandes, alors qu'un poste en échec réessaie toutes les 2 heures.

## Captures

![Liste](./IMG/Screen1.png)

![Graph](./IMG/Screen2.png)

![Doublons CMID](./IMG/Screen3.png)

## Historique

| Version | Date | Modifications |
| --- | --- | --- |
| 2.0.0 | 11/12/2026 | Lecture des champs de l'évènement au lieu du texte du message, ce qui corrige la lecture sur un système d'une autre langue ou sans description d'évènement ([#1](https://github.com/AlexisTEXIER/PowerShell-Scripts/issues/1)). Date de l'évènement prise sur le serveur KMS et non sur le client. Comptage par poste (FQDN) et non par CMID. Graphique en postes distincts par jour. Historique cumulatif de toutes les demandes (KMS_All.csv). Onglet Doublons CMID, calculé sur le CMID actuel de chaque poste (détection proposée par Olivier SCHMIDT, Université Paris 1 Panthéon-Sorbonne). Paramètres en ligne de commande, cartes de synthèse. Compatible PowerShell 7. |
| 1.2.0 | 05/06/2025 | Erreurs courantes dans le rapport. |
| 1.1.0 | 12/05/2025 | Coloration selon la fin de support, graphique journalier paramétrable. |
| 1.0.0 | 23/04/2025 | Version initiale. |
