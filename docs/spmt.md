# Van migratielogboek naar SharePoint Migration Tool

De logboekexport uit de standalone is niet direct een Microsoft SPMT-taakbestand. Het script `scripts/Convert-MigrationLogToSpmt.ps1` zet deze om. Het maakt alleen een lokaal CSV-bestand en start geen migratie.

## 1. Logboek uit de tool exporteren

Open **Logboek → Exporteer** en kies ShareGate CSV, ShareGate XLSX of JSON (volledig). Alle drie worden ondersteund. Voor XLSX is de PowerShell-module ImportExcel nodig. De sessie-JSON en provisioning-JSON zijn andere formaten en worden niet als logboek geaccepteerd.

Een status `success` of `renamed` beschrijft een handeling in de planningstool, niet een reeds uitgevoerde Microsoft 365-migratie. Regels met `error` worden nooit meegenomen. Regels met `warning` alleen wanneer je na beoordeling expliciet `-IncludeWarnings` gebruikt.

## 2. Maak een mappingtemplate

Voer dit uit vanuit de uitgepakte toolkitmap:

```powershell
.\scripts\Convert-MigrationLogToSpmt.ps1 `
    -InputPath 'C:\Migratie\logboek.csv' `
    -MappingTemplatePath 'C:\Migratie\doelen.csv'
```

Het template bevat één regel per `URL Doel` uit het logboek. Vul bij elke regel expliciet in:

| Kolom | Invullen |
| --- | --- |
| URL Doel | Bestaande sleutel uit het logboek; ongewijzigd laten |
| TargetSiteUrl | HTTPS-URL van de doelsite, zonder bibliotheek of bestandsmap |
| TargetLibrary | Naam van de bestaande doeldocumentbibliotheek zoals SPMT deze accepteert |
| TargetSubFolder | Map relatief aan die bibliotheek; leeg voor de bibliotheekroot |

Bijvoorbeeld:

```csv
"URL Doel","TargetSiteUrl","TargetLibrary","TargetSubFolder"
"https://contoso.sharepoint.com/sites/afd-demo/Algemeen/Beleid","https://contoso.sharepoint.com/sites/afd-demo","Documents","Algemeen/Beleid"
```

De tool-URL bevat niet altijd de documentbibliotheek. Het script raadt deze daarom niet. Controleer de echte bibliotheeknaam en map in SharePoint. De weergegeven naam en het URL-segment van een bibliotheek kunnen verschillen. Gebruik nooit alleen een URL-split als bewijs dat de bestemming klopt.

Standaardkanalen van Teams gebruiken een map in de documentbibliotheek van de teamsite. Privé- en gedeelde kanalen kunnen een eigen site gebruiken. Neem daarvoor de werkelijke site en bibliotheek op in de mapping. De scripts provisionen geen sites, bibliotheken of kanalen.

Sla het mappingbestand op als UTF-8, met komma's als scheidingsteken. Gebruik liever een teksteditor; Excel kan in een Nederlandstalige Windows-omgeving automatisch puntkomma's gebruiken. `-Delimiter ';'` is beschikbaar voor een logboek met puntkomma's. Met `-MappingDelimiter ';'` kun je onafhankelijk een mapping met puntkomma's lezen. `-InputEncoding` en `-MappingEncoding` regelen de twee coderingen afzonderlijk; standaard zijn beide UTF-8. De gegenereerde template en de SPMT-uitvoer gebruiken altijd komma's.

## 3. Converteren en beoordelen

```powershell
.\scripts\Convert-MigrationLogToSpmt.ps1 `
    -InputPath 'C:\Migratie\logboek.csv' `
    -MappingPath 'C:\Migratie\doelen.csv' `
    -OutputPath 'C:\Migratie\spmt.csv'
```

De uitvoer is UTF-8 met zes kolommen, zonder kopregel. Voor bestandsshares blijven kolommen 2 en 3 leeg:

```csv
"\\fileserver\afdelingen\Demo\Beleid","","","https://contoso.sharepoint.com/sites/afd-demo","Documents","Algemeen/Beleid"
```

Kolommen: bronmap, bronbibliotheek, bron-submap, doelsite, doelbibliotheek, doel-submap. De twee optionele hubsitekolommen uit de Microsoft-documentatie worden niet gebruikt voor deze bestandssharetaken.

Het script accepteert alleen volledige Windows- of UNC-bronpaden. Exact dubbele taken worden verwijderd. Het stopt bij verschillende doelen voor dezelfde bron, overlappende ouder-/kindbronnen, gedeelde doelmappen of overlappende doelmappen. Maak dan eerst een eenduidige taakselectie; migreer niet een oudermap én een kindmap als aparte taken.

De converter verifieert geen netwerkbereikbaarheid, tenantrechten of bibliotheekbestaan. Beoordeel de uitvoer en voer daarna een SPMT-proefscan uit. Bestaande uitvoerbestanden worden alleen vervangen met `-Overwrite`.

## 4. Via de SPMT-interface gebruiken

Installeer de actuele Microsoft SharePoint Migration Tool op Windows en meld je aan met een bevoegd account. Kies de optie voor een bulkmigratiebestand en selecteer `spmt.csv`. Voer eerst een scan uit en beoordeel de rapporten en taakbestemmingen voordat je een echte migratie start.

Controleer ook hoe de bronmap zelf wordt behandeld. De geplande `TargetSubFolder` is de bestemming voor de **inhoud** van de bronmap. Wanneer SPMT daarnaast de bronmapnaam toevoegt, ontstaat een dubbele map. De PowerShell-route hieronder gebruikt daarom expliciet `-MigrateWithoutRootFolder`.

## 5. Optionele PowerShell-route: eerst alleen scannen

Gebruik **64-bits Windows PowerShell 5.1**, niet PowerShell 7, voor de officiële SPMT-module. Installeer SPMT volgens Microsofts installatie-instructies. Gebruik een nieuwe, afzonderlijke sessie. Deze voorbeeldcode moet je zelf uitvoeren; geen van de exportscripts start hem automatisch.

Lees eerst de taken lokaal in en controleer het overzicht:

```powershell
$tasks = @(Import-Csv -LiteralPath 'C:\Migratie\spmt.csv' `
    -Encoding UTF8 -Delimiter ',' `
    -Header Source,SourceDocLib,SourceSubFolder,TargetWeb,TargetDocLib,TargetSubFolder)

if ($tasks.Count -eq 0) { throw 'Geen migratietaken.' }
$tasks | Format-Table Source,TargetWeb,TargetDocLib,TargetSubFolder -AutoSize
```

Start na beoordeling de **scan-only-sessie**. Er worden hierbij wel verbindingen met de tenant gemaakt en scanrapporten geschreven, maar geen bestanden gemigreerd:

```powershell
Import-Module Microsoft.SharePoint.MigrationTool.PowerShell -ErrorAction Stop

# Zonder opgeslagen wachtwoord: de module vraagt interactief om aanmelding/MFA.
# Geen -Force: een eventueel bestaande migratiesessie wordt niet gestopt of gewist.
Register-SPMTMigration -ScanOnly $true `
    -StartMigrationAutomaticallyWhenNoScanIssue $false `
    -MigrateWithoutRootFolder `
    -PreserveUserPermissionsForFileShare $false -ErrorAction Stop

foreach ($task in $tasks) {
    if ($task.SourceDocLib -or $task.SourceSubFolder -or
        -not $task.Source -or -not $task.TargetWeb -or -not $task.TargetDocLib) {
        throw 'Onverwachte taakindeling; gebruik de ongewijzigde converteruitvoer.'
    }
    $parameters = @{
        FileShareSource = $task.Source
        TargetSiteUrl = $task.TargetWeb
        TargetList = $task.TargetDocLib
        ErrorAction = 'Stop'
    }
    if ($task.TargetSubFolder) {
        $parameters.TargetListRelativePath = $task.TargetSubFolder
    }
    Add-SPMTTask @parameters
}
Start-SPMTMigration -ErrorAction Stop
```

`Start-SPMTMigration` start hier uitsluitend de ingestelde scan. De code gebruikt geen `-Force`, `Stop-SPMTMigration` of `Unregister-SPMTMigration` en wijzigt geen bestaande sessie om deze te kunnen vervangen.

### Pas na een goedgekeurde scan echt migreren

Sluit eerst de voltooide scansessie volgens de officiële SPMT-werkwijze af. Begin in een nieuwe, lege migratiesessie en lees opnieuw de gecontroleerde taken in. Gebruik dezelfde code, maar vervang **uitsluitend** de registratie door:

```powershell
# LET OP: na Add-SPMTTask en Start-SPMTMigration worden bestanden naar Microsoft 365 gekopieerd.
Register-SPMTMigration -ScanOnly $false `
    -StartMigrationAutomaticallyWhenNoScanIssue $false `
    -MigrateWithoutRootFolder `
    -PreserveUserPermissionsForFileShare $false -ErrorAction Stop
```

De voorbeeldinstelling neemt NTFS-rechten niet automatisch over. De sleutelmarkeringen en privacy-iconen in de planningstool zijn inventarisatiesignalen. Ze stellen geen SharePoint-rechten of Purview-labels in. Ontwerp en controleer de doelrechten, gebruikersmapping en labelstrategie afzonderlijk.

## Bronnen en testbereik

De conversieregels zijn lokaal getest met synthetische gegevens. Live-aanmelding, Windows-ACL's en een echte Microsoft 365-migratie vereisen een eigen testomgeving en zijn niet als productie-integratietest uitgevoerd.

- [Microsoft: CSV- en JSON-formaat voor SPMT](https://learn.microsoft.com/en-us/sharepointmigration/how-to-format-your-csv-file-for-data-content-migration)
- [Microsoft: SPMT gebruiken vanuit PowerShell en systeemvereisten](https://learn.microsoft.com/en-us/sharepointmigration/overview-spmt-ps-cmdlets)
- [Microsoft: Register-SPMTMigration, scan-only en bronmapgedrag](https://learn.microsoft.com/en-us/powershell/module/microsoft.sharepoint.migrationtool.powershell/register-spmtmigration?view=spmt-ps)
- [Microsoft: Add-SPMTTask](https://learn.microsoft.com/en-us/powershell/module/microsoft.sharepoint.migrationtool.powershell/add-spmttask?view=spmt-ps)
