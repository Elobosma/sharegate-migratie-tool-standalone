# ShareGate Migratie Tool + PowerShell-toolkit

Vier onderdelen ondersteunen de voorbereiding van een bestandssharemigratie: de bronstructuur inventariseren, afwijkende NTFS-maprechten signaleren, privacylabels uit Purview-rapporten verwerken en een gecontroleerd SPMT-taakbestand maken.

De standalone-app blijft **v1.22.3**. De aanvullende PowerShell-toolkit heeft versie **v1.0.0**. De exportscripts veranderen geen bronbestanden, rechten of labels en starten geen migratie.

## Downloaden

- **Alleen de offline-app:** [standalone v1.22.3](https://github.com/Elobosma/sharegate-migratie-tool-standalone/releases/tag/v1.22.3). De standalone-ZIP bevat uitsluitend één HTML-bestand.
- **App, PowerShell-scripts en handleidingen:** [toolkit v1.0.0](https://github.com/Elobosma/sharegate-migratie-tool-standalone/releases/tag/toolkit-v1.0.0).

Pak de gewenste ZIP uit. Open het HTML-bestand lokaal in Microsoft Edge of Google Chrome. De app werkt zonder installatie, webserver of internetverbinding. Alle scripts en stijlen zitten in het HTML-bestand.

## Van share naar migratietaken

| Onderdeel | Code | Uitvoer / gebruik |
| --- | --- | --- |
| Bronstructuur | [Export-ShareStructure.ps1](scripts/Export-ShareStructure.ps1) | XLSX met `Locatie`, `bron`, `url voorstel`; in de app via **Importeer** |
| Afwijkende maprechten | [Export-UniqueFolderPermissions.ps1](scripts/Export-UniqueFolderPermissions.ps1) | XLSX met UNC-mappaden; in de app via **Unieke rechten** |
| Purview-privacylabels | [Export-PurviewPrivacyLabels.ps1](scripts/Export-PurviewPrivacyLabels.ps1) | XLSX met bestandspaden in kolom B; in de app via **Privacy labels** |
| SPMT-taakbestand | [Convert-MigrationLogToSpmt.ps1](scripts/Convert-MigrationLogToSpmt.ps1) | Logboek + expliciete doelmapping → headerloze SPMT-CSV |

De scripts delen hulpfuncties uit `scripts/Inventory.Common.ps1`. Houd de volledige map `scripts` bij elkaar.

## Vereisten voor de scripts

Gebruik op de Windows-computer met toegang tot de share **64-bits Windows PowerShell 5.1**. Voor de XLSX-inventarisaties en XLSX-conversie is [ImportExcel](https://www.powershellgallery.com/packages/ImportExcel) nodig; Microsoft Excel zelf niet. Installeer de module alleen volgens het softwarebeleid van je organisatie:

```powershell
Install-Module ImportExcel -Scope CurrentUser
```

De scripts installeren zelf niets en veranderen geen uitvoeringsbeleid. Inventarisatie vraagt leesrechten op de mappen en, voor de rechtencontrole, toegang tot de NTFS-beveiligingsinformatie. Er wordt geen beheerderstoegang of tenantwachtwoord in code opgeslagen.

Voor echte migratie is daarnaast de officiële **Microsoft SharePoint Migration Tool** nodig. De SPMT-PowerShell-module ondersteunt Windows PowerShell 5.x, niet PowerShell 7. De app blijft volledig offline; Purview-export en SPMT-aanmelding kunnen wel online toegang vereisen.

## 1. Bronstructuur uitlezen en importeren

Maak eerst een lokale uitvoermap buiten deze repository. Voer de opdrachten uit vanuit de uitgepakte toolkitmap:

```powershell
New-Item -ItemType Directory -Path 'C:\Migratie' -ErrorAction Stop

.\scripts\Export-ShareStructure.ps1 `
    -RootPath '\\fileserver\afdelingen\Demo' `
    -OutputPath 'C:\Migratie\bronstructuur.xlsx' `
    -LocatieCode 'TEST' `
    -MaxDepth 2
```

De bronroot heeft diepte 0. `-MaxDepth 2` neemt die root en twee onderliggende mapniveaus op. Gebruik `-MaxDepth -1` voor de volledige boom. Bestanden worden niet als bronmappen geëxporteerd. De kolom `url voorstel` blijft leeg: een juiste SharePoint-bestemming wordt niet uit de share geraden.

Open in de app **Bronstructuur → Importeer** en kies `bronstructuur.xlsx`. Bouw daarna de gewenste doelstructuur in de app.

## 2. Afwijkende NTFS-maprechten markeren

```powershell
.\scripts\Export-UniqueFolderPermissions.ps1 `
    -RootPath '\\fileserver\afdelingen\Demo' `
    -OutputPath 'C:\Migratie\unieke-rechten.xlsx' `
    -LocatieCode 'TEST'
```

Het script signaleert mappen met uitgeschakelde rechtenovererving **of** expliciet toegevoegde NTFS-ACE's. Het beoordeelt geen SMB-sharepermissies, groepslidmaatschappen of effectieve gebruikerstoegang. Ook de gekozen root kan een markering krijgen door zijn eigen expliciete rechten.

Gebruik in de app **Unieke rechten** nadat de bronstructuur is geladen. De passende map krijgt een sleutelmarkering. Is de echte map dieper dan de geïmporteerde structuur, dan wordt de dichtstbijzijnde zichtbare voorouder gemarkeerd. Scan rechten daarom zo nodig dieper dan de zichtbare bronstructuur.

Junctions en andere reparse points worden niet gevolgd. Onleesbare mappen/ACL's worden gerapporteerd. Standaard stopt de export bij scanproblemen, zodat een onvolledig resultaat niet als volledig wordt gepresenteerd. Alleen met bewust gekozen `-AllowPartial` is een gedeeltelijke inventarisatie toegestaan. Bestaande uitvoer wordt alleen vervangen met `-Overwrite`.

## 3. Purview-privacylabels verwerken

Gebruik een Purview-/Information Protection-scannerrapport met **volledige bestandspaden** en selecteer bewust welke labels voor jouw organisatie privacygevoelig zijn. De converter maakt de twee importkolommen `Repository` en `File Name`.

```powershell
.\scripts\Export-PurviewPrivacyLabels.ps1 `
    -InputPath 'C:\Migratie\scanner-export.csv' `
    -OutputPath 'C:\Migratie\privacylabels.xlsx' `
    -RepositoryRoot '\\fileserver\afdelingen\Demo' `
    -PathColumn 'File Name' -LabelColumn 'Huidig label' `
    -LabelNames 'Vertrouwelijk' -Delimiter ','
```

Pas de kolomnamen, het scheidingsteken en de geselecteerde labels aan op je eigen rapport. Met de fictieve [Purview-voorbeeldselectie](examples/purview-demo.csv) kun je deze conversie zonder tenant of echte share proberen.

De [Purview-handleiding](docs/purview.md) beschrijft de exportbron, kolomkeuze, filters en concrete PowerShell-opdrachten. Een lijst met labeldefinities zonder bestandspaden is geen bruikbare privacy-import. Cloud-SharePoint-URL's worden niet automatisch aan UNC-paden gekoppeld.

Laad de uitvoer in de app via **Privacy labels**. De app markeert de passende zichtbare bronmap paars. De markering is een inventarisatiesignaal en past geen Purview-label of SharePoint-toegangsrecht toe.

## 4. Logboek naar SPMT omzetten

Exporteer na het plannen het **migratielogboek**, niet de provisioning-JSON of sessie-JSON. Maak eerst een expliciete mappingtemplate:

```powershell
.\scripts\Convert-MigrationLogToSpmt.ps1 `
    -InputPath 'C:\Migratie\logboek.csv' `
    -MappingTemplatePath 'C:\Migratie\doelen.csv'
```

Vul per doel de doelsite, documentbibliotheek en bibliotheek-relatieve map in. Converteer daarna:

```powershell
.\scripts\Convert-MigrationLogToSpmt.ps1 `
    -InputPath 'C:\Migratie\logboek.csv' `
    -MappingPath 'C:\Migratie\doelen.csv' `
    -OutputPath 'C:\Migratie\spmt.csv'
```

De [SPMT-handleiding](docs/spmt.md) bevat het precieze formaat, een scan-only-PowerShellvoorbeeld en de afzonderlijke stap om na beoordeling een echte migratie te starten. De converter blokkeert overlappende taken en gokt geen documentbibliotheek. De fictieve [voorbeeldexport](examples/logboek-demo.csv) en [mapping](examples/doelmapping-demo.csv) laten de koppeling zien.

## Gegevens en voortgang

De app verwerkt imports lokaal. Werkgegevens worden waar mogelijk in browseropslag bewaard. Sla regelmatig een sessiebestand op: grote structuren kunnen de opslaglimiet overschrijden en het wissen van browsergegevens kan voortgang verwijderen.

De repository en downloads bevatten geen ingevoerde migratiegegevens. Bewaar echte imports, ACL-rapporten, labels, sessies, logboeken en SPMT-uitvoer buiten deze openbare repository. De `.gitignore` sluit gebruikelijke gegevensbestanden uit, maar controleer altijd zelf wat je publiceert.

## Testen en uitrol

```powershell
.\tests\Test-Toolkit.ps1
```

De lokale regressietests gebruiken fictieve data voor formaatconversie, quoting, statusselectie, duplicaten, ontbrekende mappings en bron-/doeloverlap. De PowerShell-conversies zijn op een test-runtime gecontroleerd; de daadwerkelijke Windows-share, NTFS-ACL's, Purview-tenant en SPMT-migratie moeten in een eigen pilot worden gevalideerd. Begin met een kleine testshare en een aparte testbibliotheek.

## Licentie

Deze repository wordt beschikbaar gesteld onder de [MIT-licentie](LICENSE). Je mag de tool en PowerShell-scripts gebruiken, aanpassen en delen, ook commercieel, zolang je de auteursvermelding en licentietekst behoudt. De software wordt geleverd zonder garantie.

Licenties en auteursvermeldingen van meegeleverde bibliotheken van derden blijven van toepassing.
