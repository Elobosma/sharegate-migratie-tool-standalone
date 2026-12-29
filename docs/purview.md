# Purview-export voor privacy-markering

`scripts/Export-PurviewPrivacyLabels.ps1` zet een **bewust geselecteerde** CSV- of XLSX-export om naar privacy-invoer voor de standalone app **v1.22.3**. Voor on-premises SMB-bestanden is een bestaand detailrapport van de Information Protection scanner de passende bron. Het script leest uitsluitend het opgegeven exportbestand. Het maakt geen tenantverbinding, scant geen shares en verandert geen labels, rechten of beleid.

Er was bij de ontwikkeling geen toegang tot een echte Purview-tenant. Er is geen live Purview-export uitgevoerd. Controleer de headers en de betekenis van de waarden in een eigen, geautoriseerde proefexport voordat je productiegegevens verwerkt.

## Wat de app importeert

De XLSX bevat één werkblad `Privacylabels`, met deze vaste kolomvolgorde:

| Kolom | Header | Inhoud |
| --- | --- | --- |
| A | `Repository` | De expliciete UNC-root uit `-RepositoryRoot`, bijvoorbeeld `\\fs01\Data`. |
| B | `File Name` | Het **volledige UNC-bestandspad**, bijvoorbeeld `\\fs01\Data\HR\Dossier\brief.docx`. |
| C, optioneel | `Label` | Een bronwaarde uit `-LabelColumn` of een vaste notitie uit `-OutputLabel`. |

De app detecteert `File Name` en markeert de dichtstbijzijnde passende zichtbare map in de geladen bronstructuur met een privacy-icoon. Zij importeert **geen labeltaxonomie**. Kolom C biedt context voor de beheerder; de app leidt daar geen beleidsregels of classificaties uit af. Iedere opgenomen rij is dus een verzoek om de bijbehorende map te markeren, ongeacht de tekst in kolom C.

Een sensitivitylabelnaam zoals `Vertrouwelijk` is een organisatieclassificatie, geen automatische vaststelling dat een bestand persoonsgegevens bevat. Een sensitive-information-type-match of DLP-regelmatch is een andere waarneming dan een toegepast sensitivitylabel. Maak de keuze voor privacy-markering zelf en leg die keuze intern vast.

## Welke export past bij de bron?

| Bron | Wat Microsoft documenteert | Gebruik voor deze app |
| --- | --- | --- |
| Information Protection scanner, on-premises | Detailrapporten per bestand in CSV; rapportmap `%LOCALAPPDATA%\Microsoft\MSIP\Scanner\Reports` onder de scanneridentiteit. [1] | Kies het relevante detailrapport voor de toegewezen SMB-root. Controleer welke kolom werkelijk het volledige bestandspad bevat. |
| Content Explorer, cloud | Export via de portal of `Export-ContentExplorerData`; selectie op labeltype, naam en workload, eventueel een specifieke site. [3] [4] | Alleen rechtstreeks bruikbaar wanneer een gecontroleerde bronkolom al een volledig UNC-bestandspad bevat. SharePoint-/OneDrive-URL's en e-mailitems voldoen niet aan het app-contract. |
| Repository-overzicht, tellingen of labels-overzicht | Geen lijst met volledige individuele UNC-bestandspaden. | Niet gebruiken als privacy-invoer. Ook een kolom met alleen bestandsnamen is onvoldoende. |

Het script gebruikt geen veronderstelde scanner- of API-headers behalve de configureerbare standaard `File Name`. Headers en labelvelden verschillen per export. Bekijk het echte bestand en geef bijvoorbeeld `-PathColumn 'Volledig pad' -LabelColumn 'Huidig label'` op als dat exact de aanwezige headers zijn. De voorbeeldnamen `Huidig label` en `Matchstatus` hieronder zijn eigen voorbeeldheaders, geen beloofde Microsoft-velden.

Er wordt geen SharePoint-URL naar UNC vertaald. Er wordt ook geen pad samengesteld uit een repository en een losse bestandsnaam. Heb je alleen cloudlocaties, stop dan deze route. Een eventuele afzonderlijk gecontroleerde inventaris moet het oorspronkelijke volledige UNC-bestandspad aantonen; het script verzint die koppeling niet.

## Een bestaand scanner-rapport gebruiken

Gebruik bij voorkeur al beschikbare rapporten. Microsoft beschrijft het pad hierboven en CSV-details per bestand. Het portal toont alleen de laatste scan; oudere rapporten staan op de scannercomputer en kunnen gecomprimeerd zijn. Selecteer zelf het juiste uitgepakte CSV-bestand. Een latere scan is doorgaans incrementeel, dus een rapport is niet vanzelf een complete inventaris. Bij `Info types to be discovered = Policy only` kunnen detailrapporten beperkt zijn tot bestanden die aan geconfigureerde automatische classificatievoorwaarden voldoen. [1]

Inventariseer de beschikbare lokale rapporten op de scannercomputer, in de bevoegde scannercontext. Deze code leest alleen de rapportmap; hij start geen scan:

```powershell
$rapportmap = Join-Path $env:LOCALAPPDATA 'Microsoft\MSIP\Scanner\Reports'
Get-ChildItem -LiteralPath $rapportmap -File -Filter '*.csv' -Recurse -ErrorAction Stop |
    Select-Object FullName, LastWriteTime, Length |
    Sort-Object LastWriteTime -Descending
```

Kies het detailrapport van de juiste repository en scanronde op basis van de inhoud, niet alleen de nieuwste datum. De map onder je eigen interactieve account is niet automatisch de rapportmap van het scannerserviceaccount. Laat de bevoegde beheerder het juiste rapport beschikbaar maken; het script neemt geen serviceaccount over.

Laat bij een benodigde nieuwe scan de bevoegde scannerbeheerder de toegewezen repositories en detectie-instellingen controleren. Microsoft documenteert `Enforce sensitivity labeling policy = Off` voor de initiële ontdekkingsconfiguratie. Controleer daarnaast DLP: DLP-acties kunnen bestandsrechten beperken, onafhankelijk van de bedoeling om uitsluitend te inventariseren. Start hier geen scan en activeer geen DLP-regels of afdwinging om alleen deze XLSX te maken. Dit script bevat daarom geen `Start-Scan` of configuratiewijzigingen. [2]

Een ontdekkingsrapport kan gevonden informatietypen, een voorgesteld label of andere resultaten bevatten. Controleer welke betekenis het gekozen veld heeft. Noem een voorgesteld label geen reeds toegepast label en noem een DLP-match geen sensitivitylabel.

## Vereisten en veilige selectie

Gebruik Windows PowerShell **5.1** of nieuwer met een vooraf goedgekeurde installatie van **ImportExcel**. Excel zelf is niet vereist. Het script installeert niets automatisch. Voor alleen deze lokale conversie zijn geen Purview-credentials nodig.

```powershell
Get-Module -ListAvailable ImportExcel
Get-Help .\scripts\Export-PurviewPrivacyLabels.ps1 -Full
```

De uitvoermap moet al bestaan. Kies één expliciete selectieroute:

- `-LabelColumn ... -LabelNames ...`: exacte waarden, zonder onderscheid in hoofdletters; geen wildcard- of deelwoordzoekactie.
- `-FilterColumn ... -FilterValues ...`: exacte waarden in een zelfgekozen kolom, bijvoorbeeld een gecontroleerde matchstatus.
- `-IncludeAllRows`: bevestig dat alle gegevensrijen in dit aangeleverde bestand bewust voor markering zijn geselecteerd.

`LabelNames` en het kolomfilter mogen samen; dan moeten beide passen. `IncludeAllRows` mag niet samen met deze filters. `LabelColumn` zonder `LabelNames` kopieert alleen context. Het selecteert geen rijen. Er is geen ingebouwde lijst met privacygevoelige labels.

`RepositoryRoot` is zowel de waarde voor kolom A als de toegestane scope. Alle geselecteerde bestandspaden moeten strikt onder die root liggen. De controle is tekstueel, zonder toegang tot de share. Een pad mag onderliggende mappen bevatten. `\\fs01\Data2\a.docx` valt niet onder `\\fs01\Data`.

De bron moet individuele bestanden aanduiden. Zonder bronbestand te openen kan het script niet bewijzen of een UNC-object een bestand of map is. Het weigert lege of relatieve paden, URL's, lokale paden, apparaatpaden, afsluitende backslashes, puntsegmenten en onduidelijke padonderdelen. Een bestandsnaam zonder extensie is toegestaan; een betrouwbare bestandsexport blijft vereist.

## CSV omzetten

Stel dat een gecontroleerde CSV deze eigen voorbeeldindeling heeft:

```csv
File Name;Huidig label;Matchstatus
\\fs01\Data\HR\Dossier\brief.docx;Vertrouwelijk;Beoordeeld
\\fs01\Data\Publicaties\folder.pdf;Openbaar;Beoordeeld
```

Selecteer alleen de intern gekozen labelwaarden:

```powershell
.\scripts\Export-PurviewPrivacyLabels.ps1 `
    -InputPath 'C:\Werk\scanner-selectie.csv' `
    -OutputPath 'C:\Werk\privacy.xlsx' `
    -RepositoryRoot '\\fs01\Data' `
    -PathColumn 'File Name' `
    -LabelColumn 'Huidig label' `
    -LabelNames 'Vertrouwelijk','Strikt vertrouwelijk' `
    -Delimiter ';' -Encoding 'utf-8'
```

Of selecteer met een expliciete beoordelingsstatus. Gebruik bij een DLP-export een eigen, inhoudelijk beoordeelde selectie; de scriptparameters bewijzen geen DLP-semantiek:

```powershell
.\scripts\Export-PurviewPrivacyLabels.ps1 `
    -InputPath 'C:\Werk\beoordeelde-matches.csv' `
    -OutputPath 'C:\Werk\privacy-matches.xlsx' `
    -RepositoryRoot '\\fs01\Data' `
    -PathColumn 'File Name' `
    -FilterColumn 'Matchstatus' -FilterValues 'Beoordeeld' `
    -OutputLabel 'Handmatig geselecteerde matches' `
    -Delimiter ';' -Encoding 'windows-1252'
```

`Delimiter` is één teken, standaard een komma. Voor tabs: `` -Delimiter "`t" ``. `Encoding` is standaard `utf-8`; bijvoorbeeld `Unicode`, `utf-16` en `windows-1252` zijn ook mogelijk wanneer de runtime ze ondersteunt. De gekozen codering moet passen bij het bestand, inclusief een eventuele BOM. Er is geen automatische omschakeling naar een andere BOM-codering. Ongeldige bytevolgorden veroorzaken een fout.

## XLSX en afwijkende headers

```powershell
.\scripts\Export-PurviewPrivacyLabels.ps1 `
    -InputPath 'C:\Werk\geselecteerde-export.xlsx' `
    -WorksheetName 'Bestanden' -HeaderRow 3 `
    -PathColumn 'Volledig pad' `
    -RepositoryRoot '\\fs01\Data\HR' `
    -IncludeAllRows `
    -OutputPath 'C:\Werk\privacy-hr.xlsx'
```

Zonder `WorksheetName` wordt het eerste werkblad gelezen. `HeaderRow` is standaard 1. In XLSX is dit het fysieke rijnummer; in CSV telt het logische, niet-lege records, ook als een geciteerd veld regeleinden bevat. De headers moeten aaneengesloten, niet leeg en uniek zijn. Namen worden zonder hoofdletteronderscheid vergeleken en omringende spaties worden genegeerd.

XLSX-formules in de headerrij of gebruikte bronkolommen worden geweigerd; lever vaste waarden aan. Geheel lege XLSX-rijen worden geteld en overgeslagen. De CSV-lezer slaat geheel lege regels over. CSV-records met een afwijkend aantal velden, onleesbare bestanden en ongeldige geselecteerde paden veroorzaken een fout, geen gedeeltelijk resultaat. Rijen die niet aan een expliciet filter voldoen tellen als uitgesloten; daarvan wordt geen uitvoerpad gemaakt.

## Gedocumenteerde cloudexport, los van conversie

`Export-ContentExplorerData` bestaat en is beschikbaar in **Security & Compliance PowerShell**, via de vooraf beschikbare module `ExchangeOnlineManagement`. Gebruik een geautoriseerd account met passende Purview-licenties en rollen, en alleen de expliciet toegewezen site en het gekozen label. De rollen voor itemlijsten en inhoud verschillen; laat de beheerder bepalen welke rechten nodig zijn. Omzeil geen RBAC en vraag geen inhoudstoegang als een toegestane lijstexport volstaat. [3] [4] [5]

Onderstaand commando exporteert één pagina met de details voor **één sensitivitylabel** binnen **één SharePoint-site**. De placeholders zijn bewust geen echte accounts of tenants. Vul alle waarden zelf in; voer niet onbedoeld tenantbreed uit.

```powershell
Import-Module ExchangeOnlineManagement -ErrorAction Stop
$upn = Read-Host 'UPN van het geautoriseerde account'
$labelnaam = Read-Host 'Exacte sensitivitylabelnaam'
$siteUrl = Read-Host 'Exacte toegewezen SharePoint-site-URL'
if ([string]::IsNullOrWhiteSpace($upn) -or
    [string]::IsNullOrWhiteSpace($labelnaam) -or
    [string]::IsNullOrWhiteSpace($siteUrl)) {
    throw 'Account, labelnaam en site-URL zijn verplicht.'
}
Connect-IPPSSession -UserPrincipalName $upn -ErrorAction Stop
try {
    $pagina = @(Export-ContentExplorerData `
        -TagType Sensitivity -TagName $labelnaam `
        -Workload SPO -SiteUrl $siteUrl -PageSize 1000 -ErrorAction Stop)
    $pagina | Format-List *
    # Inspectie in de sessie; nog geen lokale export en geen omzetting naar UNC.
}
finally {
    Disconnect-ExchangeOnline -Confirm:$false
}
```

Voor **OneDrive** is `-Workload ODB` gedocumenteerd, eveneens met `-SiteUrl`. Voor een sensitive-information-type-selectie gebruik je expliciet `-TagType SensitiveInformationType -TagName 'gekozen informatietype'`; dat is geen export van toegepaste sensitivitylabels en ook geen bewijs van een DLP-beleidsmatch. `Retention` betreft bewaarbeleid en is weer een andere selectie. [3]

Microsoft documenteert de uitvoer als een array: element 0 bevat onder meer `RecordsReturned`, `MorePagesAvailable` en `PageCookie`; vanaf element 1 volgen de records. Bij meer pagina's herhaal je **dezelfde query met dezelfde scope**, nu met `-PageCookie` en de ontvangen cookie. Bewaar de laatste cookie om na een fout gecontroleerd te kunnen hervatten; verbind opnieuw bij een verlopen sessie. Een pagina is geen volledige export. De standaardgrootte is 100 en de gedocumenteerde bovengrens 10000. [3]

Dit voorbeeld forceert geen vast recordschema en maakt geen ongeteste pagineringswrapper. Inspecteer eerst je werkelijke respons; sla uitsluitend de gecontroleerde records op, niet het metadata-element. Exporteer pas naar een nieuwe lokale CSV nadat alle bedoelde pagina's succesvol zijn ontvangen. Bewaar een onvolledige export herkenbaar apart en voer die niet als volledige inventaris in. De portalexport kan ook worden gebruikt; die exporteert de lijst waarop de huidige weergave is gericht. Content Explorer is een momentopname met verwerkingsvertraging en geen live bestandssysteeminventaris. [4]

Een cloudexport met SharePoint-URL's blijft **ongeschikt** als direct invoerbestand voor deze UNC-converter. Het live commando hierboven is documentatie voor geautoriseerd uitlezen, geen garantie dat de cloudlocaties op de on-premises bronstructuur passen.

## Fouten, bestaande uitvoer en gegevensbescherming

Zonder `-Overwrite` wordt een bestaand uitvoerbestand nooit vervangen. Met `-Overwrite` vindt vervanging pas plaats na volledige validatie en het schrijven van een tijdelijke XLSX in dezelfde uitvoermap. Bij een fout blijft een bestaand resultaat staan. Als het bestandssysteem veilige vervanging niet ondersteunt, stopt het script; er is geen verwijder-en-vervangterugval.

Een lege invoer, een header zonder gegevens of een filter zonder resultaten eindigt met een duidelijke fout en **zonder nieuwe XLSX**. Het script maakt geen header-only resultaat. Dubbele gegevensrijen blijven behouden; er wordt geen onzichtbare deduplicatie of labelsamenvoeging gedaan. Bij succes toont het een object met `OutputPath`, `InputRows`, `ExportedRows`, `ExcludedRows` en `BlankXlsxRows`.

Bewaar bronexport, tijdelijke bestanden en uitvoer in een afgeschermde werkmap. Ze bevatten mogelijk gevoelige paden en classificatiegegevens. Publiceer ze niet in Git. Het script ontdekt geen extra repositories, verzamelt geen bestanden buiten de invoer en maakt geen netwerkverbinding behalve wanneer je zelf invoer of uitvoer op een netwerkshare plaatst. Geselecteerde rijen buiten `RepositoryRoot` worden geweigerd; verwerk zulke scopes zo nodig afzonderlijk.

## Korte lokale controle

1. Maak de fictieve CSV uit het voorbeeld in een tijdelijke werkmap. Er hoeft geen echte share `\\fs01\Data` te bestaan. Voer het eerste CSV-commando uit met die lokale proefinvoer. Verwacht één rij met `Repository = \\fs01\Data`, het volledige pad in kolom B en `Vertrouwelijk` in kolom C.
2. Controleer met `Import-Excel 'C:\Werk\privacy.xlsx'` de headers en waarden. Open de XLSX ook in de app nadat een passende proef-bronstructuur is geladen. Controleer welke zichtbare map het icoon krijgt; kolom C maakt geen nieuwe labelcategorie.
3. Herhaal zonder `-Overwrite`: verwacht een fout en een ongewijzigd uitvoerbestand. Herhaal bewust met `-Overwrite`: verwacht vervanging na een geslaagde conversie.
4. Verander het geselecteerde pad achtereenvolgens in een SharePoint-URL, `brief.docx`, `C:\Data\brief.docx`, `\\fs01\Data2\brief.docx` en `\\fs01\Data\HR\`. Iedere poging moet stoppen zonder nieuwe uitvoer.
5. Test een ontbrekende of dubbele header, een onleesbare bron, een verkeerd scheidingsteken en een onbekend werkblad. Iedere lees- of validatiefout moet zichtbaar zijn. Test ook een lege CSV, een header-only CSV en een filter zonder overeenkomst: steeds geen nieuwe XLSX.
6. Sla de voorbeeldgegevens op in een XLSX-werkblad `Bestanden`, met de header op rij 3. Controleer `WorksheetName` en `HeaderRow`. Test ten slotte een niet-ASCII-bestandsnaam met de juiste CSV-codering en een gebruikte XLSX-cel met een formule; die formule moet worden geweigerd.

Synthetische controles zijn uitgevoerd met PowerShell 7.7 op Linux arm64 en ImportExcel 7.8.10: CSV/XLSX, twee of drie uitvoerkolommen, exacte filters, afwijkende headerrij, UNC-scope, geweigerde URL's en relatieve paden, bestaande uitvoer, lege resultaten, foutieve headers, UTF-8 met BOM, Windows-1252 en formuleweigering. De geschreven labeltekst wordt als tekst opgeslagen, ook als die met `=` begint.

Dezelfde controles horen op de doelomgeving met Windows PowerShell 5.1 en de daar goedgekeurde ImportExcel-versie te worden herhaald. Ze bewijzen de lokale conversie en het app-contract, niet tenantrechten of volledigheid van een echte scan.

## Microsoft-bronnen

Officiële documentatie geraadpleegd op 29 december 2026. De tabel bovenaan koppelt de bronnen aan de gekozen route; hieronder staan de directe verwijzingen.

[1]: https://learn.microsoft.com/en-us/purview/deploy-scanner-manage "Scanner uitvoeren, rapportmap, CSV-details en incrementele scans"
[2]: https://learn.microsoft.com/en-us/purview/deploy-scanner-configure-install "Scanner configureren, repositories, Enforce Off en DLP-acties"
[3]: https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/export-contentexplorerdata?view=exchange-ps "Export-ContentExplorerData: syntax, labeltypen, scope en paginering"
[4]: https://learn.microsoft.com/en-us/purview/data-classification-content-explorer "Content Explorer: rollen, export, classificaties en verwerkingsvertraging"
[5]: https://learn.microsoft.com/en-us/powershell/exchange/connect-to-scc-powershell?view=exchange-ps "Interactief verbinden met Security and Compliance PowerShell"
