# ShareGate Migratie Tool — standalone

Versie **v1.22.3**. Een lokale tool voor het voorbereiden van mappenstructuren voor Teams en SharePoint en het exporteren van migratie-invoer. De tool voert zelf geen SharePoint-migratie uit.

## Downloaden en starten

1. Open de [laatste release](https://github.com/Elobosma/sharegate-migratie-tool-standalone/releases/latest).
2. Download `sharegate-migratie-tool-v1.22.3-standalone.zip` en pak deze uit. De ZIP bevat uitsluitend één HTML-bestand.
3. Open `sharegate-migratie-tool-v1.22.3-standalone.html` in een actuele versie van Microsoft Edge of Google Chrome.

Het HTML-bestand kan ook rechtstreeks uit de release worden gedownload. Sla het lokaal op voordat je het opent. Er is geen installatie, webserver of internetverbinding nodig. Alle benodigde scripts en stijlen zijn in het HTML-bestand opgenomen.

## Functies

- Bronstructuren importeren uit CSV, XLSX of JSON.
- Unieke rechten uit een Excelbestand importeren en met een sleutel markeren.
- Privacylabels uit een Purview-Excelbestand importeren. De kolom `File Name` (standaard kolom B) bevat de bestandspaden. De passende zichtbare map krijgt een paars privacy-icoon.
- Doelstructuren voor Teams en SharePoint voorbereiden en exporteren. De provisioning-JSON bevat de categorieprefix in `name`, bijvoorbeeld `afd-cardiologie`.
- Het migratielogboek exporteren als XLSX, CSV of JSON.
- Sessies als JSON opslaan en later opnieuw openen.

## Gegevens en voortgang

Importbestanden worden lokaal in de browser verwerkt. Werkgegevens worden waar mogelijk in de browseropslag bewaard. Sla een sessiebestand op om de voortgang veilig te stellen; grote structuren kunnen de browseropslaglimiet overschrijden. Het wissen van browsergegevens kan opgeslagen voortgang verwijderen.

De download bevat geen ingevoerde migratiegegevens. Publiceer zelf geen sessies, importbestanden of logboeken met persoonsgegevens of vertrouwelijke paden in deze openbare repository.

## Distributie

Deze repository bevat alleen de gebruiksklare standalone-distributie en deze gebruiksaanwijzing. Er zijn geen losse JavaScript-chunks of assetmappen nodig.
