#Requires -Version 5.1
<#
.SYNOPSIS
Exporteert uitsluitend de mappenstructuur naar een lokaal XLSX-bestand.
.DESCRIPTION
Leest de bron zonder wijzigingen. De eerste kolommen zijn exact Locatie, bron,
url voorstel; die derde kolom blijft leeg. Het eerste werkblad past bij de
bestaande XLSX-import. ImportExcel moet al beschikbaar zijn; geen installatie,
Excel COM of beleidswijziging. Rijen en XLSX-cellen kosten geheugen bij grote scans.
Verborgen mappen worden meegenomen; reparsepunten worden met waarschuwing
uitgesloten en een reparsepunt als root wordt geweigerd. Bestanden vallen buiten
het bereik. De scan is geen momentopname: gebruik bij voorkeur een rustige bron.
.PARAMETER RootPath
Verplicht UNC-pad of absoluut Windows-mappad, bijvoorbeeld \\SERVER\SHARE of C:\BRON.
.PARAMETER OutputPath
Verplicht lokaal .xlsx-bestand in een bestaande map buiten de bron.
Daarnaast ontstaat <bestandsnaam>.fouten.csv met fouten en overgeslagen koppelingen.
.PARAMETER LocatieCode
Optionele locatiecode, standaard leeg. Gebruik bijvoorbeeld TEST voor een proef.
.PARAMETER MaxDepth
Root is 0. Standaard -1 scant alle niveaus; 2 omvat root, kinderen en kleinkinderen.
Een dieptelimiet is een bewust beperkt bereik, geen leesfout.
.PARAMETER AllowPartial
Alleen hiermee mag bij leesfouten een onvolledig XLSX ontstaan, met waarschuwing
en status op werkblad Scaninformatie. Standaard stopt de scan bij de eerste fout,
schrijft het foutenrapport en maakt of vervangt geen XLSX.
.PARAMETER Overwrite
Staat vervanging van bestaande uitvoer en foutenrapport toe. Zonder deze optie
worden beide paden gecontroleerd voordat de bron of ImportExcel wordt gelezen.
Een bestaand XLSX blijft bij een afgebroken scan ongewijzigd; verwar dat niet met
het resultaat van de afgebroken scan. De oude uitvoer wordt niet vooraf verwijderd.
.EXAMPLE
.\Export-ShareStructure.ps1 -RootPath '\\SERVER\SHARE' -OutputPath 'C:\UITVOER\structuur.xlsx' -LocatieCode TEST -MaxDepth 2
.EXAMPLE
.\Export-ShareStructure.ps1 -RootPath 'C:\BRON' -OutputPath 'C:\UITVOER\structuur.xlsx' -AllowPartial -Overwrite
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][string]$RootPath,
    [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][string]$OutputPath,
    [AllowEmptyString()][string]$LocatieCode = '',
    [ValidateRange(-1, 2147483647)][int]$MaxDepth = -1,
    [switch]$AllowPartial,
    [switch]$Overwrite
)
. (Join-Path $PSScriptRoot 'Inventory.Common.ps1')
Invoke-ShareInventory -Mode Structuur @PSBoundParameters
