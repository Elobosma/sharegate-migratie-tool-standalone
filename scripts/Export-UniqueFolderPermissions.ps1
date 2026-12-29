#Requires -Version 5.1
<#
.SYNOPSIS
Exporteert mappen met een eigen NTFS-DACL-kenmerk naar een lokaal XLSX-bestand.
.DESCRIPTION
Uniek betekent AreAccessRulesProtected OF minstens een ACE met IsInherited=false.
Dus ook bij ingeschakelde erfenis kan een map expliciete ACE's hebben. De kolom
reden noemt 'erfenis uit', 'expliciete ACE', of beide. Alleen protected testen mist
zulke mappen. Er volgt geen vergelijking met de ACL van de bovenliggende map.
Dit zijn NTFS-DACL-kenmerken, geen SMB-sharerechten, effectieve rechten of SACL-audit.
Groepslidmaatschappen en allow/deny worden niet doorgerekend. De owner is een SID;
er wordt geen uitgebreide lijst van identiteiten of ACE's opgenomen.
De eerste kolommen zijn exact Locatie en bron, geschikt voor de rechtenimport.
Geen treffers levert een geldig eerste werkblad met alleen de kolomkoppen op.
De bron wordt alleen gelezen. Verborgen mappen worden meegenomen, reparsepunten
worden met waarschuwing overgeslagen; de root mag geen reparsepunt zijn.
ImportExcel moet al beschikbaar zijn; geen installatie, Excel COM of beleidswijziging.
Rijen en XLSX-cellen kosten geheugen. De scan is geen consistente momentopname.
.PARAMETER RootPath
Verplicht UNC-pad of absoluut Windows-mappad, bijvoorbeeld \\SERVER\SHARE of C:\BRON.
.PARAMETER OutputPath
Verplicht lokaal .xlsx-bestand in een bestaande map buiten de bron.
Daarnaast ontstaat <bestandsnaam>.fouten.csv, ook bij een afgebroken scan.
.PARAMETER LocatieCode
Optioneel, standaard leeg. TEST kan als proefwaarde worden meegegeven.
.PARAMETER MaxDepth
Root is 0. -1 is de standaard en scant alles; 0 leest uitsluitend de root-ACL.
.PARAMETER AllowPartial
Staat na leesfouten expliciet een onvolledig XLSX toe, met waarschuwing en status
op Scaninformatie. Standaard STOP: foutenrapport en geen nieuw of vervangen XLSX.
Een ongeldige of onleesbare root wordt altijd geweigerd.
.PARAMETER Overwrite
Staat vervanging van bestaande uitvoer en foutenrapport toe. De voorcontrole
vindt plaats voor de scan en module-import. Een oud XLSX blijft bij scanuitval
ongewijzigd en is dan dus geen resultaat van deze scan.
.EXAMPLE
.\Export-UniqueFolderPermissions.ps1 -RootPath '\\SERVER\SHARE' -OutputPath 'C:\UITVOER\rechten.xlsx' -LocatieCode TEST
.EXAMPLE
.\Export-UniqueFolderPermissions.ps1 -RootPath 'C:\BRON' -OutputPath 'C:\UITVOER\rechten.xlsx' -MaxDepth 0 -Overwrite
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
Invoke-ShareInventory -Mode Rechten @PSBoundParameters
