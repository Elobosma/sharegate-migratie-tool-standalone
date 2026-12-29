#Requires -Version 5.1
# Alleen fictieve waarnemingen; geen echte Windows-ACL-wijzigingen of tenantverbinding.
$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path -Parent $PSScriptRoot) 'scripts/Inventory.Common.ps1')
Import-Module ImportExcel -ErrorAction Stop
$base = Join-Path ([IO.Path]::GetTempPath()) ('inventory-test-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($base)
function Assert([bool]$Condition, [string]$Description) {
    if (-not $Condition) { throw "MISLUKT: $Description" }
    Write-Host "GOED: $Description"
}
try {
$rows = New-Object 'System.Collections.Generic.List[object]'
Write-InventoryWorkbook -Rows $rows -Headers @('Locatie','bron','reden','AreAccessRulesProtected','owner') -Details ([ordered]@{Status='Volledig'}) -Path "$base/leeg.xlsx" -Overwrite
$book = Open-ExcelPackage "$base/leeg.xlsx"
Assert ($book.Workbook.Worksheets[1].Dimension.End.Row -eq 1) 'Leeg rechtenbestand heeft uitsluitend een kopregel'
Assert ($book.Workbook.Worksheets[1].Cells[1,1].Text -ceq 'Locatie') 'Eerste kolom is exact Locatie'
Assert ($book.Workbook.Worksheets[1].Cells[1,2].Text -ceq 'bron') 'Tweede kolom is exact bron'
$book.Dispose()
$rows.Add(@('=TEST','C:\BRON',''))
Write-InventoryWorkbook -Rows $rows -Headers @('Locatie','bron','url voorstel') -Details ([ordered]@{Status='Volledig'}) -Path "$base/waarden.xlsx" -Overwrite
$book = Open-ExcelPackage "$base/waarden.xlsx"
Assert ($book.Workbook.Worksheets[1].Cells[2,1].Formula -eq '') 'Waarden met gelijkteken worden geen formule'
Assert ($book.Workbook.Worksheets[1].Cells[2,1].Text -ceq '=TEST') 'Waarde met gelijkteken blijft intact'
Assert ($book.Workbook.Worksheets[1].Cells[1,3].Text -ceq 'url voorstel') 'Derde structuurkolom is exact url voorstel'
Assert ($book.Workbook.Worksheets[1].Cells[2,3].Text -eq '') 'Geen doelgissing'
$book.Dispose()
$blocked = $false
try { Write-InventoryWorkbook -Rows $rows -Headers @('Locatie','bron','url voorstel') -Details ([ordered]@{Status='Volledig'}) -Path "$base/waarden.xlsx" } catch { $blocked = $true }
Assert $blocked 'Bestaand XLSX wordt zonder Overwrite niet vervangen'
$blocked = $false
try { Resolve-InventoryPaths -RootPath 'C:\BRON' -OutputPath 'C:\UITVOER\test.xlsx' } catch { $blocked = $_.Exception.Message -match 'Windows' }
if ($env:OS -ne 'Windows_NT') { Assert $blocked 'Niet-Windows wordt geweigerd' }

# Hierna worden uitsluitend bronwaarnemingen gesimuleerd, geen echt Windows-bestandssysteem.
function Resolve-InventoryPaths {
    param($RootPath,$OutputPath,[switch]$Overwrite)
    foreach ($path in @($OutputPath,($OutputPath -replace '\.xlsx$','.fouten.csv'))) {
        if ((Test-Path -LiteralPath $path) -and -not $Overwrite) { throw 'Bestaand uitvoerbestand' }
    }
    [pscustomobject]@{ Root='C:\BRON'; Output=$OutputPath; Report=($OutputPath -replace '\.xlsx$','.fouten.csv') }
}
function Import-Module { param($Name) }
$script:scenario = 'structuur'
$script:seen = New-Object 'System.Collections.Generic.List[string]'
function Get-Item {
    param($LiteralPath,[switch]$Force)
    if ($LiteralPath -notlike 'C:\BRON*') { return Microsoft.PowerShell.Management\Get-Item -LiteralPath $LiteralPath -Force:$Force }
    $script:seen.Add($LiteralPath)
    $attributes = [IO.FileAttributes]::Directory
    if ($script:scenario -eq 'rootkoppeling' -or $LiteralPath -like '*koppeling') { $attributes = $attributes -bor [IO.FileAttributes]::ReparsePoint }
    [pscustomobject]@{ FullName=$LiteralPath; PSIsContainer=$true; Attributes=$attributes }
}
function Get-ChildItem {
    param($LiteralPath,[switch]$Directory,[switch]$Force)
    if ($script:scenario -eq 'leesfout') { throw 'Gesimuleerde leesfout' }
    if ($LiteralPath -eq 'C:\BRON') {
        foreach ($name in @('kind','koppeling')) { Get-Item -LiteralPath "C:\BRON\$name" }
    } elseif ($LiteralPath -eq 'C:\BRON\kind') { Get-Item -LiteralPath 'C:\BRON\kind\dieper' }
}
function Get-Acl {
    param($LiteralPath)
    $acl = [pscustomobject]@{AreAccessRulesProtected=($script:scenario -eq 'beschermd')}
    $acl | Add-Member ScriptMethod GetAccessRules { param($a,$b,$c); [pscustomobject]@{IsInherited=($script:scenario -ne 'expliciet')} }
    $acl | Add-Member ScriptMethod GetOwner { param($type); [pscustomobject]@{Value='S-1-0-0'} }
    $acl
}
function Get-BookRows([string]$Path) {
    $book = Open-ExcelPackage $Path
    try { $book.Workbook.Worksheets[1].Dimension.End.Row - 1 } finally { $book.Dispose() }
}
Invoke-ShareInventory -Mode Structuur -RootPath 'C:\BRON' -OutputPath "$base/diepte0.xlsx" -MaxDepth 0 -Overwrite | Out-Null
Assert ((Get-BookRows "$base/diepte0.xlsx") -eq 1) 'Gesimuleerd: MaxDepth 0 bevat alleen root'
$script:seen.Clear()
Invoke-ShareInventory -Mode Structuur -RootPath 'C:\BRON' -OutputPath "$base/diepte1.xlsx" -MaxDepth 1 -Overwrite | Out-Null
Assert ((Get-BookRows "$base/diepte1.xlsx") -eq 2) 'Gesimuleerd: MaxDepth 1, kind inbegrepen en koppeling uitgesloten'
Assert (-not $script:seen.Contains('C:\BRON\kind\dieper')) 'Gesimuleerd: grensdiepte niet doorgelopen'
Invoke-ShareInventory -Mode Structuur -RootPath 'C:\BRON' -OutputPath "$base/volledig.xlsx" -Overwrite | Out-Null
Assert ((Get-BookRows "$base/volledig.xlsx") -eq 3) 'Gesimuleerd: -1 scant alle gewone mapniveaus'
foreach ($scenario in @('expliciet','beschermd','geerfd')) {
    $script:scenario = $scenario
    Invoke-ShareInventory -Mode Rechten -RootPath 'C:\BRON' -OutputPath "$base/$scenario.xlsx" -MaxDepth 0 -Overwrite | Out-Null
    $expected = if ($scenario -eq 'geerfd') {0} else {1}
    Assert ((Get-BookRows "$base/$scenario.xlsx") -eq $expected) "Gesimuleerd: uniek-criterium $scenario"
}
$script:scenario = 'leesfout'
$blocked = $false
try { Invoke-ShareInventory -Mode Structuur -RootPath 'C:\BRON' -OutputPath "$base/stop.xlsx" -Overwrite | Out-Null } catch { $blocked = $true }
Assert ($blocked -and -not (Test-Path "$base/stop.xlsx") -and (Test-Path "$base/stop.fouten.csv")) 'Gesimuleerd: standaard STOP met rapport, zonder XLSX'
Invoke-ShareInventory -Mode Structuur -RootPath 'C:\BRON' -OutputPath "$base/partial.xlsx" -AllowPartial -Overwrite | Out-Null
$book = Open-ExcelPackage "$base/partial.xlsx"
Assert ($book.Workbook.Worksheets[2].Cells[1,2].Text -like 'ONVOLLEDIG*') 'Gesimuleerd: AllowPartial markeert onvolledige inventaris'
$book.Dispose()
$script:scenario = 'rootkoppeling'
$blocked = $false
try { Invoke-ShareInventory -Mode Structuur -RootPath 'C:\BRON' -OutputPath "$base/rootkoppeling.xlsx" -AllowPartial -Overwrite | Out-Null } catch { $blocked = $true }
Assert ($blocked -and -not (Test-Path "$base/rootkoppeling.xlsx")) 'Gesimuleerd: rootkoppeling geweigerd, ook met AllowPartial'
Write-Host 'ALLE CONTROLES GESLAAGD; GEEN LIVE WINDOWS- OF NTFS-TEST.'

} finally {
    [IO.Directory]::Delete($base, $true)
}
