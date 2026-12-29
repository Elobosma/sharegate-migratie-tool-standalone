#Requires -Version 5.1
# Lokale Purview-conversietests; geen tenantverbinding, echte share of labelwijziging.
$ErrorActionPreference = 'Stop'
$scriptPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'scripts/Export-PurviewPrivacyLabels.ps1'
Import-Module ImportExcel -ErrorAction Stop
$work = Join-Path ([System.IO.Path]::GetTempPath()) ('purview-validation-' + [guid]::NewGuid().ToString('N'))
[void][System.IO.Directory]::CreateDirectory($work)
$csv = Join-Path $work 'input.csv'
$out = Join-Path $work 'privacy.xlsx'
function Assert-Fails {
    param([scriptblock]$Operation, [string]$Name)
    $failed = $false
    try { & $Operation } catch { $failed = $true; Write-Host ('EXPECTED ' + $Name + ': ' + $_.Exception.Message) }
    if (-not $failed) { throw ('Expected refusal: ' + $Name) }
}
function Set-GoodCsv {
    @('File Name;Huidig label;Matchstatus', '\\fs01\Data\HR\Dossier\brief.docx;Vertrouwelijk;Beoordeeld', '\\fs01\Data\Publicaties\folder.pdf;Openbaar;Beoordeeld') | Set-Content -LiteralPath $csv -Encoding utf8
}
try {
Set-GoodCsv
$opts = @{ InputPath = $csv; OutputPath = $out; RepositoryRoot = '\\fs01\Data'; PathColumn = 'File Name'; LabelColumn = 'Huidig label'; LabelNames = @('vertrouwelijk'); Delimiter = ';'; Encoding = 'utf-8' }
$r = & $scriptPath @opts
$r | Format-List
$d = @(Import-Excel $out)
if ($d.Count -ne 1 -or $d[0].'File Name' -ne '\\fs01\Data\HR\Dossier\brief.docx' -or $d[0].Repository -ne '\\fs01\Data') { throw 'Incorrect output' }
if ((@($d[0].PSObject.Properties.Name) -join ',') -ne 'Repository,File Name,Label') { throw 'Incorrect header order' }
'CSV FILTER OK'
Assert-Fails { & $scriptPath @opts } 'No overwrite'
$r = & $scriptPath @opts -Overwrite
if ($r.ExportedRows -ne 1) { throw 'Overwrite failed' }
'OVERWRITE OK'
foreach ($bad in @('https://contoso.sharepoint.com/sites/HR/a.docx', 'a.docx', 'C:\Data\a.docx', '\\fs01\Data2\a.docx', '\\fs01\Data\HR\', '\\fs01\Data\..\a.docx')) {
    @('File Name;Huidig label;Matchstatus', ("$bad;Vertrouwelijk;Beoordeeld")) | Set-Content $csv -Encoding utf8
    $before = (Get-FileHash $out).Hash
    Assert-Fails { & $scriptPath @opts -Overwrite } ('Bad path ' + $bad)
    if ((Get-FileHash $out).Hash -ne $before) { throw 'Output changed on error' }
}
'INVALID PATHS PRESERVE OUTPUT OK'
'File Name;Huidig label;Matchstatus' | Set-Content $csv -Encoding utf8
Assert-Fails { & $scriptPath @opts -Overwrite } 'Header only'
Set-GoodCsv
Assert-Fails { & $scriptPath @opts -Overwrite -LabelNames $null } 'Null label selection'
Assert-Fails { & $scriptPath @opts -Overwrite -LabelNames 'Bestaat niet' } 'No matching rows'
$inputXlsx = Join-Path $work 'source.xlsx'
@([pscustomobject][ordered]@{ 'Volledig pad' = '\\fs01\Data\HR\café.docx'; 'Huidig label' = 'Vertrouwelijk' }) | Export-Excel $inputXlsx -WorksheetName Bestanden -StartRow 3
$xopts = @{ InputPath = $inputXlsx; OutputPath = (Join-Path $work 'privacy-xlsx.xlsx'); RepositoryRoot = '\\fs01\Data'; PathColumn = 'Volledig pad'; WorksheetName = 'Bestanden'; HeaderRow = 3; IncludeAllRows = $true; OutputLabel = '=geen formule' }
$r = & $scriptPath @xopts
$r | Format-List
$d = @(Import-Excel $xopts.OutputPath)
if ($d[0].'File Name' -ne '\\fs01\Data\HR\café.docx' -or $d[0].Label -ne '=geen formule') { throw 'Incorrect XLSX conversion' }
$p = Open-ExcelPackage $xopts.OutputPath
if ($p.Workbook.Worksheets['Privacylabels'].Cells[2, 3].Formula) { throw 'Formula injection' }
$p.Dispose()
'XLSX SHEET ROW LABEL TEXT OK'
Assert-Fails { & $scriptPath @xopts -Overwrite -WorksheetName 'Onbekend' } 'Unknown worksheet'
$p = Open-ExcelPackage $inputXlsx
$p.Workbook.Worksheets['Bestanden'].Cells[4, 1].Formula = '"\\fs01\Data\a.docx"'
$p.Save(); $p.Dispose()
Assert-Fails { & $scriptPath @xopts -Overwrite } 'Formula source'
Set-GoodCsv
$base = @{ InputPath = $csv; OutputPath = (Join-Path $work 'two-columns.xlsx'); RepositoryRoot = '\\fs01\Data'; Delimiter = ';'; IncludeAllRows = $true }
$r = & $scriptPath @base
$d = @(Import-Excel $base.OutputPath)
if ($d.Count -ne 2 -or (@($d[0].PSObject.Properties.Name) -join ',') -ne 'Repository,File Name') { throw 'Optional label column failed' }
'TWO COLUMNS OK'
$base.Remove('IncludeAllRows')
$base.OutputPath = Join-Path $work 'filtered.xlsx'
$r = & $scriptPath @base -FilterColumn Matchstatus -FilterValues Beoordeeld
if ($r.ExportedRows -ne 2) { throw 'Generic filter failed' }
'GENERIC FILTER OK'
Assert-Fails { & $scriptPath @base } 'Missing selection'
'File Name;File Name' | Set-Content $csv -Encoding utf8
Assert-Fails { & $scriptPath @base -IncludeAllRows -Overwrite } 'Duplicate header'
'Other;Thing' | Set-Content $csv -Encoding utf8
Assert-Fails { & $scriptPath @base -IncludeAllRows -Overwrite } 'Missing header'
@('File Name;Value', '\\fs01\Data\a.docx;x;y') | Set-Content $csv -Encoding utf8
Assert-Fails { & $scriptPath @base -IncludeAllRows -Overwrite } 'Malformed record width'
Set-GoodCsv
Assert-Fails { & $scriptPath @base -IncludeAllRows -Overwrite -Delimiter ',' } 'Wrong delimiter'
[System.IO.File]::WriteAllLines($csv, [string[]]@('File Name;Huidig label;Matchstatus', '\\fs01\Data\HR\café.docx;Vertrouwelijk;Beoordeeld'), (New-Object System.Text.UTF8Encoding($true)))
$r = & $scriptPath @opts -Overwrite
if ((Import-Excel $out).'File Name' -ne '\\fs01\Data\HR\café.docx') { throw 'UTF8 BOM failed' }
'UTF8 BOM OK'
$text = "File Name;Huidig label;Matchstatus`r`n\\fs01\Data\HR\café.docx;Vertrouwelijk;Beoordeeld`r`n"
[System.IO.File]::WriteAllBytes($csv, [System.Text.Encoding]::GetEncoding(1252).GetBytes($text))
$r = & $scriptPath @opts -Overwrite -Encoding windows-1252
if ((Import-Excel $out).'File Name' -ne '\\fs01\Data\HR\café.docx') { throw '1252 failed' }
'WINDOWS1252 OK'
Assert-Fails { & $scriptPath @opts -Overwrite -Encoding utf8 } 'Wrong UTF8 encoding'
[System.IO.File]::WriteAllText($csv, '', [System.Text.Encoding]::UTF8)
Assert-Fails { & $scriptPath @opts -Overwrite } 'Empty file'
'Alleen fictieve gegevens gebruikt; tijdelijke uitvoer wordt verwijderd.'
'ALL TESTS PASSED'

} finally {
    [IO.Directory]::Delete($work, $true)
}
