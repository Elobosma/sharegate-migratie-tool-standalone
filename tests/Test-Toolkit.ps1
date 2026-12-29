#requires -Version 5.1
<#
.SYNOPSIS
Voert lokale syntaxis- en conversietests uit met uitsluitend fictieve gegevens.
.DESCRIPTION
Geen Microsoft 365-verbinding, geen NTFS-wijzigingen, geen echte migratie.
Deze tests zijn geen vervanging voor een Windows PowerShell 5.1-/tenantpilot.
.EXAMPLE
.\tests\Test-Toolkit.ps1
#>
[CmdletBinding()]
param()
Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$converter = Join-Path $repo 'scripts/Convert-MigrationLogToSpmt.ps1'
$temp = Join-Path ([IO.Path]::GetTempPath()) ('migration-toolkit-tests-' + [Guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $temp)
$script:passed = 0
$script:failed = 0
function Test-Case {
    param([string]$Name, [scriptblock]$Body)
    try { & $Body; $script:passed++; Write-Host "OK: $Name" }
    catch { $script:failed++; Write-Host "FOUT: $Name -- $($_.Exception.Message)" }
}
function Assert-True {
    param([bool]$Condition, [string]$Message = 'Assertie mislukt')
    if (-not $Condition) { throw $Message }
}
function Assert-Throws {
    param([scriptblock]$Action, [string]$Pattern)
    $caught = $null
    try { & $Action } catch { $caught = $_ }
    if ($null -eq $caught) { throw 'Verwachte fout bleef uit.' }
    if ($Pattern -and $caught.Exception.Message -notmatch $Pattern) { throw "Verkeerde fout: $($caught.Exception.Message)" }
}
function Write-Log {
    param([object[]]$Rows, [string]$Name = 'log.csv')
    $path = Join-Path $temp $Name
    $Rows | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8
    return $path
}
function Write-Mapping {
    param([object[]]$Rows)
    $path = Join-Path $temp 'mapping.csv'
    $Rows | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8
    return $path
}
function New-LogRow {
    param([string]$Source = '\\server\share\Beleid', [string]$Target = 'https://contoso.sharepoint.com/sites/demo/Beleid', [string]$Status = 'success')
    return [pscustomobject][ordered]@{ 'URL Bron' = $Source; 'URL Doel' = $Target; Status = $Status }
}
function New-MappingRow {
    param([string]$Target = 'https://contoso.sharepoint.com/sites/demo/Beleid', [string]$Folder = 'Algemeen/Beleid')
    return [pscustomobject][ordered]@{ 'URL Doel' = $Target; TargetSiteUrl = 'https://contoso.sharepoint.com/sites/demo'; TargetLibrary = 'Documents'; TargetSubFolder = $Folder }
}
function Read-Spmt {
    param([string]$Path)
    return @(Import-Csv -LiteralPath $Path -Encoding UTF8 -Header Source,SourceDocLib,SourceSubFolder,TargetWeb,TargetDocLib,TargetSubFolder)
}
try {
    Test-Case 'Alle scripts zijn syntactisch geldig' {
        foreach ($file in Get-ChildItem (Join-Path $repo 'scripts') -Filter '*.ps1') {
            $tokens = $null; $errors = $null
            [void][System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$errors)
            Assert-True ($errors.Count -eq 0) "$($file.Name): $errors"
        }
    }
    Test-Case 'Mappingtemplate bevat oningevulde expliciete doelen' {
        $logPath = Write-Log @((New-LogRow))
        $out = Join-Path $temp 'template.csv'
        & $converter -InputPath $logPath -MappingTemplatePath $out
        $rows = @(Import-Csv $out)
        Assert-True ($rows.Count -eq 1)
        Assert-True ($rows[0].TargetSiteUrl -eq '')
        Assert-True ($rows[0].TargetLibrary -eq '')
    }
    Test-Case 'Logboek en mapping hebben onafhankelijke scheidingstekens' {
        $logPath = Join-Path $temp 'semicolon-log.csv'
        @(New-LogRow) | Export-Csv -LiteralPath $logPath -Delimiter ';' -NoTypeInformation -Encoding UTF8
        $map = Write-Mapping @((New-MappingRow))
        $out = Join-Path $temp 'mixed-delimiters.csv'
        & $converter -InputPath $logPath -Delimiter ';' -MappingPath $map -OutputPath $out
        Assert-True ((Read-Spmt $out).Count -eq 1)
        $map2 = Join-Path $temp 'semicolon-map.csv'
        @(New-MappingRow) | Export-Csv -LiteralPath $map2 -Delimiter ';' -NoTypeInformation -Encoding UTF8
        & $converter -InputPath $logPath -Delimiter ';' -MappingPath $map2 -MappingDelimiter ';' -OutputPath $out -Overwrite
        Assert-True ((Read-Spmt $out).Count -eq 1)
    }
    Test-Case 'CSV produceert zes kolommen zonder kopregel' {
        $logPath = Write-Log @((New-LogRow))
        $map = Write-Mapping @((New-MappingRow))
        $out = Join-Path $temp 'basic.csv'
        & $converter -InputPath $logPath -MappingPath $map -OutputPath $out
        $rows = Read-Spmt $out
        Assert-True ($rows.Count -eq 1)
        Assert-True ($rows[0].Source -eq '\\server\share\Beleid')
        Assert-True ($rows[0].SourceDocLib -eq '' -and $rows[0].SourceSubFolder -eq '')
        Assert-True ($rows[0].TargetSubFolder -eq 'Algemeen/Beleid')
        Assert-True (@($rows[0].PSObject.Properties).Count -eq 6)
    }
    Test-Case 'Unicode, komma en aanhalingsteken blijven behouden' {
        $logPath = Write-Log @((New-LogRow -Source '\\server\share\Café' -Target 'fictief-doel'))
        $row = New-MappingRow -Target 'fictief-doel' -Folder 'Algemeen/Café, "beleid"'
        $row.TargetLibrary = 'Documenten, team'
        $map = Write-Mapping @($row)
        $out = Join-Path $temp 'quoted.csv'
        & $converter -InputPath $logPath -MappingPath $map -OutputPath $out
        $rows = Read-Spmt $out
        Assert-True ($rows[0].TargetDocLib -eq 'Documenten, team')
        Assert-True ($rows[0].TargetSubFolder -eq 'Algemeen/Café, "beleid"')
    }
    Test-Case 'Logboek-JSON gebruikt origineel UNC en proposedUrl' {
        $logPath = Join-Path $temp 'log.json'
        @([pscustomobject]@{ sourcePath = 'server/share/Beleid'; uncPath = '\\server\share\Beleid'; targetPath = 'Demo/Beleid'; proposedUrl = 'https://contoso.sharepoint.com/sites/demo/Beleid'; status = 'success' }) | ConvertTo-Json -Depth 10 | ForEach-Object { '[' + $_ + ']' } | Set-Content -LiteralPath $logPath -Encoding UTF8
        $map = Write-Mapping @((New-MappingRow))
        $out = Join-Path $temp 'json.csv'
        & $converter -InputPath $logPath -MappingPath $map -OutputPath $out
        Assert-True ((Read-Spmt $out)[0].Source -eq '\\server\share\Beleid')
    }
    Test-Case 'Fout- en waarschuwingsregels standaard niet uitvoeren' {
        $logPath = Write-Log @((New-LogRow), (New-LogRow -Status 'warning'), (New-LogRow -Status 'error'))
        $map = Write-Mapping @((New-MappingRow))
        $out = Join-Path $temp 'statuses.csv'
        & $converter -InputPath $logPath -MappingPath $map -OutputPath $out
        Assert-True ((Read-Spmt $out).Count -eq 1)
    }
    Test-Case 'Waarschuwingen vereisen expliciete opt-in' {
        $logPath = Write-Log @((New-LogRow -Status 'warning'))
        $map = Write-Mapping @((New-MappingRow))
        $out = Join-Path $temp 'warning.csv'
        Assert-Throws { & $converter -InputPath $logPath -MappingPath $map -OutputPath $out } 'Geen bruikbare'
        & $converter -InputPath $logPath -MappingPath $map -OutputPath $out -IncludeWarnings
        Assert-True ((Read-Spmt $out).Count -eq 1)
    }
    Test-Case 'Exacte duplicaten worden verwijderd' {
        $logPath = Write-Log @((New-LogRow), (New-LogRow))
        $map = Write-Mapping @((New-MappingRow))
        $out = Join-Path $temp 'dedup.csv'
        & $converter -InputPath $logPath -MappingPath $map -OutputPath $out
        Assert-True ((Read-Spmt $out).Count -eq 1)
    }
    Test-Case 'Ontbrekende mapping blokkeert uitvoer' {
        $logPath = Write-Log @((New-LogRow))
        $map = Write-Mapping @((New-MappingRow -Target 'anders'))
        $out = Join-Path $temp 'missing.csv'
        Assert-Throws { & $converter -InputPath $logPath -MappingPath $map -OutputPath $out } 'Geen gecontroleerde mapping'
        Assert-True (-not (Test-Path $out))
    }
    Test-Case 'Onvolledige mapping blokkeert uitvoer' {
        $logPath = Write-Log @((New-LogRow))
        $row = New-MappingRow; $row.TargetLibrary = ''
        $map = Write-Mapping @($row)
        Assert-Throws { & $converter -InputPath $logPath -MappingPath $map -OutputPath (Join-Path $temp 'blank.csv') } 'doelbibliotheek'
    }
    Test-Case 'Relatieve bronpaden worden geweigerd' {
        $logPath = Write-Log @((New-LogRow -Source 'server/share/Beleid'))
        $map = Write-Mapping @((New-MappingRow))
        Assert-Throws { & $converter -InputPath $logPath -MappingPath $map -OutputPath (Join-Path $temp 'relative.csv') } 'volledig Windows'
    }
    Test-Case 'Overlappende ouder-/kindbronnen worden geweigerd' {
        $logPath = Write-Log @((New-LogRow), (New-LogRow -Source '\\server\share\Beleid\Sub' -Target 'doel-sub'))
        $map = Write-Mapping @((New-MappingRow), (New-MappingRow -Target 'doel-sub' -Folder 'Ander/Sub'))
        Assert-Throws { & $converter -InputPath $logPath -MappingPath $map -OutputPath (Join-Path $temp 'overlap.csv') } 'Overlappende brontaken'
    }
    Test-Case 'Gelijke bron met verschillende doelen wordt geweigerd' {
        $logPath = Write-Log @((New-LogRow), (New-LogRow -Target 'doel-2'))
        $map = Write-Mapping @((New-MappingRow), (New-MappingRow -Target 'doel-2' -Folder 'Ander'))
        Assert-Throws { & $converter -InputPath $logPath -MappingPath $map -OutputPath (Join-Path $temp 'conflict.csv') } 'Dezelfde bron'
    }
    Test-Case 'Twee bronnen naar dezelfde doelmap worden geweigerd' {
        $logPath = Write-Log @((New-LogRow), (New-LogRow -Source '\\server\share\Ander' -Target 'doel-2'))
        $map = Write-Mapping @((New-MappingRow), (New-MappingRow -Target 'doel-2'))
        Assert-Throws { & $converter -InputPath $logPath -MappingPath $map -OutputPath (Join-Path $temp 'target-conflict.csv') } 'dezelfde doelmap'
    }
    Test-Case 'Ouder-/kinddoelmappen worden geweigerd' {
        $logPath = Write-Log @((New-LogRow), (New-LogRow -Source '\\server\share\Ander' -Target 'doel-2'))
        $map = Write-Mapping @((New-MappingRow), (New-MappingRow -Target 'doel-2' -Folder 'Algemeen/Beleid/Sub'))
        Assert-Throws { & $converter -InputPath $logPath -MappingPath $map -OutputPath (Join-Path $temp 'target-overlap.csv') } 'Overlappende doelmappen'
    }
    Test-Case 'Bestaande uitvoer alleen vervangen na opt-in' {
        $logPath = Write-Log @((New-LogRow)); $map = Write-Mapping @((New-MappingRow))
        $out = Join-Path $temp 'existing.csv'; 'bewaren' | Set-Content $out
        Assert-Throws { & $converter -InputPath $logPath -MappingPath $map -OutputPath $out } 'bestaat al'
        Assert-True ((Get-Content $out -Raw).Trim() -eq 'bewaren')
        & $converter -InputPath $logPath -MappingPath $map -OutputPath $out -Overwrite
        Assert-True ((Read-Spmt $out).Count -eq 1)
    }
    Test-Case 'Provisioning-JSON wordt geweigerd' {
        $logPath = Join-Path $temp 'provisioning.json'; '{"teams":[]}' | Set-Content $logPath
        Assert-Throws { & $converter -InputPath $logPath -MappingTemplatePath (Join-Path $temp 'bad-template.csv') } 'provisioning'
    }
    Test-Case 'Onbekende status wordt geweigerd' {
        $logPath = Write-Log @((New-LogRow -Status 'klaar'))
        Assert-Throws { & $converter -InputPath $logPath -MappingTemplatePath (Join-Path $temp 'unknown.csv') } 'Onbekende logboekstatus'
    }
    Test-Case 'Geen doelsite met query of gebruikersgegevens' {
        $logPath = Write-Log @((New-LogRow)); $row = New-MappingRow
        $row.TargetSiteUrl = 'https://contoso.sharepoint.com/sites/demo?x=1'
        $map = Write-Mapping @($row)
        Assert-Throws { & $converter -InputPath $logPath -MappingPath $map -OutputPath (Join-Path $temp 'bad-url.csv') } 'HTTPS-doelsite'
    }
} finally {
    Remove-Item -LiteralPath $temp -Recurse -Force
}
Write-Host "Tests afgerond: $script:passed geslaagd, $script:failed mislukt."
if ($script:failed -gt 0) { throw "$script:failed tests mislukt." }

if (Get-Module -ListAvailable -Name ImportExcel) {
    & (Join-Path $PSScriptRoot "Test-InventoryLogic.ps1")
    & (Join-Path $PSScriptRoot "Test-PurviewConversion.ps1")
} else {
    Write-Warning "Extra XLSX-/inventarisatie-/Purview-tests overgeslagen: ImportExcel is niet beschikbaar."
}
