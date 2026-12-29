# Gedeelde functies voor Windows PowerShell 5.1; wijzigt geen brongegevens of rechten.
Set-StrictMode -Version 2.0

function Resolve-InventoryPaths {
    param([string]$RootPath, [string]$OutputPath, [switch]$Overwrite)
    if ($env:OS -ne 'Windows_NT') { throw 'Gebruik Windows PowerShell 5.1 op Windows.' }
    $root = $RootPath.Replace('/', '\')
    if ($root -notmatch '^(?:[A-Za-z]:\\|\\\\[^\\/:*?"<>|]+\\[^\\/:*?"<>|]+(?:\\|$))' -or
        $root -match '^\\\\[?.]\\') {
        throw 'RootPath moet een UNC-pad of absoluut Windows-mappad zijn, zonder apparaatprefix.'
    }
    $root = [IO.Path]::GetFullPath($root)
    $output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
    if ($output -notmatch '^[A-Za-z]:\\' -or [IO.Path]::GetExtension($output) -ine '.xlsx') {
        throw 'OutputPath moet een lokaal bestand met extensie .xlsx aanwijzen.'
    }
    $output = [IO.Path]::GetFullPath($output)
    $volume = New-Object System.IO.DriveInfo -ArgumentList ([IO.Path]::GetPathRoot($output))
    if ($volume.DriveType -eq [IO.DriveType]::Network) { throw 'Gebruik een lokale uitvoerschijf.' }
    $report = [IO.Path]::ChangeExtension($output, '.fouten.csv')
    $parent = Get-Item -LiteralPath ([IO.Path]::GetDirectoryName($output)) -Force -ErrorAction Stop
    if (-not $parent.PSIsContainer) { throw 'De uitvoermap moet al bestaan.' }
    # Een uitvoermap via een koppeling kan ongemerkt naar de bron of een share verwijzen.
    for ($ancestor = $parent; $null -ne $ancestor; $ancestor = $ancestor.Parent) {
        if ($ancestor.Attributes -band [IO.FileAttributes]::ReparsePoint) {
            throw 'De uitvoermap en haar bovenliggende mappen mogen geen reparsepunten zijn.'
        }
    }
    $prefix = $root.TrimEnd('\') + '\'
    foreach ($path in @($output, $report)) {
        if ($path.Equals($root, [StringComparison]::OrdinalIgnoreCase) -or
            $path.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) {
            throw 'Uitvoer binnen de bronmap is niet toegestaan.'
        }
        if (Test-Path -LiteralPath $path -ErrorAction Stop) {
            if ((Get-Item -LiteralPath $path -Force -ErrorAction Stop).PSIsContainer) {
                throw "Uitvoerpad is een map: $path"
            }
            if (-not $Overwrite) { throw "Bestand bestaat al; gebruik bewust -Overwrite: $path" }
        }
    }
    [pscustomobject]@{ Root = $root; Output = $output; Report = $report }
}

function Add-InventoryIssue {
    param($Issues, [string]$Level, [string]$Path, [string]$Action, [string]$Message)
    $Issues.Add([pscustomobject][ordered]@{
        Niveau = $Level; Pad = $Path; Handeling = $Action; Melding = $Message
    })
}

function Publish-InventoryFile {
    param([string]$TemporaryPath, [string]$Path, [switch]$Overwrite)
    # Ook bij een bestand dat pas na de voorcontrole verschijnt, nooit stilzwijgend overschrijven.
    if (Test-Path -LiteralPath $Path -ErrorAction Stop) {
        if (-not $Overwrite) { throw "Bestand bestaat inmiddels: $Path" }
        [IO.File]::Replace($TemporaryPath, $Path, $null)
    } else {
        [IO.File]::Move($TemporaryPath, $Path)
    }
}

function Write-InventoryReport {
    param($Issues, [string]$Path, [switch]$Overwrite)
    $temporary = Join-Path ([IO.Path]::GetDirectoryName($Path)) ([guid]::NewGuid().ToString() + '.tmp')
    try {
        if ($Issues.Count -gt 0) {
            $Issues | Export-Csv -LiteralPath $temporary -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
        } else {
            Set-Content -LiteralPath $temporary -Value '"Niveau","Pad","Handeling","Melding"' -Encoding UTF8 -ErrorAction Stop
        }
        Publish-InventoryFile -TemporaryPath $temporary -Path $Path -Overwrite:$Overwrite
    } finally {
        if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary -Force -ErrorAction Stop }
    }
}

function Write-InventoryWorkbook {
    param($Rows, [string[]]$Headers, $Details, [string]$Path, [switch]$Overwrite)
    if ($Rows.Count -gt 1048575) { throw 'Te veel gegevensrijen voor een XLSX-werkblad; kies een kleiner scanbereik.' }
    $temporary = Join-Path ([IO.Path]::GetDirectoryName($Path)) ([guid]::NewGuid().ToString() + '.xlsx')
    $package = $null
    try {
        $package = Open-ExcelPackage -Path $temporary -Create -ErrorAction Stop
        $sheet = $package.Workbook.Worksheets.Add('Inventaris')
        for ($column = 0; $column -lt $Headers.Count; $column++) {
            $sheet.Cells[1, ($column + 1)].Value = $Headers[$column]
        }
        $row = 2
        foreach ($values in $Rows) {
            for ($column = 0; $column -lt $Headers.Count; $column++) {
                # Rechtstreekse waarden: geen formule- of hyperlinkinterpretatie van brongegevens.
                $sheet.Cells[$row, ($column + 1)].Value = $values[$column]
            }
            $row++
        }
        $sheet.Cells[1, 1, 1, $Headers.Count].Style.Font.Bold = $true
        $sheet.View.FreezePanes(2, 1)
        $info = $package.Workbook.Worksheets.Add('Scaninformatie')
        $row = 1
        foreach ($key in $Details.Keys) {
            $info.Cells[$row, 1].Value = [string]$key
            $info.Cells[$row, 2].Value = $Details[$key]
            $row++
        }
        # Kopregels worden ook zonder gegevens expliciet opgeslagen: een geldig leeg rechtenbestand.
        $package.Save()
        $package.Dispose()
        $package = $null
        Publish-InventoryFile -TemporaryPath $temporary -Path $Path -Overwrite:$Overwrite
    } finally {
        if ($null -ne $package) { $package.Dispose() }
        if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary -Force -ErrorAction Stop }
    }
}

function Invoke-ShareInventory {
    param(
        [ValidateSet('Structuur', 'Rechten')][string]$Mode,
        [string]$RootPath, [string]$OutputPath, [AllowEmptyString()][string]$LocatieCode = '',
        [int]$MaxDepth = -1, [switch]$AllowPartial, [switch]$Overwrite
    )
    # Controleer beide uitvoerbestanden voordat de module wordt geladen of de bron wordt gelezen.
    $paths = Resolve-InventoryPaths -RootPath $RootPath -OutputPath $OutputPath -Overwrite:$Overwrite
    $issues = New-Object 'System.Collections.Generic.List[object]'
    $rows = New-Object 'System.Collections.Generic.List[object]'
    $action = 'Bronmap controleren'
    try {
        $root = Get-Item -LiteralPath $paths.Root -Force -ErrorAction Stop
        if (-not $root.PSIsContainer) { throw 'RootPath wijst niet naar een map.' }
        if ($root.Attributes -band [IO.FileAttributes]::ReparsePoint) {
            throw 'RootPath is een reparsepunt; kies een rechtstreekse bronmap.'
        }
        $action = 'ImportExcel laden'
        Import-Module ImportExcel -ErrorAction Stop
        # Geen installatie, Excel COM, beleidswijziging of schrijfactie naar de bron.
    } catch {
        Add-InventoryIssue $issues 'Fout' $paths.Root $action $_.Exception.Message
        Write-InventoryReport -Issues $issues -Path $paths.Report -Overwrite:$Overwrite
        throw
    }
    $stack = New-Object 'System.Collections.Generic.Stack[object]'
    $stack.Push([pscustomobject]@{ Path = $paths.Root; Depth = 0 })
    while ($stack.Count -gt 0) {
        $entry = $stack.Pop()
        try {
            $folder = Get-Item -LiteralPath $entry.Path -Force -ErrorAction Stop
            if (-not $folder.PSIsContainer) { throw 'De map is verdwenen of geen map meer.' }
            if ($folder.Attributes -band [IO.FileAttributes]::ReparsePoint) {
                if ($entry.Depth -eq 0) { throw 'RootPath is inmiddels een reparsepunt.' }
                Write-Warning "Reparsepunt overgeslagen: $($entry.Path)"
                Add-InventoryIssue $issues 'Waarschuwing' $entry.Path 'Reparsepunt overslaan' 'Koppelingen worden niet gevolgd.'
                continue
            }
        } catch {
            Add-InventoryIssue $issues 'Fout' $entry.Path 'Map controleren' $_.Exception.Message
            if (-not $AllowPartial -or $entry.Depth -eq 0) { break }
            continue
        }
        if ($Mode -eq 'Structuur') {
            $rows.Add(@($LocatieCode, $folder.FullName, ''))
        } else {
            try {
                $acl = Get-Acl -LiteralPath $folder.FullName -ErrorAction Stop
                $explicit = $false
                # Dezelfde DACL-regels als Access, met SID's om onnodige naamresolutie te vermijden.
                foreach ($ace in $acl.GetAccessRules($true, $true, [Security.Principal.SecurityIdentifier])) {
                    if (-not $ace.IsInherited) { $explicit = $true; break }
                }
                $protected = $acl.AreAccessRulesProtected
                if ($protected -or $explicit) {
                    $reason = @()
                    if ($protected) { $reason += 'erfenis uit' }
                    if ($explicit) { $reason += 'expliciete ACE' }
                    $owner = $acl.GetOwner([Security.Principal.SecurityIdentifier]).Value
                    $rows.Add(@($LocatieCode, $folder.FullName, ($reason -join '; '), $protected, $owner))
                }
            } catch {
                Add-InventoryIssue $issues 'Fout' $entry.Path 'NTFS-ACL lezen' $_.Exception.Message
                if (-not $AllowPartial) { break }
            }
        }
        if ($MaxDepth -ge 0 -and $entry.Depth -ge $MaxDepth) { continue }
        try {
            # Iteratieve diepte-eerstscan, inclusief verborgen mappen; nooit -Recurse.
            Get-ChildItem -LiteralPath $folder.FullName -Directory -Force -ErrorAction Stop | ForEach-Object {
                if ($_.Attributes -band [IO.FileAttributes]::ReparsePoint) {
                    Write-Warning "Reparsepunt overgeslagen: $($_.FullName)"
                    Add-InventoryIssue $issues 'Waarschuwing' $_.FullName 'Reparsepunt overslaan' 'Koppelingen worden niet gevolgd.'
                } else {
                    $stack.Push([pscustomobject]@{ Path = $_.FullName; Depth = ($entry.Depth + 1) })
                }
            }
        } catch {
            Add-InventoryIssue $issues 'Fout' $entry.Path 'Submappen lezen' $_.Exception.Message
            if (-not $AllowPartial) { break }
        }
    }
    Write-InventoryReport -Issues $issues -Path $paths.Report -Overwrite:$Overwrite
    $errors = @($issues | Where-Object { $_.Niveau -eq 'Fout' }).Count
    # Een onleesbare of veranderde root mag ook met AllowPartial geen lege schijninventaris geven.
    $rootFailed = @($issues | Where-Object { $_.Niveau -eq 'Fout' -and $_.Handeling -eq 'Map controleren' -and $_.Pad -eq $paths.Root }).Count -gt 0
    if ($errors -gt 0 -and (-not $AllowPartial -or $rootFailed)) {
        throw "Scan afgebroken. Geen XLSX geschreven; een bestaand XLSX is NIET bijgewerkt. Zie $($paths.Report)"
    }
    $status = 'Volledig binnen gekozen bereik; reparsepunten uitgesloten'
    if ($errors -gt 0) {
        $status = 'ONVOLLEDIG: leesfouten toegestaan met AllowPartial'
        Write-Warning "ONVOLLEDIGE inventaris; $errors leesfout(en). Zie $($paths.Report)"
    }
    $headers = @('Locatie', 'bron', 'url voorstel')
    if ($Mode -eq 'Rechten') { $headers = @('Locatie', 'bron', 'reden', 'AreAccessRulesProtected', 'owner') }
    $details = [ordered]@{
        Status = $status; RootPath = $paths.Root; MaxDepth = $MaxDepth
        Rijen = $rows.Count; Fouten = $errors; Foutenrapport = $paths.Report
        Waarschuwingen = @($issues | Where-Object { $_.Niveau -eq 'Waarschuwing' }).Count
        Tijdstip = [DateTime]::Now.ToString('o')
        Bereik = 'Alleen mappen; root is diepte 0. NTFS-DACL, geen SMB- of effectieve rechten.'
    }
    try {
        Write-InventoryWorkbook -Rows $rows -Headers $headers -Details $details -Path $paths.Output -Overwrite:$Overwrite
    } catch {
        Add-InventoryIssue $issues 'Fout' $paths.Output 'XLSX schrijven' $_.Exception.Message
        Write-InventoryReport -Issues $issues -Path $paths.Report -Overwrite
        throw
    }
    Write-Output $paths.Output
}
