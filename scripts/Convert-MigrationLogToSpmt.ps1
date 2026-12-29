#requires -Version 5.1
<#
.SYNOPSIS
Zet het migratielogboek om naar een headerloze SPMT-CSV voor bestandsshares.
.DESCRIPTION
Leest de CSV-, XLSX- of JSON-logboekexport van standalone v1.22.3.
De provisioning-JSON en sessie-JSON zijn geen migratielogboek.
Doelsite, bibliotheek en doelmap moeten expliciet worden opgegeven in een
gecontroleerd mappingbestand; deze worden nooit uit een URL geraden.
Dit script start geen migratie en maakt geen verbinding met Microsoft 365.
Voor XLSX is de module ImportExcel nodig; CSV en JSON hebben die niet nodig.
.EXAMPLE
.\Convert-MigrationLogToSpmt.ps1 -InputPath .\logboek.csv -MappingTemplatePath .\doelen.csv
.EXAMPLE
.\Convert-MigrationLogToSpmt.ps1 -InputPath .\logboek.csv -MappingPath .\doelen.csv -OutputPath .\spmt.csv
#>
[CmdletBinding(DefaultParameterSetName = 'Convert')]
param(
    [Parameter(Mandatory = $true)][string]$InputPath,
    [Parameter(Mandatory = $true, ParameterSetName = 'Template')][string]$MappingTemplatePath,
    [Parameter(Mandatory = $true, ParameterSetName = 'Convert')][string]$MappingPath,
    [Parameter(Mandatory = $true, ParameterSetName = 'Convert')][string]$OutputPath,
    [string]$WorksheetName,
    [char]$Delimiter = ',',
    [char]$MappingDelimiter = ',',
    [ValidateSet('UTF8', 'Unicode', 'Default')][string]$InputEncoding = 'UTF8',
    [ValidateSet('UTF8', 'Unicode', 'Default')][string]$MappingEncoding = 'UTF8',
    [switch]$IncludeWarnings,
    [switch]$Overwrite
)
Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

function Get-Field {
    param($Row, [string]$Name)
    $property = $Row.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) { return '' }
    return ([string]$property.Value).Trim()
}
function Assert-Columns {
    param($Row, [string[]]$Columns, [string]$Context)
    foreach ($column in $Columns) {
        if ($null -eq $Row.PSObject.Properties[$column]) {
            throw "$Context mist kolom '$column'. Gebruik de ongewijzigde logboekexport of mappingtemplate."
        }
    }
}
function Assert-AbsoluteSource {
    param([string]$Path)
    if ($Path -notmatch '^(\\\\[^\\/]+\\[^\\/]+(?:\\.*)?|[A-Za-z]:\\.*)$' -or
        $Path -match '[\x00-\x1F*?"<>|]' -or $Path -match '^\\\\[?.]\\' -or
        $Path -match '(^|\\)\.{1,2}(\\|$)' -or $Path -match '/') {
        throw "Bronpad is geen volledig Windows-/UNC-mappad: '$Path'. Gebruik een export met het originele UNC-pad."
    }
}
function Assert-SiteUrl {
    param([string]$Value)
    $uri = $null
    if (-not [Uri]::TryCreate($Value, [UriKind]::Absolute, [ref]$uri) -or
        $uri.Scheme -ne 'https' -or [string]::IsNullOrWhiteSpace($uri.Host) -or
        $uri.UserInfo -or $uri.Query -or $uri.Fragment) {
        throw "Ongeldige HTTPS-doelsite in mapping: '$Value'. Gebruik de site-URL, zonder query of fragment."
    }
}
function Get-SourceKey {
    param([string]$Value)
    return $Value.TrimEnd('\').ToLowerInvariant()
}
function Assert-NoSourceOverlap {
    param([object[]]$Tasks)
    $index = @{}
    foreach ($task in $Tasks) {
        $key = Get-SourceKey $task.Source
        if ($index.ContainsKey($key)) {
            throw "Dezelfde bron heeft meerdere doelen: '$($task.Source)'. Maak een eenduidige taakselectie."
        }
        $index[$key] = $task.Source
    }
    foreach ($task in $Tasks) {
        $key = Get-SourceKey $task.Source
        while ($key.LastIndexOf('\') -ge 0) {
            $key = $key.Substring(0, $key.LastIndexOf('\'))
            if ($index.ContainsKey($key)) {
                throw "Overlappende brontaken: '$($index[$key])' en '$($task.Source)'. Verwijder ouder- of kindtaak om dubbele migratie te voorkomen."
            }
        }
    }
}
function Assert-NoTargetOverlap {
    param([object[]]$Tasks)
    $index = @{}
    foreach ($task in $Tasks) {
        $base = ($task.Site.TrimEnd('/') + '|' + $task.Library + '|').ToLowerInvariant()
        $key = $base + $task.Folder.ToLowerInvariant()
        if ($index.ContainsKey($key)) {
            throw "Meerdere brontaken schrijven naar dezelfde doelmap: '$($task.Site)/$($task.Library)/$($task.Folder)'. Controleer de mapping."
        }
        $index[$key] = $task.Source
    }
    foreach ($task in $Tasks) {
        $base = ($task.Site.TrimEnd('/') + '|' + $task.Library + '|').ToLowerInvariant()
        $folder = $task.Folder.ToLowerInvariant()
        while ($folder.Length -gt 0) {
            $slash = $folder.LastIndexOf('/')
            if ($slash -lt 0) { $folder = '' } else { $folder = $folder.Substring(0, $slash) }
            if ($index.ContainsKey($base + $folder)) {
                throw "Overlappende doelmappen voor '$($task.Source)' en '$($index[$base + $folder])'. Controleer de mapping."
            }
        }
    }
}
function Write-Utf8File {
    param([string]$Path, [string[]]$Lines, [bool]$Replace)
    $full = [IO.Path]::GetFullPath($Path)
    $parent = [IO.Path]::GetDirectoryName($full)
    if (-not [IO.Directory]::Exists($parent)) { throw "Uitvoermap bestaat niet: '$parent'." }
    $mode = [IO.FileMode]::CreateNew
    if ($Replace) { $mode = [IO.FileMode]::Create }
    $stream = [IO.File]::Open($full, $mode, [IO.FileAccess]::Write, [IO.FileShare]::None)
    $writer = $null
    try {
        $writer = New-Object IO.StreamWriter($stream, (New-Object Text.UTF8Encoding($true)))
        foreach ($line in $Lines) { $writer.WriteLine($line) }
    } finally {
        if ($null -ne $writer) { $writer.Dispose() } else { $stream.Dispose() }
    }
}

$inputFile = Get-Item -LiteralPath $InputPath
if ($inputFile.PSIsContainer) { throw 'InputPath moet een bestand zijn.' }
$destination = $OutputPath
if ($PSCmdlet.ParameterSetName -eq 'Template') { $destination = $MappingTemplatePath }
$fullDestination = [IO.Path]::GetFullPath($destination)
if ([IO.Path]::GetExtension($fullDestination) -ne '.csv') { throw 'De uitvoer moet een .csv-bestand zijn.' }
if ($fullDestination -eq $inputFile.FullName) { throw 'Uitvoer mag de invoer niet vervangen.' }
if ((Test-Path -LiteralPath $fullDestination) -and -not $Overwrite) { throw 'Uitvoer bestaat al. Gebruik een nieuwe bestandsnaam of expliciet -Overwrite.' }

$rows = @()
$isJson = $inputFile.Extension -ieq '.json'
switch ($inputFile.Extension.ToLowerInvariant()) {
    '.csv' { $rows = @(Import-Csv -LiteralPath $inputFile.FullName -Delimiter $Delimiter -Encoding $InputEncoding) }
    '.xlsx' {
        if (-not (Get-Module -ListAvailable -Name ImportExcel)) { throw 'Installeer eerst ImportExcel voor XLSX, of exporteer het logboek als CSV/JSON.' }
        Import-Module ImportExcel
        $arguments = @{ Path = $inputFile.FullName }
        if ($WorksheetName) { $arguments.WorksheetName = $WorksheetName }
        $rows = @(Import-Excel @arguments)
    }
    '.json' {
        $raw = Get-Content -LiteralPath $inputFile.FullName -Raw -Encoding $InputEncoding
        if (-not $raw.TrimStart().StartsWith('[')) { throw 'Kies JSON (volledig) in het migratielogboek; een sessie- of provisioning-JSON is niet geschikt.' }
        $rows = @($raw | ConvertFrom-Json)
    }
    default { throw 'Ondersteunde logboekformaten: .csv, .xlsx en .json.' }
}
if ($rows.Count -eq 0) { throw 'Het migratielogboek bevat geen regels.' }

$accepted = New-Object 'System.Collections.Generic.List[object]'
$skipped = 0
foreach ($row in $rows) {
    if ($isJson) {
        Assert-Columns $row @('sourcePath', 'targetPath', 'status') 'JSON-logboek'
        $status = Get-Field $row 'status'
        $source = Get-Field $row 'uncPath'
        if (-not $source) { $source = Get-Field $row 'sourcePath' }
        $target = Get-Field $row 'proposedUrl'
        if (-not $target.StartsWith('http', [StringComparison]::OrdinalIgnoreCase)) {
            $target = Get-Field $row 'targetPath'
            if (-not $target.StartsWith('http', [StringComparison]::OrdinalIgnoreCase)) {
                $root = Get-Field $row 'targetRootSharePointUrl'
                if ($root) {
                    $parts = @($target -split '/')
                    $relative = Get-Field $row 'targetName'
                    if ($parts.Count -gt 1) { $relative = $parts[1..($parts.Count - 1)] -join '/' }
                    elseif ($target) { $relative = '' }
                    $target = $root.TrimEnd('/')
                    if ($relative) { $target += '/' + $relative }
                }
            }
        }
    } else {
        Assert-Columns $row @('URL Bron', 'URL Doel', 'Status') 'Logboek'
        $status = Get-Field $row 'Status'
        $source = Get-Field $row 'URL Bron'
        $target = Get-Field $row 'URL Doel'
    }
    if ($status -notin @('success', 'renamed', 'warning', 'error')) { throw "Onbekende logboekstatus '$status'." }
    if ($status -eq 'error' -or ($status -eq 'warning' -and -not $IncludeWarnings)) { $skipped++; continue }
    Assert-AbsoluteSource $source
    if ([string]::IsNullOrWhiteSpace($target)) { throw "Doel ontbreekt bij bron '$source'." }
    $accepted.Add([pscustomobject]@{ Source = $source; Target = $target })
}
if ($skipped -gt 0) { Write-Warning "$skipped fout-/waarschuwingsregels overgeslagen. Waarschuwingen alleen meenemen met -IncludeWarnings; foutregels nooit." }
if ($accepted.Count -eq 0) { throw 'Geen bruikbare regels over na statusselectie.' }

if ($PSCmdlet.ParameterSetName -eq 'Template') {
    $template = @($accepted | Select-Object -ExpandProperty Target -Unique | ForEach-Object {
        [pscustomobject][ordered]@{ 'URL Doel' = $_; TargetSiteUrl = ''; TargetLibrary = ''; TargetSubFolder = '' }
    })
    Write-Utf8File $fullDestination @($template | ConvertTo-Csv -NoTypeInformation) ([bool]$Overwrite)
    Write-Host "Mappingtemplate gemaakt: $fullDestination. Vul ELKE doelsite, bibliotheek en optionele map in; controleer deze in SharePoint. Er is geen migratie gestart."
    return
}

$mappingFile = Get-Item -LiteralPath $MappingPath
if ($mappingFile.FullName -eq $fullDestination) { throw 'Uitvoer mag het mappingbestand niet vervangen.' }
$mappingRows = @(Import-Csv -LiteralPath $mappingFile.FullName -Delimiter $MappingDelimiter -Encoding $MappingEncoding)
if ($mappingRows.Count -eq 0) { throw 'Mappingbestand is leeg.' }
$mapping = @{}
foreach ($row in $mappingRows) {
    Assert-Columns $row @('URL Doel', 'TargetSiteUrl', 'TargetLibrary', 'TargetSubFolder') 'Mapping'
    $key = Get-Field $row 'URL Doel'
    if (-not $key) { throw 'Lege URL Doel in mapping.' }
    if ($mapping.ContainsKey($key)) { throw "Dubbele URL Doel in mapping: '$key'." }
    $mapping[$key] = $row
}
$tasks = New-Object 'System.Collections.Generic.List[object]'
$seen = @{}
$duplicates = 0
foreach ($entry in $accepted) {
    if (-not $mapping.ContainsKey($entry.Target)) { throw "Geen gecontroleerde mapping voor '$($entry.Target)'. Maak eerst een mappingtemplate." }
    $row = $mapping[$entry.Target]
    $site = (Get-Field $row 'TargetSiteUrl').TrimEnd('/')
    $library = Get-Field $row 'TargetLibrary'
    $folder = (Get-Field $row 'TargetSubFolder').Replace('\', '/')
    Assert-SiteUrl $site
    if (-not $library -or $library -match '[/\\|\x00-\x1F]' -or $library -in @('.', '..')) { throw "Ongeldige doelbibliotheek voor '$($entry.Target)'." }
    if ($folder -match '(^/|/$|//|(^|/)\.{1,2}(/|$)|[:|\x00-\x1F])') { throw "Ongeldige bibliotheek-relatieve doelmap '$folder'." }
    $source = $entry.Source.TrimEnd('\')
    if ($source -match '^[A-Za-z]:$') { $source += '\' }
    $key = $source.ToLowerInvariant() + '|' + $site.ToLowerInvariant() + '|' + $library.ToLowerInvariant() + '|' + $folder.ToLowerInvariant()
    if ($seen.ContainsKey($key)) { $duplicates++; continue }
    $seen[$key] = $true
    $tasks.Add([pscustomobject]@{ Source = $source; Site = $site; Library = $library; Folder = $folder })
}
Assert-NoSourceOverlap @($tasks.ToArray())
Assert-NoTargetOverlap @($tasks.ToArray())
$csvObjects = @($tasks | ForEach-Object {
    [pscustomobject][ordered]@{ Source = $_.Source; SourceDocLib = ''; SourceSubFolder = ''; TargetWeb = $_.Site; TargetDocLib = $_.Library; TargetSubFolder = $_.Folder }
})
$csvLines = @($csvObjects | ConvertTo-Csv -NoTypeInformation | Select-Object -Skip 1)
Write-Utf8File $fullDestination $csvLines ([bool]$Overwrite)
if ($duplicates -gt 0) { Write-Warning "$duplicates exact dubbele migratietaken verwijderd." }
Write-Host "$($tasks.Count) taken geschreven naar $fullDestination (UTF-8, komma, 6 kolommen, GEEN kopregel). Er is geen migratie gestart."
