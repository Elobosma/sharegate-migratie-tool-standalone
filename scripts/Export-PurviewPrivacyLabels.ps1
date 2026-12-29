#Requires -Version 5.1
<#
.SYNOPSIS
Zet een geselecteerde scanner- of Purview-export om naar de privacy-invoer van v1.22.3.
.DESCRIPTION
Leest uitsluitend het opgegeven CSV- of XLSX-bestand. Maakt geen tenantverbinding,
scant geen shares en wijzigt geen labels, beleid, rechten of bronbestanden.
Uitvoer: Repository, File Name (volledig UNC-bestandspad), optioneel Label.
ImportExcel moet vooraf beschikbaar zijn; dit script installeert geen modules.
Zie docs/purview.md voor bronkeuze, selectie, beperkingen en voorbeelden.
.PARAMETER RepositoryRoot
Expliciete UNC-root voor de toegestane scope en kolom Repository. Alleen paden
strikt onder deze root zijn toegestaan; er vindt geen netwerkaanroep plaats.
.PARAMETER PathColumn
Naam van de bronkolom met het volledige UNC-bestandspad, inclusief bestandsnaam.
.PARAMETER IncludeAllRows
Bevestigt dat alle gegevensrijen bewust voor markering zijn geselecteerd.
Niet combineren met LabelNames of FilterColumn/FilterValues.
.PARAMETER LabelNames
Exacte labelwaarden om te selecteren, zonder hoofdlettergevoeligheid of wildcards.
Vereist LabelColumn. Bij een extra FilterColumn moeten beide filters overeenkomen.
.PARAMETER FilterColumn
Optionele kolom voor een expliciet waardefilter, bijvoorbeeld een matchstatus.
Vereist FilterValues. De betekenis van deze waarden bepaalt de gebruiker.
.PARAMETER LabelColumn
Optionele bronkolom voor de derde uitvoerkolom Label. Bepaalt zonder LabelNames
niet welke rijen worden geselecteerd en maakt geen privacyclassificatie.
.PARAMETER OutputLabel
Optionele vaste notitie voor de derde kolom, bijvoorbeeld bij een export van
precies één label. Niet combineren met LabelColumn; dit past geen label toe.
.PARAMETER Encoding
CSV-tekencodering, bijvoorbeeld utf-8, Unicode of windows-1252. Moet passen bij
de bron, inclusief een eventuele BOM. Ongeldige bytevolgorden geven een fout.
.PARAMETER HeaderRow
Eerste header op rij 1, of een ander positief rijnummer. Voor CSV telt dit logische,
niet-lege records; voor XLSX zijn het werkbladrijen. Eerdere rijen worden overgeslagen.
.PARAMETER WorksheetName
Bronwerkblad bij XLSX. Zonder deze parameter wordt het eerste werkblad gelezen.
.PARAMETER Overwrite
Vervang een bestaand uitvoerbestand pas nadat de hele conversie is geslaagd.
.EXAMPLE
.\Export-PurviewPrivacyLabels.ps1 -InputPath C:\Werk\selectie.csv -OutputPath C:\Werk\privacy.xlsx -RepositoryRoot '\\fs01\Data' -PathColumn 'File Name' -Delimiter ';' -IncludeAllRows
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$InputPath,

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$OutputPath,

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$RepositoryRoot,

    [Alias('FullPathColumn')]
    [ValidateNotNullOrEmpty()]
    [string]$PathColumn = 'File Name',

    [string]$LabelColumn,
    [string[]]$LabelNames,
    [string]$FilterColumn,
    [string[]]$FilterValues,
    [string]$OutputLabel,
    [switch]$IncludeAllRows,

    [Alias('CsvDelimiter')]
    [char]$Delimiter = ',',

    [Alias('CsvEncoding')]
    [ValidateNotNullOrEmpty()]
    [string]$Encoding = 'utf-8',

    [ValidateRange(1, 1048576)]
    [int]$HeaderRow = 1,

    [Alias('InputWorksheet')]
    [string]$WorksheetName,

    [switch]$Overwrite
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

function Get-CheckedUncPath {
    param([string]$Value, [bool]$IsRoot, [string]$Context)

    if ([string]::IsNullOrWhiteSpace($Value)) {
        throw "${Context}: het UNC-pad ontbreekt."
    }
    $path = $Value.Trim()
    if ($IsRoot -and $path.EndsWith('\')) {
        $path = $path.Substring(0, $path.Length - 1)
    }
    if (-not $path.StartsWith('\\') -or $path.StartsWith('\\\') -or
        $path -match '[\x00-\x1f\x7f/<>:"|?*]') {
        throw "${Context}: een gewoon volledig UNC-pad is vereist; URL's, lokale paden en apparaatpaden zijn niet toegestaan."
    }
    $parts = $path.Substring(2).Split([char]'\')
    $minimumParts = 3
    if ($IsRoot) { $minimumParts = 2 }
    if ($parts.Count -lt $minimumParts) {
        throw "${Context}: het pad mist een server, share of bestandsnaam."
    }
    foreach ($part in $parts) {
        if ([string]::IsNullOrEmpty($part) -or $part -eq '.' -or $part -eq '..' -or
            $part.EndsWith('.') -or $part.EndsWith(' ')) {
            throw "${Context}: lege, relatieve of niet-eenduidige UNC-padonderdelen zijn niet toegestaan."
        }
    }
    return $path
}

function Get-ExactValues {
    param([string[]]$Values, [string]$Name)

    $set = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($value in $Values) {
        if ([string]::IsNullOrWhiteSpace($value)) {
            throw "$Name mag geen lege waarden bevatten."
        }
        [void]$set.Add($value.Trim())
    }
    # Voorkom dat PowerShell de verzameling als losse uitvoerwaarden uitpakt.
    return ,$set
}

function Get-HeaderMap {
    param([object[]]$Headers)

    if ($Headers.Count -eq 0) { throw 'De header ontbreekt.' }
    $map = @{}
    for ($i = 0; $i -lt $Headers.Count; $i++) {
        $name = ([string]$Headers[$i]).Trim()
        if ([string]::IsNullOrWhiteSpace($name)) {
            throw "Lege header op kolom $($i + 1). Geef een aaneengesloten headerrij op."
        }
        if ($map.ContainsKey($name)) { throw "Dubbele header: '$name'." }
        $map[$name] = $i
    }
    foreach ($required in @($PathColumn, $LabelColumn, $FilterColumn)) {
        if (-not [string]::IsNullOrWhiteSpace($required) -and -not $map.ContainsKey($required.Trim())) {
            throw "De opgegeven bronkolom '$required' ontbreekt."
        }
    }
    return $map
}

function Get-StrictCsvEncoding {
    param([string]$Name)

    # Ook bekende PowerShell-benamingen accepteren; onbekende namen geven een fout.
    switch ($Name.ToLowerInvariant()) {
        'utf8' { $Name = 'utf-8' }
        'unicode' { $Name = 'utf-16' }
        'bigendianunicode' { $Name = 'utf-16BE' }
        'utf32' { $Name = 'utf-32' }
        'default' { $Name = [System.Text.Encoding]::Default.WebName }
        'oem' { $Name = [string][System.Globalization.CultureInfo]::CurrentCulture.TextInfo.OEMCodePage }
    }
    $codePage = 0
    if ([int]::TryParse($Name, [ref]$codePage)) {
        return [System.Text.Encoding]::GetEncoding($codePage,
            (New-Object System.Text.EncoderExceptionFallback),
            (New-Object System.Text.DecoderExceptionFallback))
    }
    return [System.Text.Encoding]::GetEncoding($Name,
        (New-Object System.Text.EncoderExceptionFallback),
        (New-Object System.Text.DecoderExceptionFallback))
}

function Add-SelectedRow {
    param([object[]]$Fields, [hashtable]$Headers, [int]$RowNumber)

    $script:inputRows++
    $label = ''
    if ($hasLabelColumn) { $label = ([string]$Fields[$Headers[$LabelColumn.Trim()]]).Trim() }
    if ($labelSet.Count -gt 0 -and -not $labelSet.Contains($label)) {
        $script:excludedRows++
        return
    }
    if ($hasFilterColumn) {
        $filterValue = ([string]$Fields[$Headers[$FilterColumn.Trim()]]).Trim()
        if (-not $filterSet.Contains($filterValue)) {
            $script:excludedRows++
            return
        }
    }
    $path = Get-CheckedUncPath -Value ([string]$Fields[$Headers[$PathColumn.Trim()]]) -IsRoot $false -Context "Rij $RowNumber"
    if (-not $path.StartsWith($rootPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Rij ${RowNumber}: het bestandspad ligt niet strikt onder RepositoryRoot. Er wordt niets uitgevoerd."
    }
    if ($hasOutputLabel) { $label = $OutputLabel.Trim() }
    if ($rows.Count -ge 1048575) { throw 'De selectie overschrijdt het maximumaantal gegevensrijen van een XLSX-werkblad.' }
    [void]$rows.Add([pscustomobject][ordered]@{
        Repository = $root
        'File Name' = $path
        Label = $label
    })
}

$hasLabelColumn = -not [string]::IsNullOrWhiteSpace($LabelColumn)
$hasFilterColumn = -not [string]::IsNullOrWhiteSpace($FilterColumn)
$hasOutputLabel = $PSBoundParameters.ContainsKey('OutputLabel')
$hasLabelNames = $PSBoundParameters.ContainsKey('LabelNames')
$hasFilterValues = $PSBoundParameters.ContainsKey('FilterValues')
if ($hasLabelNames -and (-not $hasLabelColumn -or $null -eq $LabelNames -or @($LabelNames).Count -eq 0)) {
    throw 'LabelNames vereist LabelColumn en ten minste één expliciete labelnaam.'
}
if ($hasFilterColumn -ne $hasFilterValues -or ($hasFilterValues -and ($null -eq $FilterValues -or @($FilterValues).Count -eq 0))) {
    throw 'Geef FilterColumn en ten minste één FilterValues samen op.'
}
if ($hasOutputLabel -and ($hasLabelColumn -or [string]::IsNullOrWhiteSpace($OutputLabel))) {
    throw 'OutputLabel moet gevuld zijn en kan niet samen met LabelColumn worden gebruikt.'
}
if ($IncludeAllRows -and ($hasLabelNames -or $hasFilterColumn)) {
    throw 'IncludeAllRows kan niet samen met selectie op LabelNames of FilterColumn worden gebruikt.'
}
if (-not $IncludeAllRows -and -not $hasLabelNames -and -not $hasFilterColumn) {
    throw 'Selecteer bewust met LabelNames, FilterColumn/FilterValues of IncludeAllRows. Er is geen automatische privacyselectie.'
}
if ($Delimiter -eq [char]0 -or $Delimiter -eq [char]10 -or $Delimiter -eq [char]13 -or $Delimiter -eq [char]34) {
    throw 'Gebruik één geldig CSV-scheidingsteken, geen aanhalingsteken of regeleinde.'
}
$root = Get-CheckedUncPath -Value $RepositoryRoot -IsRoot $true -Context 'RepositoryRoot'
$rootPrefix = $root + '\'
$labelSet = Get-ExactValues -Values $LabelNames -Name 'LabelNames'
$filterSet = Get-ExactValues -Values $FilterValues -Name 'FilterValues'

$source = Get-Item -LiteralPath $InputPath -Force
if ($source.PSProvider.Name -ne 'FileSystem' -or $source.PSIsContainer) {
    throw 'InputPath moet één bestaand bestand op het bestandssysteem zijn.'
}
$extension = $source.Extension.ToLowerInvariant()
if ($extension -ne '.csv' -and $extension -ne '.xlsx') { throw 'Alleen CSV en XLSX worden ondersteund.' }
if ($extension -eq '.csv' -and $PSBoundParameters.ContainsKey('WorksheetName')) {
    throw 'WorksheetName is alleen geldig voor XLSX.'
}
$destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if ([System.IO.Path]::GetExtension($destination) -ine '.xlsx') { throw 'OutputPath moet eindigen op .xlsx.' }
if ([string]::Equals($source.FullName, $destination, [System.StringComparison]::OrdinalIgnoreCase)) {
    throw 'InputPath en OutputPath mogen niet hetzelfde bestand zijn.'
}
$directory = [System.IO.Path]::GetDirectoryName($destination)
if (-not [System.IO.Directory]::Exists($directory)) { throw 'De uitvoermap moet al bestaan.' }
if ([System.IO.Directory]::Exists($destination)) { throw 'OutputPath verwijst naar een map.' }
if ([System.IO.File]::Exists($destination) -and -not $Overwrite) {
    throw 'Het uitvoerbestand bestaat al. Gebruik een nieuwe naam of expliciet -Overwrite.'
}
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    throw 'ImportExcel ontbreekt. Laat een beheerder deze module vooraf beschikbaar maken; er wordt niets automatisch geïnstalleerd.'
}
Import-Module ImportExcel -ErrorAction Stop

$rows = New-Object 'System.Collections.Generic.List[object]'
$script:inputRows = 0
$script:excludedRows = 0
$blankRows = 0
$reader = $null
$parser = $null
$inputPackage = $null
$outputPackage = $null
$tempPath = $null
try {
    if ($extension -eq '.csv') {
        Add-Type -AssemblyName Microsoft.VisualBasic
        $csvEncoding = Get-StrictCsvEncoding -Name $Encoding
        # Geen automatische omschakeling naar een andere BOM-codering: Encoding is expliciet.
        $reader = New-Object System.IO.StreamReader($source.FullName, $csvEncoding, $false)
        $parser = New-Object Microsoft.VisualBasic.FileIO.TextFieldParser($reader)
        $parser.TextFieldType = [Microsoft.VisualBasic.FileIO.FieldType]::Delimited
        $parser.HasFieldsEnclosedInQuotes = $true
        $parser.TrimWhiteSpace = $false
        $parser.SetDelimiters([string]$Delimiter)
        $record = 0
        $headers = $null
        while (-not $parser.EndOfData) {
            $fields = $parser.ReadFields()
            $record++
            if ($record -lt $HeaderRow) { continue }
            if ($record -eq $HeaderRow) {
                $headers = Get-HeaderMap -Headers $fields
                continue
            }
            if ($fields.Count -ne $headers.Count) {
                throw "CSV-record ${record}: het aantal velden wijkt af van de header. Controleer het scheidingsteken en de CSV-opmaak."
            }
            Add-SelectedRow -Fields $fields -Headers $headers -RowNumber $record
        }
        if ($null -eq $headers) { throw 'De opgegeven CSV-headerrij ontbreekt.' }
    }
    else {
        # Lees waarden rechtstreeks; formules in gebruikte kolommen worden niet uitgevoerd.
        $inputPackage = Open-ExcelPackage -Path $source.FullName -ErrorAction Stop
        $sheet = $null
        foreach ($candidate in $inputPackage.Workbook.Worksheets) {
            if ([string]::IsNullOrWhiteSpace($WorksheetName) -or $candidate.Name -ieq $WorksheetName) {
                $sheet = $candidate
                break
            }
        }
        if ($null -eq $sheet) { throw 'Het opgegeven XLSX-werkblad ontbreekt of de werkmap bevat geen werkbladen.' }
        if ($null -eq $sheet.Dimension -or $HeaderRow -gt $sheet.Dimension.End.Row) {
            throw 'De opgegeven XLSX-headerrij ontbreekt.'
        }
        $lastColumn = 0
        for ($column = 1; $column -le $sheet.Dimension.End.Column; $column++) {
            $cell = $sheet.Cells[$HeaderRow, $column]
            if (-not [string]::IsNullOrEmpty($cell.Formula)) { throw 'Formules in de headerrij zijn niet toegestaan.' }
            if (-not [string]::IsNullOrWhiteSpace([string]$cell.Value)) { $lastColumn = $column }
        }
        $headerValues = @()
        for ($column = 1; $column -le $lastColumn; $column++) {
            $headerValues += [string]$sheet.Cells[$HeaderRow, $column].Value
        }
        $headers = Get-HeaderMap -Headers $headerValues
        for ($rowNumber = $HeaderRow + 1; $rowNumber -le $sheet.Dimension.End.Row; $rowNumber++) {
            $fields = New-Object 'object[]' $lastColumn
            $nonEmpty = $false
            for ($column = 1; $column -le $sheet.Dimension.End.Column; $column++) {
                $cell = $sheet.Cells[$rowNumber, $column]
                $present = -not [string]::IsNullOrEmpty([string]$cell.Value) -or -not [string]::IsNullOrEmpty($cell.Formula)
                if ($present) { $nonEmpty = $true }
                if ($column -gt $lastColumn) {
                    if ($present) { throw "XLSX-rij ${rowNumber}: gegevens buiten de kolommen van de header." }
                }
                else { $fields[$column - 1] = $cell.Value }
            }
            if (-not $nonEmpty) { $blankRows++; continue }
            foreach ($usedColumn in @($PathColumn, $LabelColumn, $FilterColumn)) {
                if ([string]::IsNullOrWhiteSpace($usedColumn)) { continue }
                $index = [int]$headers[$usedColumn.Trim()] + 1
                if (-not [string]::IsNullOrEmpty($sheet.Cells[$rowNumber, $index].Formula)) {
                    throw "XLSX-rij ${rowNumber}: een gebruikte bronkolom bevat een formule; lever vaste tekstwaarden aan."
                }
            }
            Add-SelectedRow -Fields $fields -Headers $headers -RowNumber $rowNumber
        }
    }

    if ($rows.Count -eq 0) {
        throw 'Geen geselecteerde gegevens. Er is geen XLSX aangemaakt; een bestaand uitvoerbestand is niet gewijzigd.'
    }
    $tempPath = [System.IO.Path]::Combine($directory, '.' + [guid]::NewGuid().ToString('N') + '.xlsx')
    $outputPackage = Open-ExcelPackage -Path $tempPath -Create -ErrorAction Stop
    $outputSheet = $outputPackage.Workbook.Worksheets.Add('Privacylabels')
    $outputHeaders = @('Repository', 'File Name')
    if ($hasLabelColumn -or $hasOutputLabel) { $outputHeaders += 'Label' }
    for ($column = 1; $column -le $outputHeaders.Count; $column++) {
        $outputSheet.Column($column).Style.Numberformat.Format = '@'
        $outputSheet.Cells[1, $column].Value = $outputHeaders[$column - 1]
    }
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $outputSheet.Cells[($i + 2), 1].Value = [string]$rows[$i].Repository
        $outputSheet.Cells[($i + 2), 2].Value = [string]$rows[$i].'File Name'
        if ($outputHeaders.Count -eq 3) { $outputSheet.Cells[($i + 2), 3].Value = [string]$rows[$i].Label }
    }
    $outputSheet.Cells[1, 1, 1, $outputHeaders.Count].Style.Font.Bold = $true
    $outputSheet.Cells[1, 1, ($rows.Count + 1), $outputHeaders.Count].AutoFilter = $true
    $outputSheet.View.FreezePanes(2, 1)
    $outputSheet.Column(1).Width = 36
    $outputSheet.Column(2).Width = 90
    if ($outputHeaders.Count -eq 3) { $outputSheet.Column(3).Width = 30 }
    $outputPackage.Save()
    $outputPackage.Dispose()
    $outputPackage = $null

    # Pas na geslaagde validatie en opslag publiceren. Geen verwijder-en-vervangroute.
    if ([System.IO.File]::Exists($destination)) {
        if (-not $Overwrite) { throw 'Het uitvoerbestand bestaat inmiddels al; er wordt niet overschreven.' }
        [System.IO.File]::Replace($tempPath, $destination, [System.Management.Automation.Language.NullString]::Value)
    }
    else { [System.IO.File]::Move($tempPath, $destination) }
    $tempPath = $null

    [pscustomobject][ordered]@{
        OutputPath = $destination
        InputRows = $script:inputRows
        ExportedRows = $rows.Count
        ExcludedRows = $script:excludedRows
        BlankXlsxRows = $blankRows
    }
}
finally {
    if ($null -ne $parser) { $parser.Dispose() }
    if ($null -ne $reader) { $reader.Dispose() }
    if ($null -ne $inputPackage) { $inputPackage.Dispose() }
    if ($null -ne $outputPackage) { $outputPackage.Dispose() }
    if ($null -ne $tempPath -and [System.IO.File]::Exists($tempPath)) {
        [System.IO.File]::Delete($tempPath)
    }
}
