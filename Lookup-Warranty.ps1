#Requires -Version 5.1
<#
.SYNOPSIS
    Command line batch warranty lookup for Lenovo serial numbers.

.DESCRIPTION
    The scriptable counterpart to the GUI. Reads serials from arguments, a text
    file, or the pipeline, and writes the main device warranty end date for each
    one in the order supplied. Battery and other component coverage is ignored.

    Since late 2026 Lenovo's bot protection refuses the direct lookup after the
    first serial, so batches go through Lenovo's own batch page in two steps:

      1. -BatchFile writes the upload file(s). Every serial needs its machine
         type (20VL) or model (20VLS1JC00) beside it on the same line.
      2. Upload each file at https://pcsupport.lenovo.com/us/en/warrantylookup/batchquery,
         click Export Results, then run again with -ResultPath pointing at the
         saved "Query Result -....xlsx" file(s).

    Without either switch it calls Lenovo directly, which only works for one
    serial at a time.

.PARAMETER SerialNumber
    Serial numbers to look up, each optionally followed by its machine type.

.PARAMETER Path
    A text or CSV file with one serial per line, and its material number
    (L13-G2-16G-512-RCG), machine type or model on the same line. Two
    columns pasted out of Excel work.

.PARAMETER MaterialNumber
    One material number for the whole lot, e.g. L13-G2-16G-512-RCG. Its
    machine type (from material-types.csv) goes to every serial with no
    material number or type on its line and none remembered.

.PARAMETER DefaultType
    Like -MaterialNumber, but the machine type or model itself, e.g. 20VL,
    for a material not in material-types.csv yet.

.PARAMETER BatchFile
    Write the upload file(s) for Lenovo's batch page here instead of looking
    anything up. More than 1000 serials are split into several files. A
    serial without a type on its line uses the type remembered from an
    earlier -ResultPath run, else -MaterialNumber's (or -DefaultType).

.PARAMETER ResultPath
    Read Lenovo's Export Results file(s) instead of looking anything up. The
    results come back in the order of the serials given, or in the files' own
    order when none are. Every machine type Lenovo matched is remembered (in
    %LOCALAPPDATA%\LenovoWarrantyLookup\machine-types.csv), so those serials
    need no type next time.

.PARAMETER DateFormat
    Layout for the dates. Defaults to MM/dd/yyyy.

.PARAMETER DatesOnly
    Emit just the dates, one per line, ready to paste into a single Excel column.

.PARAMETER CsvPath
    Also write the full result set to this CSV file.

.EXAMPLE
    .\Lookup-Warranty.ps1 PF0ABCDE, PF1FGHIJ

.EXAMPLE
    .\Lookup-Warranty.ps1 -Path .\serials.txt -DatesOnly | Set-Clipboard

.EXAMPLE
    .\Lookup-Warranty.ps1 -Path .\serials.txt -CsvPath .\warranty.csv

.EXAMPLE
    .\Lookup-Warranty.ps1 -Path .\serials.txt -BatchFile "$HOME\Downloads\Lenovo batch.xlsx"

.EXAMPLE
    .\Lookup-Warranty.ps1 -Path .\serials-and-materials.txt -BatchFile "$HOME\Downloads\Lenovo batch.xlsx"

.EXAMPLE
    .\Lookup-Warranty.ps1 -Path .\serials.txt -MaterialNumber L13-G2-16G-512-RCG -BatchFile "$HOME\Downloads\Lenovo batch.xlsx"

.EXAMPLE
    .\Lookup-Warranty.ps1 -Path .\serials.txt -ResultPath (Get-Item "$HOME\Downloads\Query Result -*.xlsx").FullName -DatesOnly | Set-Clipboard
#>
[CmdletBinding(DefaultParameterSetName = 'Args')]
param(
    [Parameter(ParameterSetName = 'Args', Position = 0, ValueFromPipeline)]
    [string[]] $SerialNumber,

    [Parameter(ParameterSetName = 'File', Mandatory)]
    [string] $Path,

    [ValidateSet('MM/dd/yyyy', 'yyyy-MM-dd', 'dd/MM/yyyy', 'M/d/yyyy')]
    [string] $DateFormat = 'MM/dd/yyyy',

    [switch] $DatesOnly,

    [string] $CsvPath,

    [string] $BatchFile,

    [string[]] $ResultPath,

    [string] $MaterialNumber,

    [string] $DefaultType,

    [ValidateRange(1, 32)]
    [int] $ThrottleLimit = 8
)

begin {
    Set-StrictMode -Version Latest
    $ErrorActionPreference = 'Stop'

    Import-Module (Join-Path $PSScriptRoot 'LenovoWarranty.psm1') -Force
    $collected = New-Object System.Collections.Generic.List[string]
}

process {
    if ($PSCmdlet.ParameterSetName -eq 'Args' -and $SerialNumber) {
        foreach ($s in $SerialNumber) { [void]$collected.Add($s) }
    }
}

end {
    if ($PSCmdlet.ParameterSetName -eq 'File') {
        if (-not (Test-Path -LiteralPath $Path)) { throw "File not found: $Path" }
        $raw = Get-Content -LiteralPath $Path -Raw
    } else {
        $raw = ($collected -join "`n")
    }

    if ($MaterialNumber -and $DefaultType) { throw 'Give -MaterialNumber or -DefaultType, not both.' }
    if ($MaterialNumber) {
        $DefaultType = Resolve-LenovoMaterialType -Material $MaterialNumber
        if (-not $DefaultType) {
            $known = @((Get-LenovoMaterialType).Keys) -join ', '
            throw "Material number '$MaterialNumber' is not in material-types.csv. Known: $known"
        }
        Write-Host "Material $($MaterialNumber.Trim().ToUpperInvariant()) is machine type $DefaultType."
    }
    if ($DefaultType -and -not (Test-LenovoMachineType $DefaultType)) {
        throw "-DefaultType '$DefaultType' is not a machine type (4 characters like 20VL) or model (10 like 20VLS1JC00)."
    }

    # A type on the line wins, then the material number on the line, then one
    # remembered from earlier results, then -MaterialNumber / -DefaultType.
    $entries = @(Complete-LenovoBatchEntry -Entry @(ConvertTo-LenovoBatchEntry -Text $raw) `
                     -DefaultType $DefaultType -Remembered (Get-LenovoTypeMemory))
    $serials = @($entries | ForEach-Object { $_.Serial })

    if ($BatchFile) {
        if ($entries.Count -eq 0) { throw 'No serial numbers supplied.' }
        $unknown = @($entries | Where-Object { $_.TypeSource -eq 'UnknownMaterial' } | ForEach-Object { $_.Material } | Select-Object -Unique)
        if ($unknown.Count -gt 0) {
            Write-Warning "Not in material-types.csv, so those serials are left out: $($unknown -join ', ')"
        }
        $remembered = @($entries | Where-Object { $_.TypeSource -eq 'Remembered' }).Count
        if ($remembered -gt 0) { Write-Host "Used the remembered machine type for $remembered serial(s)." }
        $files = @(New-LenovoBatchFile -SerialNumber $serials -MachineType @($entries | ForEach-Object { $_.MachineType }) -Path $BatchFile)
        foreach ($f in $files) { Write-Host "Wrote $($f.Rows) serial(s) to $($f.Path)" -ForegroundColor Green }
        Write-Host "Upload each file at $(Get-LenovoBatchPageUrl), click Export Results, then run again with -ResultPath."
        return
    }

    if ($ResultPath) {
        $files = @($ResultPath | ForEach-Object { (Resolve-Path -Path $_).ProviderPath })
        $results = if ($serials.Count -gt 0) {
            @(Read-LenovoBatchResult -Path $files -SerialNumber $serials)
        } else {
            @(Read-LenovoBatchResult -Path $files)
        }
        try {
            [void](Save-LenovoTypeMemory -Result $results)
        } catch {
            Write-Warning "Could not save the machine type memory: $($_.Exception.Message)"
        }
    } else {
        if ($serials.Count -eq 0) { throw 'No serial numbers supplied.' }
        if ($serials.Count -gt 1) {
            Write-Warning "Lenovo's bot protection usually refuses every direct lookup after the first. For a batch, use -BatchFile and then -ResultPath."
        }
        Write-Verbose "Looking up $($serials.Count) serial number(s)."

        $tick = {
            param($doneCount, $totalCount)
            Write-Progress -Activity 'Lenovo warranty lookup' `
                           -Status "$doneCount of $totalCount" `
                           -PercentComplete (100 * $doneCount / $totalCount)
        }

        $results = @(Get-LenovoWarranty -SerialNumber $serials -ThrottleLimit $ThrottleLimit -OnProgress $tick)
        Write-Progress -Activity 'Lenovo warranty lookup' -Completed
    }

    if ($CsvPath) {
        $results | ForEach-Object {
            [pscustomobject]@{
                Serial      = $_.Serial
                WarrantyEnd = Format-WarrantyDate -Date $_.WarrantyEnd -Format $DateFormat
                Status      = $_.Status
                Product     = $_.Product
                MachineType = $_.MachineType
                Coverage    = $_.WarrantyName
                Note        = $_.Error
            }
        } | Export-Csv -LiteralPath $CsvPath -NoTypeInformation -Encoding UTF8
        Write-Host "Saved $($results.Count) rows to $CsvPath" -ForegroundColor Green
    }

    if ($DatesOnly) {
        # Bare column: one line per input serial, blanks where nothing was found,
        # so it pastes into Excel alongside the original list without shifting.
        $results | ForEach-Object { Format-WarrantyDate -Date $_.WarrantyEnd -Format $DateFormat }
        return
    }

    $results | Select-Object `
        Serial,
        @{ Name = 'WarrantyEnd'; Expression = { Format-WarrantyDate -Date $_.WarrantyEnd -Format $DateFormat } },
        Status,
        Product,
        @{ Name = 'Coverage'; Expression = { if ($_.Error) { $_.Error } else { $_.WarrantyName } } }
}
