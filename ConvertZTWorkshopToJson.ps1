<#
.SYNOPSIS
    Converts a Zero Trust Workshop Excel file to a structured JSON output.

.DESCRIPTION
    Reads an Excel (.xlsx) file containing Zero Trust workshop roadmap data across
    multiple sheets (one sheet per pillar). Extracts the status (cell value) and notes
    (cell comment) from specific cells identified by a mapping file. Produces a structured
    JSON output file grouped by pillar.

    Uses Excel COM automation (Excel.Application) — no external PowerShell modules required.

.PARAMETER ExcelFilePath
    Path to the input Excel file. Required.

.PARAMETER MappingFilePath
    Path to cell-to-TaskOverride JSON mapping file. Defaults to ./workshop-mapping.json
    relative to the script's directory.

.PARAMETER OutputFilePath
    Path for the generated JSON output. Defaults to ./output.json.

.PARAMETER KnownPillars
    List of pillars to always include in output. Defaults to:
    identity, devices, data, network, infrastructure, security-ops

.EXAMPLE
    .\ConvertZTWorkshopToJson.ps1 -ExcelFilePath "C:\Workshop\ZeroTrustTemplate.xlsx"

.EXAMPLE
    .\ConvertZTWorkshopToJson.ps1 `
        -ExcelFilePath "C:\Workshop\ZeroTrustTemplate.xlsx" `
        -MappingFilePath "C:\Config\workshop-mapping.json" `
        -OutputFilePath "C:\Output\workshop-overrides.json"
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$ExcelFilePath,

    [Parameter(Mandatory = $false)]
    [string]$MappingFilePath = (Join-Path $PSScriptRoot "workshop-mapping.json"),

    [Parameter(Mandatory = $false)]
    [string]$OutputFilePath = "./output.json",

    [Parameter(Mandatory = $false)]
    [string[]]$KnownPillars = @("identity", "devices", "data", "network", "infrastructure", "security-ops")
)

# --- Validate inputs ---

if (-not (Test-Path $ExcelFilePath)) {
    Write-Error "Excel file not found: $ExcelFilePath"
    exit 1
}

if (-not (Test-Path $MappingFilePath)) {
    Write-Error "Mapping file not found: $MappingFilePath (the mapping file is required)"
    exit 1
}

$ExcelFilePath = (Resolve-Path $ExcelFilePath).Path

# --- Load mapping file ---

$mappingRaw = Get-Content -Path $MappingFilePath -Raw -Encoding UTF8
$mapping = $mappingRaw | ConvertFrom-Json

# --- Status mapping dictionary ---

$statusMap = @{
    "☉ Not started"       = "not-started"
    "✜ In planning"       = "in-planning"
    "✜ Planned"           = "planned"
    "▷ In progress"       = "in-progress"
    "✓ Completed"         = "completed"
    "⦿ Blocked"           = "blocked"
    "✢ First Party other" = "first-party-other"
    "※ Third Party"       = "third-party"
    "✕ Will not pursue"   = "will-not-pursue"
    "⚐ MS Roadmap"        = "ms-roadmap"
    "⚐ Follow up"         = "follow-up"
    "✕ Not Applicable"    = "not-applicable"
}

# --- Initialize pillars output (known pillars first) ---

$pillars = [ordered]@{}
foreach ($p in $KnownPillars) {
    $pillars[$p] = [ordered]@{
        taskOverrides = [ordered]@{}
    }
}

# --- Open Excel via COM ---

$excel = $null
$workbook = $null

try {
    $excel = New-Object -ComObject Excel.Application
}
catch {
    Write-Error "Failed to create Excel COM object. Is Excel installed? $_"
    exit 1
}

$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $workbook = $excel.Workbooks.Open($ExcelFilePath)

    # --- Process each pillar in the mapping ---

    foreach ($pillarName in ($mapping.PSObject.Properties.Name)) {
        $pillarConfig = $mapping.$pillarName
        $sheetName = $pillarConfig.sheetName
        $cellMap = $pillarConfig.cells

        # Try to access the worksheet
        $sheet = $null
        try {
            $sheet = $workbook.Sheets.Item($sheetName)
        }
        catch {
            Write-Warning "Sheet not found in workbook: '$sheetName' (pillar: $pillarName). Skipping."
            # Ensure pillar exists with empty taskOverrides
            if (-not $pillars.Contains($pillarName)) {
                $pillars[$pillarName] = [ordered]@{
                    taskOverrides = [ordered]@{}
                }
            }
            continue
        }

        # Ensure pillar exists in output
        if (-not $pillars.Contains($pillarName)) {
            $pillars[$pillarName] = [ordered]@{
                taskOverrides = [ordered]@{}
            }
        }

        # Process each cell in the mapping
        if ($null -eq $cellMap) { continue }

        foreach ($prop in $cellMap.PSObject.Properties) {
            $cellAddr = $prop.Name
            $overrideId = $prop.Value

            $cell = $sheet.Range($cellAddr)

            # Read status
            $cellText = ""
            if ($null -ne $cell.Text) {
                $cellText = $cell.Text.Trim()
            }

            if ($cellText -ne "" -and $statusMap.ContainsKey($cellText)) {
                $status = $statusMap[$cellText]
            }
            elseif ($cellText -ne "") {
                Write-Warning "Unrecognized status value '$cellText' in cell $cellAddr (pillar: $pillarName). Defaulting to 'not-reviewed'."
                $status = "not-reviewed"
            }
            else {
                $status = "not-reviewed"
            }

            # Read notes (cell comment)
            $notes = ""
            try {
                $comment = $cell.Comment
                if ($null -ne $comment) {
                    $rawComment = $comment.Text()
                    if (-not [string]::IsNullOrEmpty($rawComment)) {
                        $colonNewlineIdx = $rawComment.IndexOf(":`n")
                        if ($colonNewlineIdx -ge 0) {
                            $notes = $rawComment.Substring($colonNewlineIdx + 2)
                        }
                        else {
                            $notes = $rawComment
                        }
                    }
                }
            }
            catch {
                $notes = ""
            }

            $pillars[$pillarName].taskOverrides[$overrideId] = [ordered]@{
                status = $status
                notes  = $notes
            }
        }
    }
}
finally {
    # --- Clean up Excel COM objects ---
    try {
        if ($null -ne $workbook) {
            $workbook.Close($false)
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) | Out-Null
        }
    }
    catch {
        Write-Warning "Failed to close workbook: $_"
    }

    try {
        if ($null -ne $excel) {
            $excel.Quit()
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
        }
    }
    catch {
        Write-Warning "Failed to quit Excel: $_"
    }

    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

# --- Compute statistics ---

$totalTasks = 0
$modifiedTasks = 0
$completedTasks = 0
$inProgressTasks = 0
$plannedTasks = 0
$pillarsWithChanges = @()

foreach ($pillarName in $pillars.Keys) {
    $overrides = $pillars[$pillarName].taskOverrides
    $pillarHasChanges = $false

    foreach ($overrideId in $overrides.Keys) {
        $entry = $overrides[$overrideId]
        $totalTasks++

        $isModified = ($entry.status -ne "not-reviewed") -or ($entry.notes -ne "")
        if ($isModified) {
            $modifiedTasks++
            $pillarHasChanges = $true
        }

        switch ($entry.status) {
            "completed"   { $completedTasks++ }
            "in-progress" { $inProgressTasks++ }
            "planned"     { $plannedTasks++ }
        }
    }

    if ($pillarHasChanges) {
        $pillarsWithChanges += $pillarName
    }
}

# --- Build output structure ---

$now = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss.fffZ")

$output = [ordered]@{
    metadata = [ordered]@{
        version            = "1.0.0"
        formatVersion      = "1.0"
        exportedAt         = $now
        applicationVersion = "1.0.0"
        exportType         = "full-configuration"
        scope              = "all"
        description        = "Zero Trust Workshop Export"
    }
    configuration = [ordered]@{
        applicationState = [ordered]@{
            currentPillar = "identity"
            lastModified  = $now
        }
        pillars        = $pillars
        globalSettings = [ordered]@{
            preferences = [ordered]@{
                autoSave            = $true
                confirmationDialogs = $true
            }
        }
    }
    statistics = [ordered]@{
        totalTasks         = $totalTasks
        modifiedTasks      = $modifiedTasks
        completedTasks     = $completedTasks
        inProgressTasks    = $inProgressTasks
        plannedTasks       = $plannedTasks
        pillarsWithChanges = $pillarsWithChanges
    }
}

# --- Write JSON output (convert 4-space to 2-space indentation) ---

$json = $output | ConvertTo-Json -Depth 10

# Convert 4-space indentation to 2-space
$lines = $json -split "`n"
$result = foreach ($line in $lines) {
    if ($line -match '^( +)') {
        $spaces = $Matches[1].Length
        $newSpaces = [math]::Floor($spaces / 2)
        (' ' * $newSpaces) + $line.TrimStart()
    }
    else {
        $line
    }
}
$json = $result -join "`n"

$resolvedOutput = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputFilePath)
[System.IO.File]::WriteAllText($resolvedOutput, $json, [System.Text.Encoding]::UTF8)

Write-Host "Output written to: $resolvedOutput"
