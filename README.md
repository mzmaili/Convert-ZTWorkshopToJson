# Convert-ZTWorkshopToJson

PowerShell script that converts a Zero Trust Workshop Excel file (`.xlsx`) into a structured JSON file ready to be imported to the new Zero Trust Workshop web interface [ZeroTrust.Microsoft.com](https://ZeroTrust.Microsoft.com). It reads status values and notes from specific cells across multiple worksheet pillars.

## Prerequisites

- **Windows** with **Microsoft Excel** installed (uses COM automation)
- **PowerShell 5.1+**
- A populated `workshop-mapping.json` mapping file

## Usage

```powershell
.\ConvertZTWorkshopToJson.ps1 -ExcelFilePath ".\ZeroTrustTemplate.xlsx"
```

With all parameters:

```powershell
.\ConvertZTWorkshopToJson.ps1 `
    -ExcelFilePath "C:\Workshop\ZeroTrustTemplate.xlsx" `
    -MappingFilePath "C:\Config\workshop-mapping.json" `
    -OutputFilePath "C:\Output\workshop-overrides.json"
```

### Parameters

| Parameter | Required | Default | Description |
|---|---|---|---|
| `-ExcelFilePath` | Yes | — | Path to the input Excel `.xlsx` file. |
| `-MappingFilePath` | No | `./workshop-mapping.json` | Path to the cell-to-TaskOverride mapping file. |
| `-OutputFilePath` | No | `./output.json` | Path for the generated JSON output. |
| `-KnownPillars` | No | `identity, devices, data, network, infrastructure, security-ops` | Pillars to always include in output. |

## Mapping File

The `workshop-mapping.json` file defines which Excel cells to read for each pillar. Each pillar has a `sheetName` (the Excel worksheet name) and a `cells` dictionary mapping cell addresses to task override IDs:

```json
{
  "identity": {
    "sheetName": "Identity Roadmap",
    "cells": {
      "RMI_001_F_App": "RMI_001",
      "RMI_005_T_App": "RMI_141"
    }
  },
  "devices": {
    "sheetName": "Devices Roadmap",
    "cells": {}
  }
}
```

## Status Mapping

Excel cell values are mapped to normalized status strings:

| Excel Cell Value | JSON Status |
|---|---|
| `☉ Not started` | `not-started` |
| `✜ In planning` | `in-planning` |
| `✜ Planned` | `planned` |
| `▷ In progress` | `in-progress` |
| `✓ Completed` | `completed` |
| `⦿ Blocked` | `blocked` |
| `✢ First Party other` | `first-party-other` |
| `※ Third Party` | `third-party` |
| `✕ Will not pursue` | `will-not-pursue` |
| `⚐ MS Roadmap` | `ms-roadmap` |
| `⚐ Follow up` | `follow-up` |
| `✕ Not Applicable` | `not-applicable` |
| *(empty or unrecognized)* | `not-reviewed` |

## Notes Extraction

Cell comments (Excel Notes) are extracted with the author prefix (`AuthorName:\n`) automatically stripped. If a cell has no comment, notes default to an empty string.

## Output

The script produces a JSON file with:

- **metadata** — export timestamp and version info
- **configuration** — pillar data with task overrides (status + notes)
- **statistics** — counts of total, modified, completed, in-progress, and planned tasks
