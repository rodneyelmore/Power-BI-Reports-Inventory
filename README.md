# Power BI Reports Inventory

PowerShell script to inventory Power BI reports across a tenant and export report lineage to CSV.

## What It Does

- Authenticates with a Microsoft Entra service principal.
- Enumerates tenant reports, datasets, and workspaces via Power BI Admin APIs.
- Maps each report to:
  - Workspace ID and Workspace Name
  - Dataset
  - Datasources
  - Databases
  - Tables
- Exports a flattened CSV for downstream data lake ingestion.
- Writes log and metrics files for execution visibility.

## Files

- `powerbi-tenant-report-inventory.ps1`: Main export script.
- `powerbi-tenant-report-inventory.config.sample.json`: Config template.

## Prerequisites

- PowerShell 5.1+ or PowerShell 7+
- Service principal enabled for Power BI admin read APIs
- Appropriate Power BI tenant/workspace permissions

## Quick Start

1. Copy and edit config file:

```powershell
Copy-Item .\powerbi-tenant-report-inventory.config.sample.json .\config.json
notepad .\config.json
```

2. Run the script:

```powershell
.\powerbi-tenant-report-inventory.ps1 -ConfigPath .\config.json
```

3. Optional: use timestamped output paths:

```powershell
$ts = Get-Date -Format 'yyyyMMdd_HHmmss'
.\powerbi-tenant-report-inventory.ps1 `
  -ConfigPath .\config.json `
  -OutputPath "C:\exports\powerbi_report_lineage_$ts.csv" `
  -LogPath ".\powerbi_export_$ts.log" `
  -MetricsPath ".\powerbi_export_metrics_$ts.json"
```

## Output

The CSV includes columns such as:

- `ReportId`, `ReportName`
- `WorkspaceId`, `WorkspaceName`
- `DatasetId`, `DatasetName`
- `DataSourceTypes`, `DataSourceServers`, `Databases`, `Tables`
- `ExtractedAtUtc`

## Notes

- Some datasets may return `404` for table metadata depending on connector/source behavior and permissions.
- The script logs these as warnings and continues export.
- Do not commit real secrets. Keep `config.json` local.
