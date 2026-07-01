# NCR monthly export (`NcrReportExport` folder)

Produces the client **DWN_NCRDATA_D_** CSV (and a QA log) from SharePoint **GuardiansPost**, replacing the slow Power Automate flow.

## What you need

- Windows with **PowerShell 5.1** or later (included on Windows 10/11)
- Access to **GuardiansPost** with the same account you use for QA audits
- One-time **Microsoft Graph** sign-in when prompted (device code in the browser)

No extra modules are required for the default export (uses Microsoft Graph device login).

## Quick start (May 2026)

1. Copy `NcrExport.config.ps1.example` to `NcrExport.config.ps1` and set your email:
   ```powershell
   $Script:NcrExportUserEmail = 'your.name@downer.co.nz'
   ```
2. Double-click **`Run-NcrExport.bat`**, or open PowerShell in this folder and run:
   ```powershell
   .\Run-NcrExport.ps1
   ```
3. When prompted, open https://login.microsoft.com/device and enter the code shown.
4. CSV files are written to this folder:
   - `DWN_NCRDATA_D_yyyyMMdd_timestamp.csv` — deliverable
   - `DWN_NCRDATA_QA_yyyyMMdd_timestamp.csv` — internal QA log

## Other months

```powershell
.\Run-NcrExport.ps1 -ReportMonth '2026-06'
```

Skip validation (not recommended):

```powershell
.\Run-NcrExport.ps1 -ReportMonth '2026-05' -NoValidate
```

## Files in this folder

| File | Purpose |
|------|---------|
| `Run-NcrExport.ps1` / `Run-NcrExport.bat` | Easy entry point |
| `Export-NcrReport.ps1` | Main export |
| `Validate-NcrReport.ps1` | Post-export checks (used automatically with `-Validate`) |
| `Test-NcrSharePoint.ps1` | Connection test only (5 sample list items) |
| `NcrExport.config.ps1.example` | Optional settings template |

## Troubleshooting

**Device login / consent errors**  
Ask IT to grant org-wide consent for **Microsoft Graph Command Line Tools** with **Sites.Read.All**.

**No audits found / very few rows**  
Run a connection test:

```powershell
.\Test-NcrSharePoint.ps1
```

**Execution policy blocked**  
Use the `.bat` file, or run once:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
```

## Advanced

Direct export (same as the wrapper):

```powershell
.\Export-NcrReport.ps1 -ReportMonth '2026-05' -Validate -UserEmail 'your.name@downer.co.nz'
```
