<<<<<<< HEAD
# Grafana → Excel Sync (Windows 11) — V3

A Windows desktop utility that connects to a Grafana server, discovers dashboards at runtime, lets you select a dashboard and an existing `.xlsx` workbook, and exports Grafana **table panels** into Excel. It keeps existing workbook sheets (including `Server Inventory`) untouched and appends each selected panel's rows to its own worksheet.

## What V3 does

- Accepts a Grafana host/IP or URL at runtime. A reverse-proxy base path is retained when supplied.
- Uses Grafana's live dashboard search API; the dashboard UID is not hardcoded.
- Lets you choose a dashboard every interactive run and choose any existing `.xlsx` workbook.
- Stores each server's username/password in Windows Credential Manager (via `keyring`), not in the workbook or settings JSON.
- Reads table panels and Prometheus expression targets dynamically from the selected dashboard JSON.
- Reads current dashboard template-variable selections and substitutes them into PromQL expressions.
- Uses the dashboard's configured default time range unless `--from-time` is supplied.
- Builds Excel headers from returned Grafana data-frame fields/labels; no VM names, metric names, column headings, dashboard UID, datasource UID, server IP, or panel IDs are hardcoded.
- Combines target frames by common VM identity labels (for example `instance`, `hostname`, `host`, `node`, or `ip`) where available, then appends one row per identified VM/entity.
- Keeps the original workbook sheets and appends data to a worksheet for each table panel. New columns discovered on later runs are added to the worksheet header.

## Important boundaries

This version targets **Prometheus-backed Grafana table panels**. Grafana transformations (joins, organize fields, calculated fields, field overrides, value mappings, display units and formatting) are not executed by the Grafana datasource query API. Therefore, the exported columns and raw values are built from the query data frames and may not be pixel-for-pixel identical to a transformed/rendered Grafana panel. If a panel relies on transformations, expressions, mixed datasources, SQL, Loki, Infinity, or a plugin-specific query model, it may be incomplete or skipped; the log will show query failures. Datasource adapters and transformation support would be a separate extension.

For best results, use table panels whose Prometheus targets return a shared VM identity label (such as `instance` or `hostname`). If the panel has no common identity label, records may not merge into one VM row reliably.

**Security:** Basic Auth over plain HTTP is not encrypted. Prefer HTTPS. Use HTTP only on a trusted VPN/LAN. Do not put credentials in scripts or Excel files.

## Install (Windows 11)

1. Extract this ZIP to a stable folder such as `C:\GrafanaExcelSync`.
2. Install Python 3.11+ and ensure `python` is on PATH.
3. Open PowerShell in the extracted folder:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
```

If activation is blocked, run the interpreter directly: `\.venv\Scripts\python.exe app.py`.

## Run

```powershell
.\.venv\Scripts\python.exe app.py
```

1. Enter the Grafana base URL (host/IP or URL).
2. Enter credentials for that Grafana server on first use.
3. Select a dashboard from the live list.
4. Select the existing Excel workbook.
5. The app discovers its table panels, queries supported Prometheus targets, and appends rows.

Close the workbook in Excel before syncing. The application writes to the selected workbook in place; make a backup before the first run.

## Time range

By default, V3 uses the selected dashboard's configured `time.from` and `time.to` values. Override the start with an explicit Grafana time expression if needed:

```powershell
.\.venv\Scripts\python.exe app.py --from-time now-1h
```

For scheduled runs, first complete an interactive run. Then use Windows Task Scheduler:

- Program: `C:\GrafanaExcelSync\.venv\Scripts\python.exe`
- Arguments: `C:\GrafanaExcelSync\app.py --scheduled`
- Start in: `C:\GrafanaExcelSync`
- Trigger: choose your preferred schedule
- Initially select **Run only when user is logged on** so Windows Credential Manager is available.

Scheduled mode uses the last saved Grafana URL, dashboard UID and workbook path. To change them, run interactively again.

## Files / troubleshooting

- Log: `logs\automation.log`
- Non-secret selections: `%APPDATA%\GrafanaExcelSync\settings.json`
- Passwords: Windows Credential Manager, keyed by Grafana base URL.
- `401/403`: check credentials and dashboard/datasource permissions.
- Connection failure: connect to the required VPN and test the Grafana host/port.
- Empty panel: check the panel query, current dashboard variable selections, and log.
- Excel permission error: close the workbook and retry.
=======
# grafanaPull
This script pulls the grafana dashboards into excel.
>>>>>>> 376297285b6d5b044f6b9381dba89292796d79d2
