# QSEoW-Script-Compare

PowerShell script that compares the **load scripts of two Qlik Sense Enterprise on Windows (QSEoW) apps**, tab by tab, and produces a readable text report with exact line numbers.

It connects to the server with [Qlik-CLI](https://github.com/ahaydon/Qlik-Cli), exports both apps **without data**, extracts the load script from the `.qvf` files, saves it as `.qvs` and diffs the two scripts. No Git or external diff tool is required.

Typical use: check what changed between the **Production** version of an app and the **UAT / new release** before promoting it.

## Features

- **Tab-by-tab comparison**: scripts are split on the `///$tab <name>` markers, and the report has one section per tab that contains differences.
- **Real line diff (LCS)**: lines moved within a tab are detected, and the output follows the order of the script.
- **Case-sensitive**: `[Customer]` and `[CUSTOMER]` are different.
- **Normalized**: leading/trailing whitespace is trimmed and runs of spaces/tabs are collapsed to one, so re-indentation is not reported as a change.
- **Blank lines ignored**, but still counted: line numbers match the ones in the Qlik script editor (numbered per tab, starting from 1).
- **Added/removed tabs** are reported as `[SOLO NELLA NUOVA]` / `[SOLO NELLA VECCHIA]` (new-only / old-only).
- **One report file**, written in a single operation, with a summary of the tabs that changed.
- **Optional CSV output** (`-EsportaCsv`) to analyse the differences in a Qlik Sense app: one pair of files per run.
- **Parameter validation** (valid and different GUIDs, valid output path) and **clean-up** of temporary `.qvf` files even when something fails.

## Prerequisites

- Windows PowerShell 5.1 (or newer) on a machine that can reach the QSEoW server.
- The [Qlik-CLI](https://github.com/ahaydon/Qlik-Cli) PowerShell module (tested with 1.23.1).
- A Windows account with **read and export permissions** on both apps (the script connects with the current credentials).
- Write access to the output folder (a UNC path is fine).

## Setup

Before the first run, edit the two default values in the `param` block (or always pass them on the command line):

```powershell
[string]$Server      = "server-address"   # your QSEoW hostname / FQDN
[string]$CartellaOut = "out-path"         # folder for the .qvs files and the report
```

## Usage

```powershell
.\QSEoW-Script-Compare.ps1 -AppIdVecchia "<old app GUID>" -AppIdNuova "<new app GUID>"
```

With an explicit server and output folder:

```powershell
.\QSEoW-Script-Compare.ps1 `
    -AppIdVecchia "11111111-1111-1111-1111-111111111111" `
    -AppIdNuova   "22222222-2222-2222-2222-222222222222" `
    -Server       "qlik.company.local" `
    -CartellaOut  "D:\Reports"
```

### Parameters

| Parameter | Required | Description |
|---|---|---|
| `-AppIdVecchia` | yes | GUID of the baseline app (e.g. Production). |
| `-AppIdNuova` | yes | GUID of the target app (e.g. UAT / new release). Must differ from `-AppIdVecchia`. |
| `-Server` | no | QSEoW hostname or FQDN. Default: `server-address` (placeholder, edit it). |
| `-CartellaOut` | no | Output folder, created if missing. Default: `out-path` (placeholder, edit it). |
| `-EsportaCsv` | no | Switch. Also writes two CSV files (one pair per run) that can be loaded in a Qlik Sense app. See [Qlik-ready CSV output](#qlik-ready-csv-output-optional). |
| `-ConservaQvf` | no | Switch, for troubleshooting. Keeps a copy of the two exported `.qvf` files in the output folder. Combine with `-Verbose` to see in which stream of the `.qvf` the script was found. |

The app GUIDs can be found in the QMC (Apps) or in the app URL.

## Output

Three files are written to the output folder, all with the same timestamp (plus two CSV files with `-EsportaCsv`, see below):

| File | Content |
|---|---|
| `<OldAppName>_OLD_<timestamp>.qvs` | Full load script of the old app. |
| `<NewAppName>_NEW_<timestamp>.qvs` | Full load script of the new app. |
| `Report_Diff_<timestamp>.txt` | The diff report. |

### Report format

- `[ - | Riga Y ]` = line present in the **old** app, at line Y of the tab.
- `[ + | Riga X ]` = line present in the **new** app, at line X of the tab.

Example (names are fictitious):

```text
====================================================================
REPORT CONFRONTO SCRIPT QLIK
Data        : 02/12/2026 11:58:59
App Vecchia : Sales_ETL_v1.0 [11111111-1111-1111-1111-111111111111]
App Nuova   : Sales_ETL [22222222-2222-2222-2222-222222222222]
File QVS Old: D:\Reports\Sales_ETL_v1.0_OLD_20261202_115859.qvs
File QVS New: D:\Reports\Sales_ETL_NEW_20261202_115859.qvs
====================================================================
...
====================================================================
Tab totali: 12  |  uguali: 9  |  con differenze: 3
Righe aggiunte (+): 7  |  righe rimosse (-): 3

Tab con differenze:
  - Changelog  (+1 / -0)
  - Orders  (+4 / -1)
  - Sub  (+2 / -2)

--------------------------------------------------------------------
TAB: Orders  (+4 / -1)
--------------------------------------------------------------------
[ - | Riga   12 ]         [Customer],
[ + | Riga   12 ]         [CUSTOMER],
[ + | Riga   13 ]         [Region],
[ + | Riga   14 ]         [Channel],
[ + | Riga   40 ]     // 1.1.0  2026-12-01  new fields Region, Channel

--------------------------------------------------------------------
TAB: Sub  (+2 / -2)
--------------------------------------------------------------------
[ - | Riga   28 ] store QVD_Tab INTO [lib://Project/QVD_Tab.qvd]
[ - | Riga   29 ] (qvd);
[ + | Riga   28 ] // store QVD_Tab INTO [lib://Project/QVD_Tab.qvd] (qvd);
[ + | Riga   29 ] // Drop Table QVD_Tab;
```

If the two scripts are identical, the report says so and no tab sections are written.

### Qlik-ready CSV output (optional)

With `-EsportaCsv`, two more files are written for each run, so the differences can be filtered and kept over time in a Qlik Sense app:

```powershell
.\QSEoW-Script-Compare.ps1 -AppIdVecchia "<old GUID>" -AppIdNuova "<new GUID>" -EsportaCsv
```

Both files are UTF-8 (with BOM), use `;` as the delimiter and have a header row. One pair of files is created per run (the timestamp is part of the name), so previous runs are never overwritten and can be loaded together with a wildcard (`Diff_Righe_*.csv`).

| File | One row per | Columns |
|---|---|---|
| `Diff_Righe_<timestamp>.csv` | changed line | `RunId`, `AppVecchiaId`, `AppVecchiaNome`, `AppNuovaId`, `AppNuovaNome`, `Tab`, `Tipo`, `Riga`, `Testo`, `IsCommento` |
| `Diff_Tab_<timestamp>.csv` | tab (including unchanged ones) | `RunId`, `AppVecchiaId`, `AppVecchiaNome`, `AppNuovaId`, `AppNuovaNome`, `Tab`, `Stato`, `RigheAggiunte`, `RigheRimosse` |

- `RunId` is the run timestamp and links the two files.
- `Tipo` is `+` (line only in the new app) or `-` (line only in the old app); `Riga` is the line number inside the tab.
- `IsCommento` is `1` when the line starts with `//`, so comment-only changes (changelog, commented-out code) can be filtered out. Block comments (`/* ... */`) are not detected.
- `Stato` is `UGUALE`, `MODIFICATO`, `SOLO NELLA VECCHIA` or `SOLO NELLA NUOVA`.
- If there are no differences, `Diff_Righe_*.csv` contains only the header row.

## How it works

1. Connects to the server with `Connect-Qlik` using the current Windows credentials.
2. Exports each app with `Export-QlikApp -skipdata` into a temporary folder.
3. Scans the `.qvf` for Zlib streams, decompresses them and picks the one that contains the load script.
4. Splits each script into tabs (`///$tab`), normalizes the lines and compares them tab by tab with an LCS line diff.
5. Writes the `.qvs` files and the report, then removes the temporary `.qvf` files.

## Limitations

- **Tabs are matched by name** (case-sensitive). A renamed tab appears as one tab only in the old app and one only in the new app. Duplicate names are suffixed with `#2`, `#3`, ...
- **The diff is line-based**, not statement-based: a statement spread over several lines is reported line by line. **Comments are part of the script**, so changes in comments (e.g. changelog lines) are reported as differences.
- **Script extraction is heuristic**: the script is found by looking for Zlib streams in the `.qvf` that look like a Qlik script. It works on the versions tested, but may need adjusting if the `.qvf` format changes. An empty or whitespace-only script is never accepted as a result: the script keeps looking and, if it finds nothing, stops with an error instead of producing an empty `.qvs`. In that case run it again with `-ConservaQvf -Verbose` to keep the `.qvf` files and see where the script was found.
- For a single tab larger than roughly 5000 lines per side, the full LCS would be too heavy: the script warns and reports the changed area as all-removed / all-added.
- `Connect-Qlik` is called with `-TrustAllCerts`, so the server certificate is **not validated**. Remove that switch in the script if your server has a trusted certificate.
- The user running the script must be allowed to export both apps.

## Notes

- Console messages and report labels are in Italian (`Vecchia` = old, `Nuova` = new, `Riga` = line).
- Apps are exported with `-skipdata`, so the app data is not exported, only its structure and script.

## License

No license has been set yet. Add one (for example MIT) if you want others to reuse the script.
