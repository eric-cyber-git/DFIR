> **Frozen — WinIR v1.0.0.**
> This is the original toolkit, preserved unchanged at git tag `v1.0.0` and on
> branch `v1-legacy`. The write-up linked below describes this code, which is
> why it stays reachable. It receives no feature work.
>
> The current architecture is described in the [root README](../../README.md).

---

# Windows Incident Response Triage Toolkit

See the entire write up with screenshots here: https://www.eric-cyber.com/labs/windows-ir-differential-triage/

This project provides a lightweight, modular workflow for performing differential analysis between a known-good Windows system and a potentially compromised one.

Built using Python and PowerShell, it enables rapid, low-cost triage in environments that lack full-fledged EDR or DFIR capabilities.

## Components

- `01_Artifact_Collector.ps1`: PowerShell script for gathering forensic artifacts
- `CSV_Merge.py`: Merges and highlights differences between baseline and target artifacts
- `CF_config.json`: Defines Excel conditional formatting for highlighting anomalies
- `winir.py`: Launcher that sets up the workspace and runs the merge with one command
- `build.ps1`: Builds `winir-merge.exe`, a single-file executable of the launcher

## What the collector gathers

Built in, using PowerShell and Windows commands:

- Services, scheduled tasks, DNS cache, the process list, and a one-minute sample of TCP connections

With Sysinternals `autorunsc.exe` (required):

- Autostart locations, with hashes and signer details

With Eric Zimmerman's tools (optional, each runs only if its binary is present):

| Tool | Artifact | Output CSV | Highlighted on |
| --- | --- | --- | --- |
| PECmd | Prefetch | `prefetch.csv` | `ExecutableName` |
| AppCompatCacheParser | Shimcache | `shimcache.csv` | `Path` |
| AmcacheParser | Amcache file entries | `amcache.csv` | `FullPath` |
| RECmd + `Kroll_Batch.reb` | System hives | `registry_system.csv` | `ValueData` |
| RECmd + `Kroll_Batch.reb` | User hives | `registry_users.csv` | `ValueData` |
| EvtxECmd | Selected event IDs | `evtx.csv` | Not highlighted (timeline review) |

The EZ tools run through a small harness in the collector. A tool whose binary is missing is skipped
with a message, so the collector still runs with none of them. Their console output goes to
`ez_tools_log.txt`, which travels with the results.

## Prerequisites

Target host (collection):

- Windows PowerShell 5.1, run elevated (the collector uses `Get-WmiObject`, which PowerShell 7 removed)
- Sysinternals `autorunsc.exe`
- Optionally, any of the EZ tools above. Check the .NET runtime requirement of the build you download.
- The collector works out of `C:\temp\_temp`. Copy the script and the binaries there and run the script from that folder:

```text
C:\temp\_temp\
  01_Artifact_Collector.ps1
  autorunsc.exe
  PECmd.exe
  AppCompatCacheParser.exe
  AmcacheParser.exe
  RECmd\RECmd.exe          (keep the BatchExamples folder with it)
  EvtxECmd\EvtxECmd.exe    (keep the Maps folder with it)
```

Analysis machine:

- Microsoft Excel, which the merge opens the finished workbook in
- Either `winir-merge.exe` (no Python needed), or Python 3.10 or higher with the packages in
  `CSV_Merge/requirements.txt`

## Quick start (analysis machine)

With the executable:

```text
winir-merge.exe init
```

From source:

```text
cd CSV_Merge
python -m pip install -r requirements.txt
python winir.py init
```

`init` creates the workspace, by default at `C:\WinIR` (pass `--root` to put it elsewhere):

```text
C:\WinIR\
  Baseline\     CSVs from a known-good host, directly in this folder
  Case_Data\    copy the collector's Target folder in here
  Cases\0\      numbered case folders, one per run
  Configs\      CF_config.json, editable without rebuilding the executable
```

## Workflow

1. Run `01_Artifact_Collector.ps1` on a known-good host of the same type as the target, and move the
   contents of the generated `Target` folder into `Baseline`.
2. Run it on the target host and copy the generated `Target` folder into `Case_Data`.
3. On the analysis machine, run `winir-merge.exe` (or `python winir.py`). It checks the workspace
   first and stops without moving anything if a folder is missing or misplaced.
4. Excel opens the highlighted workbook. Enable filtering and use "Filter by Color" to isolate the
   rows found on the target but not in the baseline.

Each run creates the next numbered case under `Cases`, holding the baseline, the target data, and the
workbook. Double-clicking the executable works too; the window stays open until you press Enter.

### Using environment variables instead

`CSV_Merge.py` reads its paths from four environment variables, and can be run directly with them set.
The launcher honors them too when `--root` is not given, so existing setups keep working:

- `WinIR_Baseline_Backup=C:\WinIR\Baseline`
- `WinIR_Case_Data=C:\WinIR\Case_Data\Target`
- `WinIR_Case_folder=C:\WinIR\Cases`
- `WinIR_Config_Folder=C:\WinIR\Configs`

## Building the executable

On Windows, from the `CSV_Merge` folder:

```text
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

This creates a build virtual environment, installs `requirements-build.txt`, and runs PyInstaller in
one-file mode with `CF_config.json` bundled. The result is `dist\winir-merge.exe`. PyInstaller builds
for the platform it runs on, so build on Windows to get a Windows executable.

Notes:

- The executable is around 40 MB, mostly pandas, and takes a moment to start while it unpacks.
- It is unsigned, and one-file PyInstaller builds are sometimes flagged by antivirus or EDR.
- The bundled `CF_config.json` is only a default. `init` copies it into `Configs`, and the copy there
  is what each run uses, so rules can be changed without rebuilding.

## Customization

### Adding a tool or artifact to the collector

Any command line tool that writes CSV can join the harness. Add one entry to `$EZTools` in
`01_Artifact_Collector.ps1`:

```powershell
@{ Name     = "Recycle Bin (RBCmd)"
   Exe      = "C:\temp\_temp\RBCmd.exe"
   ToolArgs = @("-d", "C:\`$Recycle.Bin", "--csv", "{out}")
   Pick     = "*.csv"; CsvOut = "recycle_bin.csv" }
```

`{out}` is replaced with a staging folder for that tool, `Pick` (and the optional `Skip`) selects the
CSV to keep, and `CsvOut` names it. Keep `CsvOut` to 22 characters or fewer: the merge adds a
`baseline_` or `target_` prefix to make the worksheet name, and Excel caps sheet names at 31.

### Highlighting a new artifact

Add a block to `CF_config.json`. There are two forms.

By column header, which the script resolves in both the target and baseline sheets. Use this for
third-party tool output, whose column order can change between releases:

```json
{ "Sheet_name": "target_recycle_bin", "Column": "FileName" }
```

By column letter, with the range and formula written out:

```json
{
  "Sheet_name": "target_services",
  "Cell_Range": "F2:F1000",
  "Formula": "AND(COUNTIF(baseline_services!$F:$F, F2) = 0, F2<>\"\")"
}
```

In the letter form, the formula must reference row 2, the first cell of the range. Excel evaluates the
formula relative to that cell, so a reference to any other row shifts every highlight.

Rules for sheets that were not collected on a run are skipped with a message.

## Why Use This?

- No expensive tooling
- Fast and portable
- Reduces review fatigue by up to 90%
- Ideal for triage, validation, and training in constrained environments
