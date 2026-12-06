"""WinIR v1 launcher: one-command setup and run for CSV_Merge.py.

CSV_Merge.py reads its four folder paths from environment variables. This
launcher derives all four from a single workspace folder instead, creates that
folder layout on first use, checks the inputs before the merge moves anything,
and then hands off to CSV_Merge.main() unchanged.

It is also the entry point for the single-file PyInstaller build. See the
README for build instructions.

Usage:
    python winir.py init   [--root C:\\WinIR]    create the workspace
    python winir.py [run]  [--root C:\\WinIR]    run a comparison

Workspace layout:
    <root>\\Baseline\\        CSVs from a known-good host, directly in this folder
    <root>\\Case_Data\\       copy the collector's Target folder in here
    <root>\\Cases\\           numbered case folders, one per run
    <root>\\Configs\\         CF_config.json, editable without rebuilding

If --root is not given and the WinIR_* environment variables are set, those
are used, so existing setups keep working.
"""

import argparse
import os
import shutil
import sys

import CSV_Merge

__version__ = CSV_Merge.__version__

CONFIG_NAME = "CF_config.json"
DEFAULT_ROOT = r"C:\WinIR" if os.name == "nt" else os.path.join(os.path.expanduser("~"), "WinIR")


def bundled_config_path():
    """CF_config.json shipped with the launcher: inside the PyInstaller bundle
    when frozen, otherwise next to this file."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, CONFIG_NAME)


def resolve_paths(root_arg):
    """Map the workspace onto the four paths CSV_Merge.py expects.

    An explicit --root always wins. Without one, each WinIR_* environment
    variable that is set is honoured, and the rest come from the default root.
    """
    root = root_arg or DEFAULT_ROOT
    derived = {
        "WinIR_Baseline_Backup": os.path.join(root, "Baseline"),
        "WinIR_Case_Data": os.path.join(root, "Case_Data", "Target"),
        "WinIR_Case_folder": os.path.join(root, "Cases"),
        "WinIR_Config_Folder": os.path.join(root, "Configs"),
    }
    if root_arg:
        return derived
    return {name: os.environ.get(name) or path for name, path in derived.items()}


def init_workspace(paths):
    for key in ("WinIR_Baseline_Backup", "WinIR_Case_folder", "WinIR_Config_Folder"):
        os.makedirs(paths[key], exist_ok=True)
    # Case_Data is created, but not Case_Data\Target: that folder arrives from
    # the collector, and an empty one already in place invites a nested copy.
    os.makedirs(os.path.dirname(paths["WinIR_Case_Data"]), exist_ok=True)

    # CSV_Merge numbers each case one above the highest existing number, so it
    # needs a starting point.
    cases = paths["WinIR_Case_folder"]
    if not any(name.isdigit() for name in os.listdir(cases)):
        os.makedirs(os.path.join(cases, "0"), exist_ok=True)

    # Never overwrite a config the analyst has edited.
    config = os.path.join(paths["WinIR_Config_Folder"], CONFIG_NAME)
    if not os.path.exists(config):
        shutil.copyfile(bundled_config_path(), config)


def list_csvs(folder):
    return [f for f in os.listdir(folder) if f.lower().endswith(".csv")]


def preflight(paths):
    """Catch the setup mistakes CSV_Merge.py would otherwise fail on midway,
    after it has already moved files. Returns a list of problems."""
    problems = []

    baseline = paths["WinIR_Baseline_Backup"]
    if not os.path.isdir(baseline):
        problems.append(f"Baseline folder not found: {baseline}")
    elif not list_csvs(baseline):
        nested = os.path.join(baseline, "Target")
        if os.path.isdir(nested) and list_csvs(nested):
            problems.append(
                f"The baseline CSVs are inside {nested}. Move the files out of that "
                f"Target folder so they sit directly in {baseline}."
            )
        else:
            problems.append(f"No baseline CSVs in {baseline}. Collect a baseline from a known-good host first.")

    target = paths["WinIR_Case_Data"]
    if not os.path.isdir(target):
        problems.append(
            f"No target data at {target}. Copy the Target folder the collector "
            f"produced into {os.path.dirname(target)}."
        )
    elif not list_csvs(target):
        problems.append(f"{target} contains no CSVs.")

    cases = paths["WinIR_Case_folder"]
    if os.path.isdir(cases):
        stray = [name for name in os.listdir(cases) if not name.isdigit()]
        if stray:
            problems.append(
                f"{cases} must hold only numbered case folders. Move these out: {', '.join(sorted(stray))}"
            )

    config = os.path.join(paths["WinIR_Config_Folder"], CONFIG_NAME)
    if not os.path.isfile(config):
        problems.append(f"Missing {config}. Run 'init' to restore the default rules.")

    return problems


def latest_case(cases):
    numbers = [int(name) for name in os.listdir(cases) if name.isdigit()]
    return max(numbers) if numbers else None


def started_from_explorer():
    """True when a frozen build was double-clicked on Windows, so its console
    window would close before the output could be read."""
    if os.name != "nt" or not getattr(sys, "frozen", False):
        return False
    try:
        import ctypes
        processes = (ctypes.c_uint * 2)()
        return ctypes.windll.kernel32.GetConsoleProcessList(processes, 2) <= 1
    except Exception:
        return False


def main(argv=None):
    parser = argparse.ArgumentParser(
        prog="winir-merge",
        description="Baseline vs. target differential analysis for Windows IR triage.",
    )
    parser.add_argument("command", nargs="?", choices=("run", "init"), default="run",
                        help="'init' creates the workspace; 'run' (default) compares baseline and target")
    parser.add_argument("--root", help=f"workspace folder (default: {DEFAULT_ROOT})")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    args = parser.parse_args(argv)

    paths = resolve_paths(args.root)
    init_workspace(paths)

    if args.command == "init":
        print("Workspace ready:")
        for name, path in paths.items():
            print(f"  {name:<22} {path}")
        print("\nNext: put baseline CSVs in the Baseline folder, copy a collector's Target")
        print("folder into Case_Data, then run this again without 'init'.")
        return 0

    problems = preflight(paths)
    if problems:
        print("Nothing was moved. Fix the following and run again:\n")
        for problem in problems:
            print(f"  - {problem}")
        return 1

    # CSV_Merge.main() reads these at call time.
    os.environ.update(paths)
    CSV_Merge.main()

    case = latest_case(paths["WinIR_Case_folder"])
    print(f"\nCase {case} complete: {os.path.join(paths['WinIR_Case_folder'], str(case), 'Output')}")
    return 0


if __name__ == "__main__":
    pause = started_from_explorer()
    try:
        code = main()
    except Exception as exc:
        print(f"\nWinIR failed: {exc}")
        code = 1
    if pause:
        input("\nPress Enter to close.")
    sys.exit(code)
