import time
import re
import xlwings as xw
import pandas as pd
from functools import reduce
from openpyxl import load_workbook
import traceback
import hashlib
import os
import builtins

# =========================
# OUTPUT: short summary on screen, full detail in a log file
# =========================

LOG_DIR = r"C:\Users\WarnerJo1\Python\AutoTimeUpdating\logs"
LOG_KEEP = 60                # keep the newest N log files
_console_print = builtins.print
_log_fh = None
LOG_PATH = None
ISSUES = []                  # (what looks odd, why it matters) -> makes the verdict "check these"
NOTES = []                   # informational, verdict stays OK
STATS = {}                   # numbers for the final summary


def start_log():
    global _log_fh, LOG_PATH
    try:
        os.makedirs(LOG_DIR, exist_ok=True)
        LOG_PATH = os.path.join(LOG_DIR, time.strftime("%Y-%m-%d_%H%M%S") + ".txt")
        _log_fh = open(LOG_PATH, "w", encoding="utf-8")
        logs = sorted(f for f in os.listdir(LOG_DIR) if f.endswith(".txt"))
        for old in logs[:-LOG_KEEP]:
            try:
                os.remove(os.path.join(LOG_DIR, old))
            except Exception:
                pass
    except Exception:
        _log_fh = None


def print(*args, sep=" ", end="\n", **_):
    """Module-wide: detail goes to the log file only (not the screen)."""
    if _log_fh:
        _log_fh.write(sep.join(str(a) for a in args) + end)
        _log_fh.flush()


def say(msg: str = ""):
    """Shown on screen AND written to the log."""
    _console_print(msg, flush=True)
    print(msg)


def issue(what: str, why: str):
    ISSUES.append((what, why))
    print(f"ISSUE: {what} | {why}")


def note(what: str):
    NOTES.append(what)
    print(f"NOTE: {what}")


# =========================
# CONFIGURATION
# =========================

MASTER_FILE = r"C:\Users\WarnerJo1\OneDrive - Carrier Corporation\Financials\Project Cost Analysis\Project Cost Analysis - Midwest.xlsx"
RAW_SHEET   = "Query"
DEST_FILE   = r"C:\Users\WarnerJo1\OneDrive - Carrier Corporation\Salesforce Imports\Regional Hours Upload to Smartsheet.xlsx"

DEST_SHEETS = {
    "Midwest": "Midwest",
    "North Central": "NorthCentral",
}

DISCIPLINES = ["Design Engineering", "Programming", "Graphics"]

PM_OUT_COL = "Project Manager"
PM_CACHE_SHEET = "_pm_cache"  # hidden sheet in DEST_FILE: last known PM per project
# Editable list of name variants for the same person (open in Excel): name_seen -> use_name
PM_ALIAS_FILE = r"C:\Users\WarnerJo1\OneDrive - Carrier Corporation\Salesforce Imports\PM Name Aliases.csv"

# Refresh timeout safeguard (seconds)
REFRESH_TIMEOUT_SEC = 1800  # 30 minutes (configurable)

# OneDrive upload: nudge it if not synced after the first wait, then keep watching (seconds)
SYNC_NUDGE_SEC = 90
SYNC_WAIT_SEC = 900  # 15 minutes in total

# =========================
# EXCEL REFRESH (DETERMINISTIC)
# =========================

def refresh_master_workbook(path: str, timeout_sec: int = REFRESH_TIMEOUT_SEC, visible: bool = True):
    """
    Open Excel, RefreshAll, wait for async queries + calculation to finish, then save/close.
    This eliminates the "needs manual open" symptom caused by async refresh timing.
    """
    print("▶ Refreshing master workbook …")

    # Open the file the way a double-click does (normal Excel, with Office sign-in and add-ins
    # loaded). An Excel started by automation (xw.App) can't authenticate the Power BI
    # connection, so its refresh fails -- which is why data silently stopped updating.
    import os
    target = os.path.normcase(os.path.abspath(path))

    def find_book():
        for a in xw.apps:
            for b in a.books:
                try:
                    if os.path.normcase(os.path.abspath(b.fullname)) == target:
                        return a, b
                except Exception:
                    pass
        return None, None

    app, wb = find_book()
    opened_here = wb is None
    if opened_here:
        os.startfile(path)
        t0 = time.time()
        while wb is None:
            time.sleep(2)
            if time.time() - t0 > 180:
                raise TimeoutError("Excel did not open the master workbook within 3 minutes.")
            try:
                app, wb = find_book()
            except Exception:
                pass
        time.sleep(5)  # let Excel finish loading add-ins / sign-in
    print(f"• Master open in normal Excel (pid {app.pid}).")
    app.display_alerts = True  # allow a Power BI sign-in prompt if one is needed

    try:

        # Refresh every query-backed table SYNCHRONOUSLY via its QueryTable.
        # (The Power BI connection itself can't be refreshed directly through COM: it throws,
        #  and RefreshAll() can fail silently, e.g. when a Power BI sign-in is needed, leaving
        #  stale data that then gets saved.)
        refreshed, failures = [], []
        for sht in wb.api.Worksheets:
            for lo in sht.ListObjects:
                try:
                    qt = lo.QueryTable
                except Exception:
                    continue  # plain table, not query-backed
                label = f"{sht.Name}!{lo.Name}"
                try:
                    rows_before = lo.ListRows.Count
                    qt.BackgroundQuery = False
                    ok = qt.Refresh(False)  # False = wait until finished
                    if ok is False:
                        raise RuntimeError("Refresh returned False")
                    print(f"  ✓ Refreshed {label}: {rows_before} → {lo.ListRows.Count} rows")
                    STATS["rows_before"] = STATS.get("rows_before", 0) + rows_before
                    STATS["rows_after"] = STATS.get("rows_after", 0) + lo.ListRows.Count
                    refreshed.append(label)
                except Exception as e:
                    failures.append(label)
                    print(f"  ✗ FAILED to refresh {label}: {e}")

        if failures or not refreshed:
            raise RuntimeError(f"Query refresh failed for: {failures or 'no query tables found'}. "
                               f"Master NOT saved; downstream data would be stale.")

        # Pivot tables (e.g. on 'Design') read from the refreshed table, so refresh them after
        for sht in wb.api.Worksheets:
            for i in range(1, sht.PivotTables().Count + 1):
                try:
                    sht.PivotTables(i).PivotCache().Refresh()
                except Exception as e:
                    print(f"  • Pivot refresh skipped on {sht.Name}: {e}")
        print("• All queries refreshed.")

        # Wait for Power Query / async queries (if Excel exposes this)
        try:
            app.api.CalculateUntilAsyncQueriesDone()
            print("• Async queries finished.")
        except Exception:
            print("• Async wait API not available; using calc-state wait only.")

        # Wait until Excel finishes calculating
        # Excel states: 0=xlDone, 1=xlCalculating, 2=xlPending
        t0 = time.time()
        while app.api.CalculationState != 0:
            time.sleep(1)
            if time.time() - t0 > timeout_sec:
                raise TimeoutError(f"Excel refresh/calc did not finish within {timeout_sec} seconds.")

        # Strong finalization pass
        app.api.CalculateFullRebuild()

        wb.save()
        print("✅ Master refresh saved.")
    finally:
        if opened_here and wb is not None:
            try:
                app.display_alerts = False  # on failure, close WITHOUT saving and without a prompt
                wb.close()
                if len(app.books) == 0:
                    app.quit()
            except Exception:
                pass

# =========================
# HELPER FUNCTIONS
# =========================

def assign_region_from_prefix(project_name: str) -> str:
    """Classify region by reading the leading 2-letter prefix from the project string."""
    if project_name is None:
        return "Unknown"
    s = str(project_name).strip().upper()
    if len(s) < 2:
        return "Unknown"

    prefix = s[:2]  # first two characters

    north_central_prefixes = {"HA", "PI", "CV", "DT", "TL", "CB"}
    midwest_prefixes       = {"CH", "IA", "IN", "TC", "WI"}

    if prefix in north_central_prefixes:
        return "North Central"
    if prefix in midwest_prefixes:
        return "Midwest"
    return "Unknown"


def format_person_name(name):
    """Convert 'LAST, FIRST' (any case) to 'First Last', title-casing each name part."""
    if name is None or (isinstance(name, float) and pd.isna(name)):
        return None
    s = str(name).strip()
    if not s or s.lower() in ("nan", "none"):
        return None

    if "," in s:
        last, first = s.split(",", 1)
        s = f"{first.strip()} {last.strip()}"

    def cap_word(word: str) -> str:
        parts = re.split(r"([-'])", word)
        return "".join(p if p in ("-", "'") else p.capitalize() for p in parts)

    return " ".join(cap_word(w) for w in s.split())


def build_combined(df: pd.DataFrame) -> pd.DataFrame:
    df.columns = [c.strip() for c in df.columns]

    project_col      = "Details[project]"
    discipline_col   = "Details[*Task Description Grouped]"
    actual_hours_col = "[v_Details_All_Engineering_Hours]"
    est_hours_col    = "[v_Details_Budget_Hours]"

    required_cols = [project_col, discipline_col, actual_hours_col, est_hours_col]
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValueError(f"Expected columns not found: {missing}\nGot: {df.columns.tolist()}")

    def pivot_hours(source_col: str, label_prefix: str) -> pd.DataFrame:
        pivots = []
        for disc in DISCIPLINES:
            sub = df[df[discipline_col] == disc]
            piv = (
                sub.groupby(project_col, dropna=False)[source_col]
                   .sum()
                   .reset_index()
                   .rename(columns={source_col: f"{label_prefix}{disc} Hours"})
            )
            pivots.append(piv)
        return reduce(lambda L, R: pd.merge(L, R, on=project_col, how="outer"), pivots)

    actual_df = pivot_hours(actual_hours_col, "")
    est_df    = pivot_hours(est_hours_col, "Estimated ")

    combined = pd.merge(actual_df, est_df, on=project_col, how="outer")

    # Project Manager is not in the Power BI source; it's filled later by assign_project_managers()
    # (Cora exports + saved PM list). Placed right after the project column.
    combined.insert(combined.columns.get_loc(project_col) + 1, PM_OUT_COL, None)

    # Convert NaN → 0 for all hour columns (actual + estimated)
    hour_cols = [c for c in combined.columns if "Hours" in c]
    combined[hour_cols] = combined[hour_cols].fillna(0)

    # Optional: keep non-hour fields as None instead of NaN
    combined = combined.where(pd.notnull(combined), None)

    return combined


def update_table(ws, df: pd.DataFrame):
    # Read existing headers
    headers = [str(cell.value).strip() if cell.value is not None else "" for cell in ws[1]]
    has_headers = any(h for h in headers)

    if has_headers:
        # Normalize project header mapping if needed
        if "project" in headers and "Details[project]" in df.columns:
            df = df.rename(columns={"Details[project]": "project"})

        # Add any new df columns to header list
        for col in df.columns:
            if col not in headers:
                headers.append(col)

        # Rewrite header row
        for col_idx, col_name in enumerate(headers, start=1):
            ws.cell(row=1, column=col_idx, value=col_name)

        # Ensure df has every header column
        for h in headers:
            if h not in df.columns:
                df[h] = None

        # Order df to match headers
        df = df[headers]

    else:
        # No headers yet: write them from df
        headers = list(df.columns)
        for col_idx, col_name in enumerate(headers, start=1):
            ws.cell(row=1, column=col_idx, value=col_name)

    # Clear existing data rows (keep header row)
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    # Write data
    for row_idx, row in enumerate(df.itertuples(index=False), start=2):
        for col_idx, value in enumerate(row, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)


# ---- Meta sheet helpers (hidden, so we don't touch header row) ----

def get_meta_sheet(wb):
    name = "_meta"
    if name in wb.sheetnames:
        return wb[name]
    ws = wb.create_sheet(name)
    ws.sheet_state = "hidden"
    ws["A1"].value = "key"
    ws["B1"].value = "value"
    return ws

def get_meta_value(ws, key, default=""):
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 1).value == key:
            v = ws.cell(r, 2).value
            return default if v is None else v
    return default

def set_meta_value(ws, key, value):
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 1).value == key:
            ws.cell(r, 2).value = value
            return
    r = ws.max_row + 1
    ws.cell(r, 1).value = key
    ws.cell(r, 2).value = value


# ---- Project Manager list (hidden cache sheet) ----

def _is_blank(v) -> bool:
    # "nan"/"none" strings were written by an older version of format_person_name; treat as blank
    return v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip().lower() in ("", "nan", "none")

def load_pm_cache(wb) -> dict:
    """Read {project: last known PM} from the hidden cache sheet (empty if it doesn't exist)."""
    if PM_CACHE_SHEET not in wb.sheetnames:
        return {}
    ws = wb[PM_CACHE_SHEET]
    cache = {}
    for proj, pm, *_ in ws.iter_rows(min_row=2, values_only=True):
        if not _is_blank(proj) and not _is_blank(pm):
            cache[str(proj).strip()] = pm
    return cache

def save_pm_cache(wb, cache: dict):
    """Rewrite the hidden cache sheet from the dict."""
    if PM_CACHE_SHEET in wb.sheetnames:
        ws = wb[PM_CACHE_SHEET]
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)
    else:
        ws = wb.create_sheet(PM_CACHE_SHEET)
        ws.sheet_state = "hidden"
    ws.cell(1, 1).value = "project"
    ws.cell(1, 2).value = PM_OUT_COL
    for r, (proj, pm) in enumerate(sorted(cache.items()), start=2):
        ws.cell(r, 1).value = proj
        ws.cell(r, 2).value = pm

def load_pm_aliases() -> dict:
    """Read PM Name Aliases.csv ({name_seen (lowercase): use_name}); creates it with an example if missing."""
    import os, csv
    if not os.path.exists(PM_ALIAS_FILE):
        with open(PM_ALIAS_FILE, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(["name_seen", "use_name"])
            w.writerow(["Anthony Grandstaff", "Tony Grandstaff"])
        print(f"• Created {PM_ALIAS_FILE}")
    aliases = {}
    try:
        with open(PM_ALIAS_FILE, newline="", encoding="utf-8-sig") as f:
            for row in csv.DictReader(f):
                seen = (row.get("name_seen") or "").strip()
                use = (row.get("use_name") or "").strip()
                if seen and use:
                    aliases[" ".join(seen.lower().split())] = use
    except Exception as e:
        print(f"⚠️ Could not read PM aliases ({e}); names used as-is.")
    print(f"• PM name aliases loaded: {len(aliases)}")
    return aliases


def normalize_pm(name, aliases: dict):
    if _is_blank(name):
        return None
    name = str(name).strip()
    return aliases.get(" ".join(name.lower().split()), name)


def assign_project_managers(region_name: str, combined: pd.DataFrame, prev_df: pd.DataFrame, cache: dict,
                            aliases: dict = None) -> pd.DataFrame:
    """
    Fill the Project Manager column from the saved PM list (updated from Cora exports when provided).
    PMs already in the destination sheet seed the list for projects it doesn't know yet.
    Names are normalized through PM Name Aliases.csv.
    """
    aliases = aliases or {}
    prev_pm = {}
    if not prev_df.empty and "project" in prev_df.columns and PM_OUT_COL in prev_df.columns:
        for proj, pm in zip(prev_df["project"], prev_df[PM_OUT_COL]):
            if not _is_blank(proj) and not _is_blank(pm):
                prev_pm[str(proj).strip()] = str(pm).strip()
                cache.setdefault(str(proj).strip(), pm)

    combined = combined.copy()
    pms, missing = [], []
    for proj in combined["project"]:
        key = None if _is_blank(proj) else str(proj).strip()
        pm = normalize_pm(cache.get(key), aliases) if key else None
        if key and pm:
            cache[key] = pm
        elif key:
            missing.append(key)
        pms.append(pm)
    combined[PM_OUT_COL] = pd.Series(pms, index=combined.index, dtype=object)

    # Flag likely aliases: same project, same last name, different first name
    suggestions = {}
    for proj, pm in zip(combined["project"], pms):
        old = prev_pm.get(str(proj).strip())
        if old and pm and normalize_pm(old, aliases) != pm and old.split()[-1].lower() == pm.split()[-1].lower():
            suggestions[(old, pm)] = suggestions.get((old, pm), 0) + 1
    for (old, new), n in suggestions.items():
        issue(f"PM name changed from '{old}' to '{new}' on {n} job(s)",
              "Same last name, so it may be the same person spelled differently. If so, add a row "
              "to 'Salesforce Imports\\PM Name Aliases.csv' (name_seen, use_name) and rerun.")

    if missing:
        note(f"{region_name}: {len(missing)} job(s) have no PM yet ({', '.join(missing[:6])}"
             + (", …" if len(missing) > 6 else "") + "). They fill in the next time you load Cora exports.")
    return combined


def df_fingerprint(df: pd.DataFrame) -> str:
    """
    Stable fingerprint of dataframe content to detect meaningful changes.
    Prevents false 'unchanged' when totals match but rows differ.
    """
    df2 = df.copy().fillna("")
    df2 = df2.astype(str)

    sort_cols = ["project"] if "project" in df2.columns else list(df2.columns)
    df2 = df2.sort_values(sort_cols).reset_index(drop=True)

    payload = df2.to_csv(index=False).encode("utf-8")
    return hashlib.md5(payload).hexdigest()

def read_sheet_as_df(ws) -> pd.DataFrame:
    """Read an openpyxl worksheet into a DataFrame using the first row as headers."""
    if ws.max_row < 1:
        return pd.DataFrame()
    headers = [cell.value for cell in ws[1]]
    if not any(h for h in headers):
        return pd.DataFrame()
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        rows.append(row)
    return pd.DataFrame(rows, columns=headers)


def show_job_changes(region_name: str, old_df: pd.DataFrame, new_df: pd.DataFrame):
    """
    Compare old and new DataFrames by project and print which jobs changed,
    were added, or were removed, along with the specific column-level diffs.
    """
    hour_cols = [c for c in new_df.columns if "Hours" in str(c) and not str(c).startswith("Estimated")]
    project_col = "project"

    result = {"added": [], "removed": [], "changed": 0, "decreased": [], "prev_total": 0}
    if old_df.empty or project_col not in old_df.columns:
        if not new_df.empty:
            print(f"  [New data] {len(new_df)} project(s) written for the first time.")
            result["added"] = list(new_df[project_col].astype(str))
        return result

    old_df = old_df.copy()
    new_df = new_df.copy()

    # Normalize hour columns to float for comparison
    for col in hour_cols:
        if col in old_df.columns:
            old_df[col] = pd.to_numeric(old_df[col], errors="coerce").fillna(0)
        if col in new_df.columns:
            new_df[col] = pd.to_numeric(new_df[col], errors="coerce").fillna(0)

    old_projects = set(old_df[project_col].dropna().astype(str))
    new_projects = set(new_df[project_col].dropna().astype(str))

    added   = new_projects - old_projects
    removed = old_projects - new_projects
    common  = old_projects & new_projects

    changed_jobs = []
    for proj in sorted(common):
        old_row = old_df[old_df[project_col].astype(str) == proj].iloc[0]
        new_row = new_df[new_df[project_col].astype(str) == proj].iloc[0]
        diffs = []
        for col in hour_cols:
            old_val = round(float(old_row[col]) if col in old_df.columns else 0.0)
            new_val = round(float(new_row[col]) if col in new_df.columns else 0.0)
            if old_val != new_val:
                diffs.append(f"{col}: {old_val} → {new_val}")
            if new_val < old_val:
                result["decreased"].append(f"{proj} {col.replace(' Hours', '')} {old_val} → {new_val}")
        if diffs:
            changed_jobs.append((proj, diffs))

    result.update(added=sorted(added), removed=sorted(removed), changed=len(changed_jobs),
                  prev_total=len(old_projects))
    print(f"\n  ── Job Change Report: {region_name} ──")
    if not added and not removed and not changed_jobs:
        print("  No job-level changes detected.")
        return result

    if added:
        print(f"  NEW jobs ({len(added)}):")
        for p in sorted(added):
            print(f"    + {p}")

    if removed:
        print(f"  REMOVED jobs ({len(removed)}):")
        for p in sorted(removed):
            print(f"    - {p}")

    if changed_jobs:
        print(f"  CHANGED jobs ({len(changed_jobs)}):")
        for proj, diffs in changed_jobs:
            print(f"    ~ {proj}")
            for d in diffs:
                print(f"        {d}")
    print()
    return result


def finalize_workbook_for_shuttle(path: str, visible: bool = False):
    """
    Opens and saves the destination workbook in Excel to force:
      - UsedRange normalization
      - Excel "finalization" so cloud integrations (Data Shuttle) see the change immediately
    """
    print("▶ Finalizing destination workbook for Data Shuttle …")
    app = xw.App(visible=visible, add_book=False)
    app.display_alerts = False
    app.screen_updating = False

    wb = None
    try:
        wb = app.books.open(path, update_links=False, read_only=False)

        # Optional: harmless even if there are no formulas
        try:
            app.api.CalculateFullRebuild()
        except Exception:
            pass

        wb.save()
        print("✅ Destination workbook finalized (Excel open/save/close).")
    finally:
        if wb is not None:
            wb.close()
        app.quit()


# =========================
# CORA PM EXPORTS (optional, user-selected)
# =========================

PROJECT_RE = re.compile(r"\b([A-Z]{2}\d{7,9}[A-Z]?)\b")
PM_HEADER_RE = re.compile(r"project\s*manager|^pm$|\bpm\b|manager", re.I)
PROMPT_TIMEOUT_SEC = 20


def onedrive_state(path: str) -> str:
    """OneDrive's own status for a file: 'synced', 'pending', 'error' or 'unknown'."""
    import win32com.client
    try:
        folder = win32com.client.Dispatch("Shell.Application").Namespace(os.path.dirname(path))
        code = folder.ParseName(os.path.basename(path)).ExtendedProperty("System.StorageProviderState")
    except Exception as e:
        print(f"• Could not read OneDrive status: {e}")
        return "unknown"
    # 1-3 = in sync, 4-6 and 10 = waiting or transferring, 7-8 = error or warning
    return {1: "synced", 2: "synced", 3: "synced", 4: "pending", 5: "pending", 6: "pending",
            10: "pending", 7: "error", 8: "error"}.get(code, "unknown")


def wait_for_onedrive(path: str, timeout: int) -> str:
    """Wait until OneDrive reports the file synced on three checks in a row, or the timeout passes."""
    t0, streak, state, last = time.time(), 0, "unknown", None
    while time.time() - t0 < timeout:
        time.sleep(5)  # also gives OneDrive time to notice a file that was just saved
        state = onedrive_state(path)
        if state != last:
            print(f"• OneDrive status after {time.time() - t0:.0f}s: {state}")
            last = state
        streak = streak + 1 if state == "synced" else 0
        if streak >= 3:
            return "synced"
    return "pending" if state == "synced" else state


def ensure_uploaded(path: str) -> bool:
    """Data Shuttle reads the online copy, so confirm the upload; nudge OneDrive once if it stalls."""
    state = wait_for_onedrive(path, SYNC_NUDGE_SEC)
    if state != "synced":
        # Windows has no "sync now" command; a new timestamp makes OneDrive re-check the file.
        say(f"      OneDrive hasn't uploaded it yet. Nudging it and watching for up to "
            f"{(SYNC_WAIT_SEC - SYNC_NUDGE_SEC) // 60} more minutes…")
        try:
            os.utime(path, None)
        except OSError as e:
            print(f"• Nudge failed: {e}")
        state = wait_for_onedrive(path, SYNC_WAIT_SEC - SYNC_NUDGE_SEC)
    if state == "synced":
        say("      done: uploaded to OneDrive")
        return True
    what = ("OneDrive's status for the upload file couldn't be read" if state == "unknown"
            else "The upload file is saved on this PC, but OneDrive has NOT uploaded it")
    issue(what,
          "Data Shuttle reads the online copy, so Smartsheet may get old data. Don't open the file in "
          "Excel until this clears, because Excel can replace it with the old online copy. Click the OneDrive cloud "
          "icon by the clock and look for a message about this file. If asked, keep the copy on this PC. "
          "If there's no message, pause and resume syncing.")
    return False


def ask_yes_no(question: str, timeout: int = PROMPT_TIMEOUT_SEC, default: bool = False) -> bool:
    """y/n console prompt that falls back to `default` after `timeout` seconds."""
    import msvcrt
    _console_print(f"{question} [y/N] (auto-{'yes' if default else 'no'} in {timeout}s): ", end="", flush=True)
    t0 = time.time()
    while time.time() - t0 < timeout:
        if msvcrt.kbhit():
            ch = msvcrt.getwch().lower()
            _console_print(ch)
            return ch == "y"
        time.sleep(0.1)
    _console_print("(no answer - skipping)")
    return default


def pick_cora_files() -> list:
    """Open a file picker in Downloads; returns the selected paths (may be empty)."""
    import os
    import tkinter as tk
    from tkinter import filedialog
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    paths = filedialog.askopenfilenames(
        title="Select the Cora PM exports (MW and NC) - Ctrl+click for both",
        initialdir=os.path.join(os.path.expanduser("~"), "Downloads"),
        filetypes=[("Excel / CSV", "*.xlsx *.xls *.csv"), ("All files", "*.*")],
    )
    root.destroy()
    return list(paths)


def read_cora_pm_export(path: str) -> dict:
    """
    Return {project: PM} from one Cora export. Finds the header row and columns automatically:
      - project column = the column whose cells most often contain a project number (e.g. PI11260162P)
      - PM column      = header that looks like 'Project Manager' / 'PM' / 'Manager'
    """
    if path.lower().endswith(".csv"):
        raw = pd.read_csv(path, header=None, dtype=str)
    else:
        raw = pd.read_excel(path, header=None, dtype=str)
    raw = raw.dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)

    # Header row: first row (within the top 25) that has a PM-like cell
    hdr_idx = next((i for i in range(min(25, len(raw)))
                    if any(isinstance(v, str) and PM_HEADER_RE.search(v.strip()) for v in raw.iloc[i])), None)
    if hdr_idx is None:
        raise ValueError(f"No 'Project Manager' column found. First rows:\n{raw.head(5).to_string()}")
    headers = [str(v).strip() if pd.notna(v) else "" for v in raw.iloc[hdr_idx]]
    data = raw.iloc[hdr_idx + 1:].reset_index(drop=True)
    data.columns = range(len(headers))

    pm_cands = [i for i, h in enumerate(headers) if PM_HEADER_RE.search(h)]
    exact = [i for i in pm_cands if re.search(r"project\s*manager", headers[i], re.I)]
    pm_i = (exact or pm_cands)[0]

    def proj_hits(i):
        return data[i].astype(str).str.upper().map(lambda v: bool(PROJECT_RE.search(v))).sum()
    proj_i = max((i for i in range(len(headers)) if i != pm_i), key=proj_hits)
    if proj_hits(proj_i) == 0:
        raise ValueError(f"No project-number column found. Headers: {headers}")

    out = {}
    for proj_val, pm_val in zip(data[proj_i], data[pm_i]):
        m = PROJECT_RE.search(str(proj_val).upper()) if pd.notna(proj_val) else None
        pm = format_person_name(pm_val)
        if m and pm:
            out[m.group(1)] = pm
    print(f"  • {path.split(chr(92))[-1]}: project col '{headers[proj_i]}', PM col '{headers[pm_i]}' "
          f"-> {len(out)} project(s) with a PM")
    return out


def get_cora_pm_updates() -> dict:
    """Optionally prompt for Cora exports. Never raises: PMs must not block hours."""
    try:
        if not ask_yes_no("Update Project Managers from Cora exports?"):
            return {}
        paths = pick_cora_files()
        if not paths:
            note("Cora: no files selected; PMs come from the saved list.")
            return {}
        updates = {}
        for p in paths:
            try:
                updates.update(read_cora_pm_export(p))
            except Exception as e:
                issue(f"Cora file skipped: {os.path.basename(p)}",
                      f"It couldn't be read as a PM export ({e}). Check it's the Projects export with "
                      f"'Project' and 'Project Manager' columns.")
        STATS["cora"] = len(updates)
        print(f"• Cora PM updates loaded: {len(updates)} project(s).")
        return updates
    except Exception as e:
        issue("Cora PM update failed", f"{e}. PMs came from the saved list; hours were not affected.")
        return {}

# =========================
# MAIN
# =========================

def main():
    # 1) Refresh master deterministically
    # visible=True since you're watching; flip to False later for hands-off
    # 0) Optional PM update from Cora (asked up front so you aren't waiting through the refresh)
    cora_pms = get_cora_pm_updates()

    say("\n[1/5] Refreshing Power BI data in Project Cost Analysis (can take a few minutes)…")
    refresh_master_workbook(MASTER_FILE, visible=True)
    say(f"      done: {STATS.get('rows_after', 0):,} rows")
    rb, ra = STATS.get("rows_before", 0), STATS.get("rows_after", 0)
    if rb and ra < rb * 0.9:
        issue(f"Power BI returned {rb - ra:,} fewer rows than last time ({rb:,} → {ra:,})",
              "A drop over 10% can mean a partial refresh or a filter change in the Engineering Metrics model.")

    # 2) Read refreshed raw data
    print("▶ Reading raw data …")
    df_raw = pd.read_excel(MASTER_FILE, sheet_name=RAW_SHEET, engine="openpyxl")
    df_raw.columns = df_raw.columns.str.strip()
    print(f"• Raw rows read from '{RAW_SHEET}': {len(df_raw)}")
    print(f"• Raw columns: {len(df_raw.columns)}")

    # Normalize discipline names (fix typo)
    discipline_col = "Details[*Task Description Grouped]"
    if discipline_col in df_raw.columns:
        df_raw[discipline_col] = df_raw[discipline_col].astype(str).str.strip().replace({
            "Progragmming": "Programming"
        })

    # Detect project column
    possible_project_cols = [
        "Details[project]", "Project", "Details[Project Name]",
        "Details[project name]", "Details[project_id]", "Details[Project]"
    ]
    project_col = next((c for c in possible_project_cols if c in df_raw.columns), None)
    if project_col is None:
        print("⚠️ Could not find a project column. Available columns are:")
        for c in df_raw.columns.tolist():
            print("  -", c)
        raise ValueError("Project column not found. Update 'possible_project_cols' to match your sheet.")
    else:
        print(f"• Using project column: {project_col}")
        print("• Sample project values:")
        print(df_raw[project_col].head(10).to_string(index=False))

    # Classify regions from 2-letter prefix
    df_raw["Details[region]"] = df_raw[project_col].apply(assign_region_from_prefix)

    # Diagnostics
    prefix_counts = df_raw[project_col].astype(str).str.slice(0, 2).str.upper().value_counts()
    print("• Prefix counts (first two letters):")
    print(prefix_counts.to_string())

    region_counts = df_raw["Details[region]"].value_counts(dropna=False)
    print("• Region classification counts:")
    print(region_counts.to_string())

    unknown_df = df_raw[df_raw["Details[region]"] == "Unknown"][[project_col]].copy()
    if not unknown_df.empty:
        unknown_path = "unknown_projects.csv"
        unknown_df.to_csv(unknown_path, index=False)
        print(f"⚠️ Saved {len(unknown_df)} 'Unknown' projects to {unknown_path} for inspection.")
        prefixes = sorted(set(unknown_df[project_col].astype(str).str[:2].str.upper()))
        issue(f"{unknown_df[project_col].nunique()} job(s) have an unrecognized prefix ({', '.join(prefixes)})",
              "They aren't in either regional sheet. If they belong to Midwest or North Central, "
              "the prefix needs adding to the script.")

    say("[2/5] Building regional hours and project managers…")

    # 3) Open destination workbook
    dest_wb = load_workbook(DEST_FILE)
    meta_ws = get_meta_sheet(dest_wb)
    last_run = str(get_meta_value(meta_ws, "last_run", ""))
    pm_cache = load_pm_cache(dest_wb)
    pm_aliases = load_pm_aliases()
    if cora_pms:
        pm_cache.update(cora_pms)  # Cora is the authority for PMs when provided
    summary = []

    for region_name, sheet_name in DEST_SHEETS.items():
        print(f"▶ Processing {region_name} …")
        df_region = df_raw[df_raw["Details[region]"] == region_name].copy()
        print(f"• {region_name} raw rows: {len(df_region)}")

        ws = dest_wb[sheet_name] if sheet_name in dest_wb.sheetnames else dest_wb.create_sheet(sheet_name)
        prev_df = read_sheet_as_df(ws)

        if df_region.empty:
            print(f"• No rows for {region_name}. Clearing sheet '{sheet_name}'.")
            if ws.max_row > 1:
                ws.delete_rows(2, ws.max_row - 1)

            # Record empty state fingerprint so it doesn't repeatedly "update"
            set_meta_value(meta_ws, f"{sheet_name}_fingerprint", "EMPTY")
            summary.append(f"{region_name}: 0 projects")
            issue(f"{region_name}: Power BI returned NO jobs", "Its sheet was cleared. This usually means a model or filter problem.")
            continue

        combined = build_combined(df_region)

        if "Details[project]" in combined.columns:
            combined.rename(columns={"Details[project]": "project"}, inplace=True)

        print(f"• {region_name} combined projects: {len(combined)}")

        combined = assign_project_managers(region_name, combined, prev_df, pm_cache, pm_aliases)

        fp = df_fingerprint(combined)
        key = f"{sheet_name}_fingerprint"
        prev_fp = get_meta_value(meta_ws, key, "")

        if prev_fp == fp:
            print(f"✓ {region_name}: unchanged (fingerprint match). Skipping update.")
            summary.append(f"{region_name}: unchanged")
            STATS[region_name] = {"jobs": len(combined), "changed": 0, "added": [], "removed": [],
                                  "decreased": [], "prev_total": len(combined)}
        else:
            ch = show_job_changes(region_name, prev_df, combined)
            ch["jobs"] = len(combined)
            STATS[region_name] = ch
            if ch["decreased"]:
                n = len(ch["decreased"])
                issue(f"{region_name}: hours went DOWN on {n} job(s): " + "; ".join(ch["decreased"][:4])
                      + (" …" if n > 4 else ""),
                      "Hours normally only go up. Likely a timecard correction or reallocation, "
                      "but worth a glance if the drop is large.")
            if ch["prev_total"] and len(ch["removed"]) > max(5, 0.05 * ch["prev_total"]):
                issue(f"{region_name}: {len(ch['removed'])} jobs dropped out of the data",
                      "More than usual. Jobs normally drop out only when closed. Check the Power BI filters.")
            update_table(ws, combined)
            set_meta_value(meta_ws, key, fp)
            print(f"⚠ Update detected for {region_name}: wrote {len(combined)} rows.")
            summary.append(f"{region_name}: updated ({len(combined)} rows)")

    pm_cache = {k: normalize_pm(v, pm_aliases) for k, v in pm_cache.items()}
    save_pm_cache(dest_wb, pm_cache)

    # Stamp last run time (in hidden meta sheet)
    set_meta_value(meta_ws, "last_run", time.strftime("%Y-%m-%d %H:%M:%S"))

    say("[3/5] Saving Regional Hours Upload to Smartsheet…")
    dest_wb.save(DEST_FILE)
    STATS["saved"] = True

    # Force Excel to "finalize" the saved workbook so Data Shuttle sees the update
    say("[4/5] Finalizing for Data Shuttle…")
    finalize_workbook_for_shuttle(DEST_FILE, visible=False)

    say("[5/5] Checking that OneDrive uploaded the file…")
    STATS["uploaded"] = ensure_uploaded(DEST_FILE)

    print("Summary:")
    for line in summary:
        print(" -", line)

    # Nothing changed anywhere and the last run was a while ago -> data may be stale (the original bug)
    any_change = any(STATS.get(r, {}).get("changed") or STATS.get(r, {}).get("added")
                     for r in DEST_SHEETS)
    if not any_change:
        try:
            hrs = (time.time() - time.mktime(time.strptime(last_run, "%Y-%m-%d %H:%M:%S"))) / 3600
        except Exception:
            hrs = 0
        if hrs >= 20:
            issue(f"No hours changed since the last run ({last_run})",
                  "If people logged time since then, the Engineering Metrics dataset may not have refreshed "
                  "in Power BI. Check its 'Refreshed' date.")
        else:
            note("No hours changed since the last run (normal when it was run recently).")

    print_final_summary()


def print_final_summary():
    line = "=" * 64
    say("")
    say(line)
    if ISSUES:
        say(f"⚠️  FINISHED. Data was updated, but {len(ISSUES)} thing(s) look odd:")
    else:
        say("✅  EVERYTHING LOOKS GOOD. Hours updated, uploaded and ready for Data Shuttle.")
    say(line)
    say(f"  Power BI data    {STATS.get('rows_after', 0):,} rows")
    for region in DEST_SHEETS:
        r = STATS.get(region)
        if r:
            say(f"  {region:<16} {r['jobs']:,} jobs: {r['changed']} changed, "
                f"{len(r['added'])} new, {len(r['removed'])} removed")
    if "cora" in STATS:
        say(f"  Project Managers updated from Cora ({STATS['cora']:,} jobs)")
    else:
        say("  Project Managers from the saved list (Cora not loaded this run)")
    if ISSUES:
        say("")
        for n, (what, why) in enumerate(ISSUES, 1):
            say(f"  {n}. {what}")
            say(f"     Why: {why}")
    if NOTES:
        say("")
        for what in NOTES:
            say(f"  ℹ️  {what}")
    say("")
    say(f"  Full details: {LOG_PATH}")


def show_popup(title: str, text: str, kind: str):
    """Windows message box on top of other windows. kind: 'ok', 'warn' or 'error'. Never raises."""
    import ctypes
    icon = {"ok": 0x40, "warn": 0x30, "error": 0x10}[kind]
    print(f"POPUP [{kind}] {title}: {text}")
    try:
        # 0x10000 = bring to front, 0x40000 = stay on top
        ctypes.windll.user32.MessageBoxW(None, text, title, icon | 0x10000 | 0x40000)
    except Exception as e:
        print(f"• Popup could not be shown: {e}")


def popup_content(error: Exception = None) -> tuple:
    """(title, text, kind) describing how the run ended."""
    now = time.strftime("%I:%M %p").lstrip("0")
    if error is not None:
        if STATS.get("saved"):
            head = "The hours were saved on this PC, but the run stopped before the upload was confirmed."
        else:
            head = "The upload file was NOT updated. Smartsheet keeps the previous data."
        return ("Hours update FAILED",
                f"{head}\n\nWhat happened: {str(error)[:300]}\n\nWhat to do: {explain_failure(error)}", "error")
    if not STATS.get("uploaded"):
        what, why = next(((w, y) for w, y in ISSUES if "OneDrive" in w), ("OneDrive sync not confirmed", ""))
        others = len(ISSUES) - 1
        extra = f"\n\n{others} other thing(s) to check are listed in the run window." if others > 0 else ""
        return "Hours saved, but NOT synced", f"{what}.\n\n{why}{extra}", "warn"
    done = f"Hours updated and synced to OneDrive at {now}."
    if ISSUES:
        return ("Hours updated and synced, with items to check",
                done + "\n\nWorth a look:\n" + "\n".join(f"- {w}" for w, _ in ISSUES), "warn")
    jobs = "\n".join(f"{r}: {STATS[r]['jobs']:,} jobs, {STATS[r]['changed']} changed, {len(STATS[r]['added'])} new"
                     for r in DEST_SHEETS if r in STATS)
    return "Hours updated and synced", f"{done}\n\n{jobs}", "ok"


def explain_failure(e: Exception) -> str:
    msg = str(e)
    if "Query refresh failed" in msg:
        return ("The Power BI refresh failed. If Excel showed a message about a column that 'cannot be "
                "found', the Engineering Metrics model changed and the query in Project Cost Analysis "
                "needs updating. If it was a sign-in prompt, sign in and run again.")
    if "Permission denied" in msg or "being used by another process" in msg:
        return "A file is open in Excel. Close Project Cost Analysis / Regional Hours Upload and run again."
    if "did not open" in msg or "did not finish" in msg:
        return "Excel took too long. Close all Excel windows and run again."
    return "Unexpected error. See the log file for details."


if __name__ == "__main__":
    start_log()
    say("AutoUpdateTime: Power BI hours → Regional Hours Upload to Smartsheet")
    run_error = None
    try:
        main()
    except Exception as e:
        run_error = e
        traceback.print_exc(file=_log_fh) if _log_fh else traceback.print_exc()
        line = "=" * 64
        say("")
        say(line)
        if STATS.get("saved"):
            say("❌  FAILED AT THE LAST STEP. The upload file was saved, but the Data Shuttle finalize step didn't finish.")
        else:
            say("❌  FAILED. The upload file was NOT updated (Smartsheet keeps the previous data).")
        say(line)
        say(f"  What happened: {e}")
        say(f"  What to do:    {explain_failure(e)}")
        say(f"  Full details:  {LOG_PATH}")
    finally:
        show_popup(*popup_content(run_error))
        if _log_fh:
            _log_fh.close()
        input("\nPress Enter to exit…")