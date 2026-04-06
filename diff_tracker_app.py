# diff_tracker_app_v19_1.py
# Daily Excel Change Tracker
# v19.1 – thread-safe UI + fixed key detection null logic
#         + avoid fake "changed cells" from added/removed columns
#         + improved popup key matching
#         + OPTIONAL QA (fast): only on changed columns (and changed rows)

import os
import re
import json
import itertools
from datetime import datetime
from pathlib import Path
import threading

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter import font as tkfont

APP_TITLE = "Daily Excel Change Tracker"
CONFIG_FILE = Path.home() / ".diff_tracker_config.json"
HISTORY_DIR = Path.cwd() / "history"
HISTORY_DIR.mkdir(exist_ok=True)


# ---------- Utilities ----------

def sizeof_fmt(num: int) -> str:
    for unit in ["B", "KB", "MB", "GB", "TB"]:
        if num < 1024 or unit == "TB":
            return f"{num:.1f} {unit}"
        num /= 1024

def load_config():
    if CONFIG_FILE.exists():
        try:
            return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}

def save_config(cfg: dict):
    try:
        CONFIG_FILE.write_text(json.dumps(cfg, indent=2), encoding="utf-8")
    except Exception:
        pass


# ---------- Key Detection Logic ----------

ID_LIKE_PAT = re.compile(
    r"(?:^|[_\-\s])(id|nr|no|num|code|key|pk|uuid|employee|personal)[_\-\s]*?(?:id|nr|no|num|code|key)?$",
    re.I,
)

def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df

def score_id_like(colname: str) -> int:
    base = 0
    if ID_LIKE_PAT.search(colname):
        base += 5
    if len(colname) <= 14:
        base += 1
    return base

def detect_key(df_old: pd.DataFrame, df_new: pd.DataFrame,
               fast: bool = True, sample_limit: int = 5000):
    df_all = pd.concat([df_old, df_new], axis=0, ignore_index=True)

    if fast and len(df_all) > sample_limit:
        df = df_all.sample(sample_limit, random_state=0)
        sample_note = f" (fast mode, sample={len(df)} rows)"
    else:
        df = df_all
        sample_note = "" if not fast else f" (fast mode, full {len(df)} rows)"

    candidates = []
    best_two = None

    # Single-column scan
    for c in df.columns:
        nulls = df[c].isna().sum()
        nunique = df[c].nunique(dropna=True)
        total = len(df)
        unique_ratio = nunique / max(1, total - nulls)
        id_score = score_id_like(str(c))

        # Early stop (fast)
        if fast and nulls == 0 and nunique == total and id_score >= 5:
            reason = f"Fast mode early match: '{c}' looks like an ID and is unique on the sample{sample_note}."
            return [c], reason

        if nulls == 0 and nunique == total:
            candidates.append((10 + id_score, [c], f"Perfect unique, no nulls: {c}{sample_note}"))
        elif nulls == 0 and unique_ratio >= 0.995:
            candidates.append((7 + id_score, [c], f"Almost unique ({unique_ratio:.3f}), no nulls: {c}{sample_note}"))
        else:
            if id_score >= 5 and nulls == 0 and unique_ratio >= 0.95:
                candidates.append((5 + id_score, [c], f"ID-like and mostly unique: {c} ({unique_ratio:.3f}){sample_note}"))

    if candidates:
        candidates.sort(reverse=True, key=lambda x: x[0])
        return candidates[0][1], candidates[0][2]

    # Two-column scan (fallback) — FIXED null logic
    cols = list(df.columns)
    for a, b in itertools.combinations(cols, 2):
        pair_raw = df[[a, b]]
        nulls = pair_raw.isna().any(axis=1).sum()

        pair = pair_raw.astype(str)  # convert after nulls computed
        nunique = pair.dropna().drop_duplicates().shape[0]
        total = len(df) - nulls
        unique_ratio = nunique / max(1, total)
        score = 4 + score_id_like(a) + score_id_like(b) + (2 if unique_ratio > 0.995 else 0)

        if unique_ratio >= 0.995 and nulls == 0:
            s = (score, [a, b], f"Two-column unique: {a}+{b}{sample_note}")
            if best_two is None or s[0] > best_two[0]:
                best_two = s

    if best_two:
        return best_two[1], best_two[2]

    # Last fallback: most unique single column
    summary = []
    for c in df.columns:
        nulls = df[c].isna().sum()
        nunique = df[c].nunique(dropna=True)
        total = len(df) - nulls
        summary.append((nunique / max(1, total), c))
    summary.sort(reverse=True)
    return [summary[0][1]], f"Fallback to most unique column on analyzed rows: {summary[0][1]}{sample_note}"


# ---------- Comparison Logic ----------

FILL_YELLOW = PatternFill(start_color="FFF3B0", end_color="FFF3B0", fill_type="solid")
FILL_GREEN  = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
FILL_RED    = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
FILL_BLUE   = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")


def compare_frames(df_old, df_new, key_cols, report_removed=True, sparse_changed=True):
    """
    Full comparison: added, deleted, changed rows + column changes.

    v19 fix:
      - Changed cell detection compares ONLY columns present in BOTH files
        (prevents fake changes from added/removed columns).
    """
    df_old = normalize_columns(df_old)
    df_new = normalize_columns(df_new)

    for k in key_cols:
        if k not in df_old.columns or k not in df_new.columns:
            raise ValueError(f"Key '{k}' not present in both files.")

    old_cols = set(df_old.columns)
    new_cols = set(df_new.columns)
    added_cols = sorted(list(new_cols - old_cols), key=lambda x: str(x).lower())
    removed_cols = sorted(list(old_cols - new_cols), key=lambda x: str(x).lower())

    # Union columns for display/export (keys first)
    all_cols_union = sorted(list(old_cols | new_cols),
                            key=lambda x: (x not in key_cols, str(x).lower()))

    # Common columns for actual change detection
    common_cols = [c for c in all_cols_union if (c in old_cols and c in new_cols)]
    common_cols = key_cols + [c for c in common_cols if c not in key_cols]

    # Union indexed (for added/deleted rows)
    old_idxed_union = df_old.set_index(key_cols, drop=False).reindex(columns=all_cols_union)
    new_idxed_union = df_new.set_index(key_cols, drop=False).reindex(columns=all_cols_union)

    old_idx = old_idxed_union.index
    new_idx = new_idxed_union.index

    added_idx = new_idx.difference(old_idx)
    removed_idx = old_idx.difference(new_idx)
    common_idx = new_idx.intersection(old_idx)

    added_df = new_idxed_union.loc[added_idx] if len(added_idx) else pd.DataFrame(columns=all_cols_union)
    removed_df = old_idxed_union.loc[removed_idx] if len(removed_idx) else pd.DataFrame(columns=all_cols_union)

    # For change mask, compare only common columns
    old_common = old_idxed_union.loc[common_idx, common_cols]
    new_common = new_idxed_union.loc[common_idx, common_cols]

    old_common = old_common.sort_index()
    new_common = new_common.sort_index()
    old_common, new_common = old_common.align(new_common, join="inner", axis=None)

    if len(old_common) == 0:
        mask_changed = pd.DataFrame(False, index=old_common.index, columns=old_common.columns)
    else:
        mask_changed = (old_common != new_common) & ~(old_common.isna() & new_common.isna())

    changed_row_mask = mask_changed.any(axis=1)
    changed_pos = changed_row_mask.to_numpy().nonzero()[0]

    # Changed columns & counts (for UI and QA)
    changed_cols = mask_changed.columns[mask_changed.any(axis=0)].tolist()
    changed_counts = mask_changed.sum(axis=0).astype(int).to_dict()
    changed_keys = list(mask_changed.index[mask_changed.any(axis=1)])

    records = []

    # Added rows
    for _, row in added_df.iterrows():
        rec = row.to_dict()
        rec["__status__"] = "added"
        records.append(rec)

    # Removed rows
    if report_removed:
        for _, row in removed_df.iterrows():
            rec = row.to_dict()
            rec["__status__"] = "deleted"
            records.append(rec)

    # Changed rows
    for i in changed_pos:
        row_old_common = old_common.iloc[i]
        row_new_common = new_common.iloc[i]
        changed_cols_row = mask_changed.iloc[i]
        changed_cols_row = list(changed_cols_row[changed_cols_row].index)

        idx_key = old_common.index[i]
        row_new_union = new_idxed_union.loc[idx_key]

        if sparse_changed:
            rec = {k: row_new_union[k] for k in key_cols}
            for c in changed_cols_row:
                ov = row_old_common[c]
                nv = row_new_common[c]
                rec[c] = f"{ov} → {nv}"
        else:
            rec = row_new_union.to_dict()
            for c in changed_cols_row:
                ov = row_old_common[c]
                nv = row_new_common[c]
                rec[c] = f"{ov} → {nv}"

        rec["__status__"] = "changed"
        records.append(rec)

    # Ensure keys exist
    for rec in records:
        for k in key_cols:
            rec.setdefault(k, None)

    cols_union = []
    for rec in records:
        for c in rec.keys():
            if c not in cols_union:
                cols_union.append(c)
    if "__status__" in cols_union:
        cols_union.remove("__status__")
    cols_union = key_cols + [c for c in cols_union if c not in key_cols] + ["__status__"]

    changes_only_df = pd.DataFrame(records, columns=cols_union)

    meta = {
        "added_rows": len(added_idx),
        "removed_rows": len(removed_idx),
        "common_rows": len(old_common),
        "added_cols": added_cols,
        "removed_cols": removed_cols,
        "key_cols": key_cols,
        "changed_cols": changed_cols,
        "changed_counts": changed_counts,
        "changed_keys": changed_keys,   # MultiIndex tuples or scalars
    }
    return changes_only_df, meta, all_cols_union


def compare_added_only(df_old, df_new, key_cols):
    """
    Lightweight comparison that only finds:
      - added rows
      - added columns
    """
    df_old = normalize_columns(df_old)
    df_new = normalize_columns(df_new)

    for k in key_cols:
        if k not in df_old.columns or k not in df_new.columns:
            raise ValueError(f"Key '{k}' not present in both files.")

    old_cols = set(df_old.columns)
    new_cols = set(df_new.columns)
    added_cols = sorted(list(new_cols - old_cols), key=lambda x: str(x).lower())

    old_idxed = df_old.set_index(key_cols, drop=False)
    new_idxed = df_new.set_index(key_cols, drop=False)

    added_idx = new_idxed.index.difference(old_idxed.index)
    added_df = new_idxed.loc[added_idx] if len(added_idx) else pd.DataFrame(columns=df_new.columns)

    records = []
    for _, row in added_df.iterrows():
        rec = row.to_dict()
        rec["__status__"] = "added"
        records.append(rec)

    if records:
        cols_union = list(added_df.columns) + ["__status__"]
        changes_only_df = pd.DataFrame(records, columns=cols_union)
    else:
        changes_only_df = pd.DataFrame(columns=list(df_new.columns) + ["__status__"])

    meta = {
        "added_rows": len(added_idx),
        "removed_rows": 0,
        "common_rows": 0,
        "added_cols": added_cols,
        "removed_cols": [],
        "key_cols": key_cols,
        "changed_cols": [],
        "changed_counts": {},
        "changed_keys": [],
    }
    return changes_only_df, meta


# ---------- QA (fast) ----------

def _norm_key(x) -> str:
    """Normalize key values for matching (handles 1135 vs 1135.0, whitespace, nan)."""
    if pd.isna(x):
        return ""
    s = str(x).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s

def qa_fast_changed_only(df_old, df_new, key_cols, changed_keys, changed_cols,
                         sample_rows=2000):
    """
    Fast QA: analyze ONLY changed columns, and only rows involved in changes.
    If too many changed rows, sample to keep it fast.
    Returns list of insight dicts: {severity, column, check, detail}
    """
    insights = []

    if not changed_cols:
        return [{"severity": "info", "column": "", "check": "QA", "detail": "No changed columns detected. QA skipped."}]

    if not changed_keys:
        return [{"severity": "info", "column": "", "check": "QA", "detail": "No changed rows detected. QA skipped."}]

    old_idx = df_old.set_index(key_cols, drop=False)
    new_idx = df_new.set_index(key_cols, drop=False)

    # Keep only keys that exist (safety)
    common_keys = [k for k in changed_keys if (k in old_idx.index and k in new_idx.index)]
    if not common_keys:
        return [{"severity": "info", "column": "", "check": "QA", "detail": "Changed keys not found in both files. QA skipped."}]

    # Sample if huge
    sampled = False
    if len(common_keys) > sample_rows:
        common_keys = pd.Series(common_keys).sample(sample_rows, random_state=0).tolist()
        sampled = True

    # Slice only changed rows & changed cols
    old_slice = old_idx.loc[common_keys, changed_cols]
    new_slice = new_idx.loc[common_keys, changed_cols]

    # Helper: add insight
    def add(sev, col, check, detail):
        if sampled:
            detail = f"{detail} (sampled {len(common_keys)} rows)"
        insights.append({"severity": sev, "column": col, "check": check, "detail": detail})

    for col in changed_cols:
        s_old = old_slice[col]
        s_new = new_slice[col]

        # 1) Whitespace issues introduced in NEW
        try:
            new_as_str = s_new.astype(str)
            ws_count = (new_as_str != new_as_str.str.strip()).sum()
            if int(ws_count) > 0:
                ex = new_as_str[new_as_str != new_as_str.str.strip()].head(3).tolist()
                add("warning", col, "Whitespace", f"{int(ws_count)} values have leading/trailing spaces in NEW. Examples: {ex}")
        except Exception:
            pass

        # 2) Date issues (if column name looks date-ish)
        name = str(col).lower()
        if any(tok in name for tok in ["date", "datum", "start", "end", "from", "to", "tgl", "tanggal"]):
            parsed = pd.to_datetime(s_new, errors="coerce", dayfirst=True)
            invalid = parsed.isna() & s_new.notna()
            bad_count = int(invalid.sum())
            if bad_count > 0:
                examples = s_new[invalid].astype(str).head(3).tolist()
                add("warning", col, "Invalid dates", f"{bad_count} invalid date values in NEW. Examples: {examples}")

            # mixed format (very lightweight heuristic)
            try:
                ss = s_new.dropna().astype(str).head(400)
                patterns = set()
                for v in ss:
                    v = v.strip()
                    if re.match(r"^\d{4}-\d{2}-\d{2}$", v):
                        patterns.add("YYYY-MM-DD")
                    elif re.match(r"^\d{2}\.\d{2}\.\d{4}$", v):
                        patterns.add("DD.MM.YYYY")
                    elif re.match(r"^\d{2}/\d{2}/\d{4}$", v):
                        patterns.add("DD/MM/YYYY")
                    elif re.match(r"^\d{4}/\d{2}/\d{2}$", v):
                        patterns.add("YYYY/MM/DD")
                if len(patterns) >= 2:
                    add("warning", col, "Mixed date formats", f"Multiple date formats detected: {sorted(patterns)}")
            except Exception:
                pass

        # 3) Numeric parsing issues (comma/dot)
        # Only warn if a meaningful share fails numeric parse
        try:
            s_try = s_new.dropna().astype(str).str.strip()
            if len(s_try) > 0:
                as_num = pd.to_numeric(s_try.str.replace(",", ".", regex=False), errors="coerce")
                fail = as_num.isna()
                fail_count = int(fail.sum())
                if fail_count >= max(10, int(0.05 * len(s_try))):
                    examples = s_try[fail].head(3).tolist()
                    add("warning", col, "Numeric parsing", f"{fail_count} values failed numeric parsing. Examples: {examples}")
        except Exception:
            pass

        # 4) Type shift hint: NEW looks like text, OLD looks numeric/datetime (simple heuristic)
        try:
            old_nonnull = s_old.dropna().head(300)
            new_nonnull = s_new.dropna().head(300)
            if len(old_nonnull) >= 20 and len(new_nonnull) >= 20:
                old_num = pd.to_numeric(old_nonnull.astype(str).str.replace(",", ".", regex=False), errors="coerce").notna().mean()
                new_num = pd.to_numeric(new_nonnull.astype(str).str.replace(",", ".", regex=False), errors="coerce").notna().mean()
                if old_num > 0.85 and new_num < 0.40:
                    add("info", col, "Type shift", f"OLD looked mostly numeric ({old_num:.0%}), NEW looks less numeric ({new_num:.0%}). Possible formatting change.")
        except Exception:
            pass

    # Summary (top line)
    if insights:
        # Keep it tidy: max 100 lines
        insights = insights[:100]
    else:
        insights = [{"severity": "info", "column": "", "check": "QA", "detail": "No QA issues detected on changed columns."}]

    return insights


# ---------- Excel Export ----------

def export_excel(path, df_old, df_new, key_cols, include_removed=True):
    changes_only, meta, _ = compare_frames(
        df_old, df_new, key_cols, include_removed, sparse_changed=False
    )

    wb = Workbook()
    ws = wb.active
    ws.title = "Changes Only"

    headers = list(changes_only.columns)
    ws.append(headers)

    for j, c in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=j)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
        if c in meta["added_cols"]:
            cell.fill = FILL_BLUE

    for _, row in changes_only.iterrows():
        ws.append([row[h] for h in headers])

    status_col = headers.index("__status__") + 1
    for i in range(2, ws.max_row + 1):
        st = ws.cell(row=i, column=status_col).value
        if st == "added":
            for j in range(1, status_col):
                ws.cell(row=i, column=j).fill = FILL_GREEN
        elif st == "deleted":
            for j in range(1, status_col):
                ws.cell(row=i, column=j).fill = FILL_RED
        elif st == "changed":
            for j in range(1, status_col):
                val = ws.cell(row=i, column=j).value
                if isinstance(val, str) and "→" in val:
                    ws.cell(row=i, column=j).fill = FILL_YELLOW

    for j in range(1, ws.max_column + 1):
        mx = 10
        for i in range(1, ws.max_row + 1):
            v = ws.cell(row=i, column=j).value
            if v is not None:
                mx = max(mx, len(str(v)))
        ws.column_dimensions[ws.cell(row=1, column=j).column_letter].width = min(mx + 2, 60)

    wb.save(path)
    return meta


def export_excel_compact(path, preview_df: pd.DataFrame, meta: dict):
    wb = Workbook()
    ws = wb.active
    ws.title = "Changes"

    if preview_df is None or preview_df.empty:
        preview_df = pd.DataFrame(columns=["Status", "Column", "Old", "New"])

    headers = list(preview_df.columns)
    ws.append(headers)

    for j, c in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=j)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    for _, row in preview_df.iterrows():
        ws.append([row[h] for h in headers])

    if "Status" in headers:
        status_col = headers.index("Status") + 1
        for i in range(2, ws.max_row + 1):
            st = ws.cell(row=i, column=status_col).value
            fill = None
            if st == "added":
                fill = FILL_GREEN
            elif st == "deleted":
                fill = FILL_RED
            elif st == "changed":
                fill = FILL_YELLOW
            if fill:
                for j in range(1, ws.max_column + 1):
                    ws.cell(row=i, column=j).fill = fill

    for j in range(1, ws.max_column + 1):
        mx = 10
        for i in range(1, ws.max_row + 1):
            v = ws.cell(row=i, column=j).value
            if v is not None:
                mx = max(mx, len(str(v)))
        ws.column_dimensions[ws.cell(row=1, column=j).column_letter].width = min(mx + 2, 60)

    added_cols = meta.get("added_cols", []) if meta else []
    removed_cols = meta.get("removed_cols", []) if meta else []
    if added_cols or removed_cols:
        ws2 = wb.create_sheet("Column changes")
        ws2.append(["Change", "Column"])
        for c in added_cols:
            ws2.append(["New column", c])
        for c in removed_cols:
            ws2.append(["Removed column", c])
        for j in range(1, 3):
            cell = ws2.cell(row=1, column=j)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center")
        ws2.column_dimensions["A"].width = 20
        ws2.column_dimensions["B"].width = 40

    wb.save(path)


# ---------- GUI App (thread-safe workers) ----------

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1180x780")
        self.minsize(980, 660)

        self.df_old = None
        self.df_new = None
        self.key_cols = []
        self.meta = {}

        self.hide_unchanged = tk.BooleanVar(value=True)
        self.fast_key = tk.BooleanVar(value=True)
        self.run_qa = tk.BooleanVar(value=True)  # NEW checkbox

        self._last_changes_wide = None
        self._preview_df = None
        self._last_keys = []

        self._build_ui()
        self._load_cfg()

    # ---------- UI Layout ----------

    def _build_ui(self):
        top = ttk.Frame(self)
        top.pack(fill="x", padx=10, pady=10)

        self.btn_old = ttk.Button(top, text="Load OLD (Yesterday)…", command=self.load_old)
        self.btn_old.pack(side="left")
        self.path_old_var = tk.StringVar()
        ttk.Entry(top, textvariable=self.path_old_var, width=55).pack(side="left", padx=6)

        self.btn_new = ttk.Button(top, text="Load NEW (Today)…", command=self.load_new)
        self.btn_new.pack(side="left", padx=(20, 0))
        self.path_new_var = tk.StringVar()
        ttk.Entry(top, textvariable=self.path_new_var, width=55).pack(side="left", padx=6)

        keybar = ttk.Frame(self)
        keybar.pack(fill="x", padx=10)
        ttk.Label(keybar, text="Key:").pack(side="left")
        self.key_combo = ttk.Combobox(keybar, state="readonly", width=38, values=[])
        self.key_combo.pack(side="left", padx=6)

        ttk.Checkbutton(keybar, text="Fast key detection", variable=self.fast_key).pack(side="left")
        self.btn_detect = ttk.Button(keybar, text="Detect Key", command=self.detect_key_ui)
        self.btn_detect.pack(side="left", padx=(6, 0))

        self.btn_compare = ttk.Button(keybar, text="Compare (full)", command=self.run_compare)
        self.btn_compare.pack(side="left", padx=(8, 0))
        self.btn_compare_added = ttk.Button(keybar, text="Compare (added only)", command=self.run_compare_added_only)
        self.btn_compare_added.pack(side="left", padx=(4, 0))

        ttk.Checkbutton(
            keybar,
            text="Hide unchanged columns",
            variable=self.hide_unchanged,
            command=self.refresh_view_if_possible,
        ).pack(side="left", padx=(18, 0))

        ttk.Checkbutton(
            keybar,
            text="Run QA (fast)",
            variable=self.run_qa,
        ).pack(side="left", padx=(10, 0))

        self.btn_export_xlsx = ttk.Button(keybar, text="Export Excel (wide)…", command=self.export_excel_ui)
        self.btn_export_xlsx.pack(side="left", padx=(18, 0))
        self.btn_export_xlsx_compact = ttk.Button(keybar, text="Export Excel (compact)…", command=self.export_excel_compact_ui)
        self.btn_export_xlsx_compact.pack(side="left", padx=4)
        self.btn_export_csv = ttk.Button(keybar, text="Export CSV…", command=self.export_csv_ui)
        self.btn_export_csv.pack(side="left", padx=6)
        self.btn_baseline = ttk.Button(keybar, text="Set 'NEW' as next baseline", command=self.set_baseline)
        self.btn_baseline.pack(side="left", padx=(18, 0))

        info = ttk.Frame(self)
        info.pack(fill="x", padx=10, pady=(6, 0))
        self.info_old = tk.StringVar(value="OLD: –")
        self.info_new = tk.StringVar(value="NEW: –")
        ttk.Label(info, textvariable=self.info_old, anchor="w").pack(side="left", fill="x", expand=True)
        ttk.Label(info, textvariable=self.info_new, anchor="e").pack(side="right", fill="x", expand=True)

        prog = ttk.Frame(self)
        prog.pack(fill="x", padx=10, pady=(2, 0))
        self.progress_var = tk.StringVar(value="")
        ttk.Label(prog, textvariable=self.progress_var).pack(side="left")
        self.progressbar = ttk.Progressbar(prog, mode="indeterminate", length=200)
        self.progressbar.pack(side="left", padx=10)
        self.progressbar.pack_forget()

        legend = ttk.Frame(self)
        legend.pack(fill="x", padx=10, pady=(4, 0))
        ttk.Label(legend, text="Legend:  ").pack(side="left")
        for text, bg in [
            ("Changed cell", "#FFF3B0"),
            ("New row", "#C6EFCE"),
            ("Deleted row", "#FFC7CE"),
            ("New column (header)", "#BDD7EE"),
        ]:
            l = tk.Label(legend, text=text, bg=bg, relief="groove", bd=1)
            l.pack(side="left", padx=4, ipady=2, ipadx=6)

        # Split area: results (left) + QA (right)
        main = ttk.PanedWindow(self, orient="horizontal")
        main.pack(fill="both", expand=True, padx=10, pady=10)

        left = ttk.Frame(main)
        right = ttk.Frame(main)
        main.add(left, weight=3)
        main.add(right, weight=2)

        # Results tree
        self.tree = ttk.Treeview(left, columns=(), show="headings")
        self.tree.pack(side="left", fill="both", expand=True)

        vsb = ttk.Scrollbar(left, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(left, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")

        style = ttk.Style(self)
        style.configure("Treeview", rowheight=22)
        style.map("Treeview",
                  background=[("selected", "#FFD966")],
                  foreground=[("selected", "black")])

        base_font = tkfont.nametofont("TkDefaultFont")
        self.bold_font = base_font.copy()
        self.bold_font.configure(weight="bold")
        self.tree.tag_configure("selected_row", font=self.bold_font)
        self.tree.tag_configure("added", background="#C6EFCE")
        self.tree.tag_configure("deleted", background="#FFC7CE")
        self.tree.tag_configure("changed", background="#FFF9D7")

        self.tree.bind("<<TreeviewSelect>>", self.on_row_select)
        self.tree.bind("<Double-1>", self.on_row_double_click)
        self.tree.bind("<Button-1>", self.on_tree_click, add="+")

        # QA panel
        qa_frame = ttk.LabelFrame(right, text="QA Insights (fast)")
        qa_frame.pack(fill="both", expand=True)

        self.qa_text = tk.Text(qa_frame, height=10, wrap="word")
        self.qa_text.pack(side="left", fill="both", expand=True)
        qa_vsb = ttk.Scrollbar(qa_frame, orient="vertical", command=self.qa_text.yview)
        qa_vsb.pack(side="right", fill="y")
        self.qa_text.configure(yscrollcommand=qa_vsb.set)
        self._set_qa_text("QA is optional. Enable 'Run QA (fast)' then Compare.\n")

        sb = ttk.Frame(self)
        sb.pack(fill="x", padx=10, pady=(0, 10))
        self.status_var = tk.StringVar(value="Load two files to begin.")
        ttk.Label(sb, textvariable=self.status_var, anchor="w").pack(side="left", fill="x", expand=True)

    def _set_qa_text(self, text: str):
        self.qa_text.configure(state="normal")
        self.qa_text.delete("1.0", "end")
        self.qa_text.insert("1.0", text)
        self.qa_text.configure(state="disabled")

    # ---------- Thread-safe worker infra ----------

    def busy_start(self, text: str):
        self.progress_var.set(text)
        self.progressbar.pack()
        self.progressbar.start(10)
        self.set_controls_state("disabled")
        self.update_idletasks()

    def busy_end(self):
        self.progressbar.stop()
        self.progressbar.pack_forget()
        self.set_controls_state("normal")
        self.progress_var.set("")
        self.update_idletasks()

    def run_worker(self, busy_text: str, work_fn, on_done, on_error=None):
        self.busy_start(busy_text)

        def runner():
            try:
                result = work_fn()
                self.after(0, lambda: self._worker_done(on_done, result))
            except Exception as e:
                self.after(0, lambda: self._worker_error(on_error, e))

        threading.Thread(target=runner, daemon=True).start()

    def _worker_done(self, on_done, result):
        self.busy_end()
        if on_done:
            on_done(result)

    def _worker_error(self, on_error, exc: Exception):
        self.busy_end()
        if on_error:
            on_error(exc)
        else:
            messagebox.showerror("Error", str(exc))

    # ---------- Helpers ----------

    def set_controls_state(self, state: str):
        for w in [
            self.btn_old, self.btn_new, self.btn_detect,
            self.btn_compare, self.btn_compare_added,
            self.btn_export_xlsx, self.btn_export_xlsx_compact,
            self.btn_export_csv, self.btn_baseline,
            self.key_combo,
        ]:
            try:
                w.configure(state=state)
            except Exception:
                pass

    def _load_cfg(self):
        cfg = load_config()
        self.path_old_var.set(cfg.get("path_old", ""))
        self.path_new_var.set(cfg.get("path_new", ""))

    def _save_paths(self):
        cfg = load_config()
        cfg["path_old"] = self.path_old_var.get()
        cfg["path_new"] = self.path_new_var.get()
        save_config(cfg)

    def _read_any(self, path):
        if path.lower().endswith(".csv"):
            df = pd.read_csv(path)
        else:
            df = pd.read_excel(path)
        return normalize_columns(df)

    def _selected_keys(self):
        val = self.key_combo.get().strip()
        if not val:
            return self.key_cols or []
        return [v.strip() for v in val.split(";") if v.strip()]

    def _effective_keys(self):
        return self._selected_keys() or self._last_keys or self.key_cols or []

    def _check_key_uniqueness(self, key_cols):
        dup_old = self.df_old.duplicated(subset=key_cols).sum()
        dup_new = self.df_new.duplicated(subset=key_cols).sum()
        if dup_old > 0 or dup_new > 0:
            msg_lines = [
                "The selected key columns are not perfectly unique.",
                "",
                f"Key columns: {', '.join(key_cols)}",
                f"- OLD has {dup_old} duplicated key rows.",
                f"- NEW has {dup_new} duplicated key rows.",
                "",
                "You can still compare, but results may be harder to interpret.",
                "",
                "Do you want to continue with this key anyway?"
            ]
            return messagebox.askyesno("Key not unique", "\n".join(msg_lines))
        return True

    # ---------- UI Actions ----------

    def load_old(self):
        path = filedialog.askopenfilename(
            title="Select OLD Excel",
            filetypes=[("Excel/CSV", "*.xlsx;*.xls;*.xlsm;*.csv"), ("All files", "*.*")]
        )
        if not path:
            return

        def work():
            return self._read_any(path)

        def done(df):
            self.df_old = df
            self.path_old_var.set(path)
            fsize = sizeof_fmt(os.path.getsize(path)) if os.path.exists(path) else "–"
            self.info_old.set(f"OLD: {os.path.basename(path)} | {df.shape[0]} rows, {df.shape[1]} cols | {fsize}")
            self.status_var.set(f"Loaded OLD file: {os.path.basename(path)}")
            self._save_paths()

        self.run_worker("Loading OLD…", work, done)

    def load_new(self):
        path = filedialog.askopenfilename(
            title="Select NEW Excel",
            filetypes=[("Excel/CSV", "*.xlsx;*.xls;*.xlsm;*.csv"), ("All files", "*.*")]
        )
        if not path:
            return

        def work():
            return self._read_any(path)

        def done(df):
            self.df_new = df
            self.path_new_var.set(path)
            fsize = sizeof_fmt(os.path.getsize(path)) if os.path.exists(path) else "–"
            self.info_new.set(f"NEW: {os.path.basename(path)} | {df.shape[0]} rows, {df.shape[1]} cols | {fsize}")
            self.status_var.set(f"Loaded NEW file: {os.path.basename(path)}")
            self._save_paths()

        self.run_worker("Loading NEW…", work, done)

    def detect_key_ui(self):
        if self.df_old is None or self.df_new is None:
            messagebox.showwarning("Load files", "Please load both OLD and NEW files first.")
            return

        fast = self.fast_key.get()
        mode_txt = "fast (sampled)" if fast else "full"

        def work():
            return detect_key(self.df_old, self.df_new, fast=fast)

        def done(result):
            key_cols, reason = result
            self.key_cols = key_cols
            cols = list(self.df_new.columns)
            options = ["; ".join(key_cols)] + cols
            self.key_combo["values"] = options
            self.key_combo.set("; ".join(key_cols))
            self.status_var.set(f"Detected key ({mode_txt}): {self.key_cols} — {reason}")

        self.run_worker(f"Detecting key – {mode_txt}…", work, done)

    def run_compare(self):
        if self.df_old is None or self.df_new is None:
            messagebox.showwarning("Load files", "Please load both OLD and NEW files first.")
            return

        key_cols = self._effective_keys()
        if not key_cols:
            messagebox.showwarning("Key missing", "Please click Detect Key first (or select a key).")
            return

        if not self._check_key_uniqueness(key_cols):
            self.status_var.set("Compare cancelled – please choose a more unique key.")
            return

        qa_enabled = bool(self.run_qa.get())

        def work():
            changes_wide, meta, _ = compare_frames(
                self.df_old, self.df_new, key_cols, report_removed=True, sparse_changed=True
            )

            qa_insights = []
            if qa_enabled:
                qa_insights = qa_fast_changed_only(
                    self.df_old, self.df_new, key_cols,
                    meta.get("changed_keys", []),
                    meta.get("changed_cols", []),
                    sample_rows=2000
                )
            return changes_wide, meta, qa_insights

        def done(result):
            changes_wide, meta, qa_insights = result
            self.meta = meta
            self._last_changes_wide = changes_wide
            self._last_keys = key_cols
            self._rebuild_preview_df()
            self._fill_tree(self._preview_df)

            # History snapshot
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            hist_path = HISTORY_DIR / f"changes_{ts}.csv"
            changes_wide.to_csv(hist_path, index=False)

            # QA display
            if qa_enabled:
                text = []
                text.append(f"QA Fast Mode (changed columns only)\n")
                text.append(f"- Changed columns: {len(meta.get('changed_cols', []))}")
                text.append(f"- Changed rows: {len(meta.get('changed_keys', []))}\n")
                for ins in qa_insights[:100]:
                    sev = ins.get("severity", "info").upper()
                    col = ins.get("column", "")
                    chk = ins.get("check", "")
                    det = ins.get("detail", "")
                    prefix = "⚠" if sev == "WARNING" else "ℹ"
                    head = f"{prefix} [{sev}]"
                    if col:
                        head += f" {col}"
                    if chk:
                        head += f" — {chk}"
                    text.append(f"{head}\n    {det}\n")
                self._set_qa_text("\n".join(text))
            else:
                self._set_qa_text("QA is OFF. Enable 'Run QA (fast)' to generate insights.\n")

            self.status_var.set(
                f"Compared (full). Added rows: {meta['added_rows']} | "
                f"Deleted rows: {meta['removed_rows']} | "
                f"Changed cols: {len(meta.get('changed_cols', []))} | "
                f"New cols: {len(meta['added_cols'])} | Removed cols: {len(meta['removed_cols'])}. "
                f"History: {hist_path.name}"
            )

        self.run_worker("Comparing…", work, done)

    def run_compare_added_only(self):
        if self.df_old is None or self.df_new is None:
            messagebox.showwarning("Load files", "Please load both OLD and NEW files first.")
            return

        key_cols = self._effective_keys()
        if not key_cols:
            messagebox.showwarning("Key missing", "Please click Detect Key first (or select a key).")
            return

        if not self._check_key_uniqueness(key_cols):
            self.status_var.set("Compare (added only) cancelled – key not unique.")
            return

        def work():
            return compare_added_only(self.df_old, self.df_new, key_cols)

        def done(result):
            changes_wide, meta = result
            self.meta = meta
            self._last_changes_wide = changes_wide
            self._last_keys = key_cols
            self._rebuild_preview_df()
            self._fill_tree(self._preview_df)

            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            hist_path = HISTORY_DIR / f"changes_added_{ts}.csv"
            changes_wide.to_csv(hist_path, index=False)

            self._set_qa_text("QA insights are designed for full compare.\n(Added-only mode does not compute cell-level diffs.)\n")

            self.status_var.set(
                f"Compared (added only). Added rows: {meta['added_rows']} | "
                f"New cols: {len(meta['added_cols'])}. "
                f"History: {hist_path.name}"
            )

        self.run_worker("Comparing (added only)…", work, done)

    # ---------- Preview build ----------

    def _rebuild_preview_df(self):
        if self._last_changes_wide is None:
            self._preview_df = pd.DataFrame()
            return

        df = self._last_changes_wide
        key_cols = self._last_keys
        status_col = "__status__"
        data_cols = [c for c in df.columns if c not in key_cols and c != status_col]
        max_summary_cols = 5

        records = []

        for _, row in df.iterrows():
            status = row[status_col]
            key_vals = {k: row.get(k) for k in key_cols}

            if status == "changed":
                for c in data_cols:
                    val = row.get(c)
                    if pd.isna(val):
                        continue
                    s = str(val)
                    if "→" not in s:
                        continue
                    old, new = s.split("→", 1)
                    records.append({
                        **key_vals,
                        "Status": "changed",
                        "Column": c,
                        "Old": old.strip(),
                        "New": new.strip()
                    })

            elif status in ("added", "deleted"):
                cols_to_use = data_cols[:max_summary_cols] if self.hide_unchanged.get() else data_cols
                parts = []
                for c in cols_to_use:
                    v = row.get(c)
                    if pd.isna(v) or v is None:
                        continue
                    parts.append(f"{c}={v}")
                summary = "; ".join(parts) if parts else "(no values)"

                if status == "added":
                    records.append({**key_vals, "Status": "added", "Column": "(row)", "Old": "", "New": summary})
                else:
                    records.append({**key_vals, "Status": "deleted", "Column": "(row)", "Old": summary, "New": ""})

        preview = pd.DataFrame(records) if records else pd.DataFrame(columns=key_cols + ["Status", "Column", "Old", "New"])
        cols_order = key_cols + ["Status", "Column", "Old", "New"]
        for c in cols_order:
            if c not in preview.columns:
                preview[c] = ""
        self._preview_df = preview[cols_order]

    def refresh_view_if_possible(self):
        if self._last_changes_wide is not None:
            self._rebuild_preview_df()
            self._fill_tree(self._preview_df)

    def _fill_tree(self, df: pd.DataFrame):
        self.tree.delete(*self.tree.get_children())
        if df is None or df.empty:
            self.tree["columns"] = []
            return

        cols = list(df.columns)
        self.tree["columns"] = cols
        for c in cols:
            self.tree.heading(c, text=c)
            width = min(
                max(120, int(8.5 * min(48, df[c].astype(str).map(len).max() if not df.empty else 12))),
                520,
            )
            self.tree.column(c, width=width, stretch=True)

        for _, row in df.iterrows():
            status = row["Status"]
            values = [row[c] for c in cols]
            self.tree.insert("", "end", values=values, tags=(status,))

    # ---------- Selection & context ----------

    def on_row_select(self, event):
        for iid in self.tree.get_children():
            tags = list(self.tree.item(iid, "tags"))
            if "selected_row" in tags:
                tags.remove("selected_row")
                self.tree.item(iid, tags=tags)

        for iid in self.tree.selection():
            tags = list(self.tree.item(iid, "tags"))
            if "selected_row" not in tags:
                tags.append("selected_row")
            self.tree.item(iid, tags=tags)

    def on_tree_click(self, event):
        rowid = self.tree.identify_row(event.y)
        if not rowid:
            self.tree.selection_remove(self.tree.selection())
            for iid in self.tree.get_children():
                tags = list(self.tree.item(iid, "tags"))
                if "selected_row" in tags:
                    tags.remove("selected_row")
                    self.tree.item(iid, tags=tags)

    def on_row_double_click(self, event):
        iid = self.tree.focus()
        if not iid:
            return
        cols = self.tree["columns"]
        vals = self.tree.item(iid, "values")
        if not cols or not vals:
            return

        row_dict = dict(zip(cols, vals))
        key_cols = self._last_keys or self._effective_keys()
        if not key_cols:
            return

        key_vals = {k: row_dict.get(k) for k in key_cols}
        self.show_context_popup(key_vals)

    def show_context_popup(self, key_vals: dict):
        if self.df_old is None or self.df_new is None:
            return

        def filter_df(df: pd.DataFrame) -> pd.DataFrame:
            if df is None or df.empty:
                return df.iloc[0:0]
            mask = pd.Series(True, index=df.index)
            for k, v in key_vals.items():
                if k not in df.columns:
                    mask &= False
                    continue
                col = df[k].map(_norm_key)
                target = _norm_key(v)
                mask &= (col == target)
            return df[mask]

        rows_old = filter_df(self.df_old)
        rows_new = filter_df(self.df_new)

        changed_cols = []
        if len(rows_old) == 1 and len(rows_new) == 1:
            r_old = rows_old.iloc[0]
            r_new = rows_new.iloc[0]
            common_cols = [c for c in rows_old.columns if c in rows_new.columns]
            for c in common_cols:
                if str(r_old[c]) != str(r_new[c]):
                    changed_cols.append(c)

        win = tk.Toplevel(self)
        key_str = ", ".join(f"{k}={v}" for k, v in key_vals.items())
        win.title(f"Context for {key_str}")
        win.geometry("1000x500")

        nb = ttk.Notebook(win)
        nb.pack(fill="both", expand=True)

        trees = {"old": None, "new": None}
        all_cols_ref = {"cols": []}

        def make_table(tab_parent, df, label_text, bg_color, key):
            outer = ttk.Frame(tab_parent)
            outer.pack(fill="both", expand=True)

            hdr = tk.Label(outer, text=f"{label_text} rows ({len(df)} row(s))", bg=bg_color, anchor="w")
            hdr.pack(fill="x")

            frame = ttk.Frame(outer)
            frame.pack(fill="both", expand=True)

            if df is None or df.empty:
                ttk.Label(frame, text=f"No rows found for {label_text}.").grid(row=0, column=0, padx=10, pady=10, sticky="w")
                return

            df_show = df.copy()
            if changed_cols:
                for c in changed_cols:
                    if c in df_show.columns:
                        df_show[c] = df_show[c].apply(lambda v: f"★ {v}" if pd.notna(v) and v != "" else v)

            cols = list(df_show.columns)
            tree = ttk.Treeview(frame, columns=cols, show="headings")
            tree.grid(row=0, column=0, sticky="nsew")

            vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
            vsb.grid(row=0, column=1, sticky="ns")

            hsb = ttk.Scrollbar(outer, orient="horizontal", command=tree.xview)
            hsb.pack(side="bottom", fill="x")

            tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

            frame.rowconfigure(0, weight=1)
            frame.columnconfigure(0, weight=1)

            for c in cols:
                header_text = f"{c} ★" if c in changed_cols else c
                tree.heading(c, text=header_text)
                max_len_val = df_show[c].astype(str).map(len).max()
                header_len = len(str(header_text))
                max_len = max(max_len_val, header_len) + 2
                width = min(max(120, int(max_len * 7)), 360)
                tree.column(c, width=width, stretch=True)

            for _, r in df_show.iterrows():
                tree.insert("", "end", values=[r[c] for c in cols])

            trees[key] = tree
            if not all_cols_ref["cols"]:
                all_cols_ref["cols"] = cols

        tab_old = ttk.Frame(nb)
        tab_new = ttk.Frame(nb)
        nb.add(tab_old, text=f"OLD ({len(rows_old)})")
        nb.add(tab_new, text=f"NEW ({len(rows_new)})")

        make_table(tab_old, rows_old, "OLD", "#FFECEC", "old")
        make_table(tab_new, rows_new, "NEW", "#ECFFEC", "new")

        nav = ttk.Frame(win)
        nav.pack(fill="x", padx=6, pady=4)

        nav_label = ttk.Label(nav, text="")
        nav_label.pack(side="left", padx=6)

        btn_prev = ttk.Button(nav, text="Prev", width=8)
        btn_next = ttk.Button(nav, text="Next", width=8)
        btn_next.pack(side="right", padx=4)
        btn_prev.pack(side="right", padx=4)

        all_cols = all_cols_ref["cols"]
        change_positions = [all_cols.index(c) for c in changed_cols if c in all_cols]
        current_idx = {"i": 0}

        def update_nav_label():
            if not change_positions:
                nav_label.config(text="No changed columns to navigate.")
                btn_prev.state(["disabled"])
                btn_next.state(["disabled"])
                return
            i = current_idx["i"]
            colname = all_cols[change_positions[i]]
            nav_label.config(text=f"Change {i+1} / {len(change_positions)}: {colname}")
            btn_prev.state(["!disabled"])
            btn_next.state(["!disabled"])

        def goto_current():
            if not change_positions or not all_cols:
                return
            i = current_idx["i"]
            col_index = change_positions[i]
            max_index = max(len(all_cols) - 1, 1)
            frac = col_index / max_index
            for key in ("old", "new"):
                t = trees.get(key)
                if t is not None:
                    try:
                        t.xview_moveto(frac)
                    except Exception:
                        pass

        def on_prev():
            if not change_positions:
                return
            current_idx["i"] = (current_idx["i"] - 1) % len(change_positions)
            update_nav_label()
            goto_current()

        def on_next():
            if not change_positions:
                return
            current_idx["i"] = (current_idx["i"] + 1) % len(change_positions)
            update_nav_label()
            goto_current()

        btn_prev.configure(command=on_prev)
        btn_next.configure(command=on_next)
        update_nav_label()
        goto_current()

    # ---------- Export & baseline ----------

    def export_excel_ui(self):
        if self.df_old is None or self.df_new is None:
            messagebox.showwarning("Nothing to export", "Load OLD and NEW first.")
            return

        key_cols = self._effective_keys()
        if not key_cols:
            messagebox.showwarning("Key missing", "Please Detect Key first (or select a key).")
            return

        path = filedialog.asksaveasfilename(
            title="Save Excel (wide)",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            initialfile=f"changes_wide_{datetime.now().strftime('%Y-%m-%d')}.xlsx",
        )
        if not path:
            return

        def work():
            return export_excel(path, self.df_old, self.df_new, key_cols, include_removed=True)

        def done(meta):
            messagebox.showinfo(
                "Exported",
                f"Excel saved:\n{path}\n\nNew columns: {meta['added_cols']}\nRemoved columns: {meta['removed_cols']}",
            )

        self.run_worker("Exporting Excel (wide)…", work, done)

    def export_excel_compact_ui(self):
        if self._preview_df is None or self._preview_df.empty:
            messagebox.showwarning("Nothing to export", "Run a comparison first.")
            return

        path = filedialog.asksaveasfilename(
            title="Save Excel (compact)",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            initialfile=f"changes_compact_{datetime.now().strftime('%Y-%m-%d')}.xlsx",
        )
        if not path:
            return

        def work():
            export_excel_compact(path, self._preview_df, self.meta)
            return True

        def done(_):
            messagebox.showinfo("Exported", f"Compact Excel saved:\n{path}")

        self.run_worker("Exporting Excel (compact)…", work, done)

    def export_csv_ui(self):
        if not len(self.tree.get_children()):
            messagebox.showwarning("Nothing to export", "Run a comparison first.")
            return

        cols = self.tree["columns"]
        data = []
        for iid in self.tree.get_children():
            vals = self.tree.item(iid, "values")
            tag = self.tree.item(iid, "tags")[0] if self.tree.item(iid, "tags") else ""
            rec = dict(zip(cols, vals))
            rec["Status"] = tag
            data.append(rec)

        df = pd.DataFrame(data)
        path = filedialog.asksaveasfilename(
            title="Save CSV (preview)",
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv")],
            initialfile=f"changes_preview_{datetime.now().strftime('%Y-%m-%d')}.csv",
        )
        if not path:
            return

        def work():
            df.to_csv(path, index=False)
            return True

        def done(_):
            messagebox.showinfo("Exported", f"CSV saved:\n{path}")

        self.run_worker("Exporting CSV…", work, done)

    def set_baseline(self):
        if self.df_new is None:
            messagebox.showwarning("Load NEW", "Please load the NEW file first.")
            return
        cfg = load_config()
        cfg["baseline_copy_path"] = str(HISTORY_DIR / f"baseline_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
        self.df_new.to_excel(cfg["baseline_copy_path"], index=False)
        save_config(cfg)
        messagebox.showinfo("Baseline saved", f"Saved current NEW as baseline:\n{cfg['baseline_copy_path']}")


if __name__ == "__main__":
    App().mainloop()
