
#!/usr/bin/env python3
# compare_voter_excels.py
import argparse
import glob
import os
import sys
import pandas as pd
import numpy as np

IMPORTANT_COLS = [
    "Serial Number", "Voter ID", "Name", "Relationship", "Relative Name",
    "House Number", "Age", "Gender", "File Name", "Source DPI"
]

# ---------- I/O helpers (folders -> files) ----------
def pick_excel_in_dir(folder: str, pattern: str | None = None) -> str:
    """
    Pick an Excel file from `folder`.
    - If `pattern` is provided, use it (glob pattern, e.g. *.xlsx or *ENG-11*.xlsx).
    - Otherwise, use *.xlsx.
    - If multiple matches: choose the MOST RECENT by modification time.
    """
    if not folder:
        raise RuntimeError("Folder path is empty.")
    if not os.path.isdir(folder):
        raise RuntimeError(f"Folder not found: {folder}")

    patt = pattern or "*.xlsx"
    matches = sorted(
        glob.glob(os.path.join(folder, patt)),
        key=lambda p: os.path.getmtime(p),
        reverse=True
    )
    if not matches:
        raise RuntimeError(f"No Excel files matched in '{folder}' with pattern '{patt}'")
    return matches[0]

# ---------- Original comparison logic ----------
def load_sheet(path, sheet="voter_details"):
    try:
        df = pd.read_excel(path, sheet_name=sheet, dtype=str)
    except Exception as e:
        raise RuntimeError(f"Failed to read '{sheet}' from {path}: {e}")
    # Normalize columns
    df.columns = [c.strip() for c in df.columns]
    # Ensure important columns exist
    for c in IMPORTANT_COLS:
        if c not in df.columns:
            df[c] = np.nan
    # Trim strings
    for c in df.columns:
        if df[c].dtype == object:
            df[c] = df[c].astype(str).str.strip()
    return df

def choose_key_columns(df_old, df_new):
    """
    Decide a stable key for matching rows between sheets.
    Priority:
      1) Voter ID if present in both and sufficiently non-empty
      2) Serial Number + File Name
      3) Serial Number only (last resort)
    """
    def usable_id(df, col):
        if col not in df.columns:
            return False
        non_empty = df[col].replace([None, "nan", "NaN"], "").astype(str).str.len() > 0
        ratio = non_empty.mean() if len(df) else 0.0
        return ratio >= 0.7

    if usable_id(df_old, "Voter ID") and usable_id(df_new, "Voter ID"):
        return ["Voter ID"]

    if "Serial Number" in df_old.columns and "Serial Number" in df_new.columns:
        if "File Name" in df_old.columns and "File Name" in df_new.columns:
            return ["File Name", "Serial Number"]
        return ["Serial Number"]
    return None  # fallback: row index

def diff_frames(old_df, new_df, key_cols):
    # Reduce to important columns + keys
    cols = list(dict.fromkeys((key_cols or []) + IMPORTANT_COLS))
    old_slim = old_df.reindex(columns=cols, fill_value=np.nan).copy()
    new_slim = new_df.reindex(columns=cols, fill_value=np.nan).copy()

    for c in cols:
        if old_slim[c].dtype == object:
            old_slim[c] = old_slim[c].astype(str).str.strip()
        if new_slim[c].dtype == object:
            new_slim[c] = new_slim[c].astype(str).str.strip()

    if key_cols:
        old_slim["_key"] = old_slim[key_cols].astype(str).agg(" | ".join, axis=1)
        new_slim["_key"] = new_slim[key_cols].astype(str).agg(" | ".join, axis=1)
    else:
        old_slim["_key"] = old_slim.index.astype(str)
        new_slim["_key"] = new_slim.index.astype(str)

    old_slim = old_slim.drop_duplicates("_key", keep="first")
    new_slim = new_slim.drop_duplicates("_key", keep="first")

    old_keys = set(old_slim["_key"])
    new_keys = set(new_slim["_key"])

    removed_keys = sorted(old_keys - new_keys)
    added_keys = sorted(new_keys - old_keys)
    common_keys = sorted(old_keys & new_keys)

    # Build change table
    changes = []
    for k in common_keys:
        row_old = old_slim.loc[old_slim["_key"] == k].iloc[0]
        row_new = new_slim.loc[new_slim["_key"] == k].iloc[0]
        row_delta = {"_key": k}
        changed_any = False
        for c in IMPORTANT_COLS:
            ov = ("" if pd.isna(row_old.get(c)) else str(row_old.get(c)))
            nv = ("" if pd.isna(row_new.get(c)) else str(row_new.get(c)))
            if ov != nv:
                changed_any = True
            row_delta[f"{c}__old"] = ov
            row_delta[f"{c}__new"] = nv
        if changed_any:
            changes.append(row_delta)

    changed_df = pd.DataFrame(changes)
    added_df = new_slim[new_slim["_key"].isin(added_keys)].copy()
    removed_df = old_slim[old_slim["_key"].isin(removed_keys)].copy()

    return changed_df, added_df, removed_df

# ---------- Main with OLD/NEW folders ----------
def main():
    """
    By default, compares the latest .xlsx in the 'OLD' and 'NEW' folders
    located next to this script. You can override via CLI flags.
    """
    # Defaults: folders named OLD and NEW next to this script
    script_dir = os.path.dirname(os.path.abspath(__file__))
    DEFAULT_OLD_DIR = os.path.join(script_dir, "OLD")
    DEFAULT_NEW_DIR = os.path.join(script_dir, "NEW")
    DEFAULT_OUT = os.path.join(script_dir, "voter_diff_report.xlsx")

    ap = argparse.ArgumentParser(description="Compare voter_details sheets between two Excel files (picked from OLD/NEW folders).")
    ap.add_argument("--old-dir", default=DEFAULT_OLD_DIR, help="Folder containing the OLD Excel (default: ./OLD)")
    ap.add_argument("--new-dir", default=DEFAULT_NEW_DIR, help="Folder containing the NEW Excel (default: ./NEW)")
    ap.add_argument("--pattern", default="*.xlsx", help="Glob pattern to pick file within each folder (default: *.xlsx)")
    ap.add_argument("--sheet", default="voter_details", help="Sheet name (default: voter_details)")
    ap.add_argument("--out", default=DEFAULT_OUT, help="Output Excel diff report path")
    # Optional: directly pass file paths to override folder selection
    ap.add_argument("--old-file", help="Explicit OLD Excel file path (overrides --old-dir/--pattern)")
    ap.add_argument("--new-file", help="Explicit NEW Excel file path (overrides --new-dir/--pattern)")
    args = ap.parse_args()

    # Resolve the two input files
    if args.old_file:
        old_file = args.old_file
    else:
        old_file = pick_excel_in_dir(args.old_dir, args.pattern)

    if args.new_file:
        new_file = args.new_file
    else:
        new_file = pick_excel_in_dir(args.new_dir, args.pattern)

    print(f"[INFO] OLD file: {old_file}")
    print(f"[INFO] NEW file: {new_file}")

    # Load, diff, write report
    old_df = load_sheet(old_file, sheet=args.sheet)
    new_df = load_sheet(new_file, sheet=args.sheet)

    key_cols = choose_key_columns(old_df, new_df)
    changed_df, added_df, removed_df = diff_frames(old_df, new_df, key_cols)

    summary = pd.DataFrame([{
        "key_columns": ", ".join(key_cols) if key_cols else "(row index)",
        "rows_old": len(old_df),
        "rows_new": len(new_df),
        "changed_rows": len(changed_df),
        "added_rows": len(added_df),
        "removed_rows": len(removed_df),
        "old_file": os.path.basename(old_file),
        "new_file": os.path.basename(new_file),
    }])

    out_path = args.out
    with pd.ExcelWriter(out_path, engine="openpyxl", mode="w") as w:
        summary.to_excel(w, sheet_name="summary", index=False)
        changed_df.to_excel(w, sheet_name="changed_rows", index=False)
        added_df.to_excel(w, sheet_name="added_rows", index=False)
        removed_df.to_excel(w, sheet_name="removed_rows", index=False)

    base = os.path.splitext(out_path)[0]
    changed_df.to_csv(base + "_changed.csv", index=False, encoding="utf-8")
    added_df.to_csv(base + "_added.csv", index=False, encoding="utf-8")
    removed_df.to_csv(base + "_removed.csv", index=False, encoding="utf-8")

    print(f"[INFO] Report written: {out_path}")
    print(f"[INFO] Key columns: {key_cols if key_cols else '(row index)'}")
    print(f"[INFO] Changed: {len(changed_df)}, Added: {len(added_df)}, Removed: {len(removed_df)}")

if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"[ERROR] {e}", file=sys.stderr)
        sys.exit(1)
