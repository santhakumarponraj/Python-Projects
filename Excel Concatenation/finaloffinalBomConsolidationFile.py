import os
import pandas as pd
import json
from datetime import datetime
 
# ─────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────
CONFIG_FILE = os.path.join(os.getcwd(), fr"bomConsolidation.json")
 # CONFIG_FILE = os.path.join(os.getcwd(), fr"Babitha\bomConsolidation.json")

 
# ─────────────────────────────────────────────
# INIT: Load or build JSON config
# ─────────────────────────────────────────────
def load_config() -> dict:
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, "r") as f:
            return json.load(f)
 
    config = {}
    config["columnsName"] = input("Enter one unique column name to identify header row: ").strip()
 
    while True:
        choice = input("Enter 1 to remove duplicates, 0 to skip: ").strip()
        if choice == "1":
            cols = input("Enter columns to deduplicate (comma-separated): ")
            config["removeDuplicate"] = [c.strip() for c in cols.split(",")]
            break
        elif choice == "0":
            config["removeDuplicate"] = []
            break
        else:
            print("Invalid input. Please enter 1 or 0.")
 
    return config
 
 
# ─────────────────────────────────────────────
# READ: Excel / CSV file into raw DataFrame
# ─────────────────────────────────────────────
def read_file(folder: str, filename: str) -> pd.DataFrame:
    path = os.path.join(folder, filename)
    try:
        if filename.lower().endswith(".xlsx"):
            df = pd.read_excel(path, header=None, engine="openpyxl")
            return df
        elif filename.lower().endswith(".xls"):
            df = pd.read_excel(path, header=None, engine="xlrd")
            # df['fileName'] = filename
            return df
        elif filename.lower().endswith(".csv"):
            df = pd.read_csv(path, header=None)
            # df['fileName'] = filename
            return df
        else:
            return pd.DataFrame()
    except Exception as e:
        print(f"  [ERROR] Could not read '{filename}': {e}")
        return pd.DataFrame()
 
 
# ─────────────────────────────────────────────
# FIND: Row index that contains the target column name
# ─────────────────────────────────────────────
def find_header_row(df: pd.DataFrame, target: str) -> int | None:
    # Normalise every cell: lowercase + strip spaces for comparison
    df_norm = df.apply(
        lambda col: col.map(lambda v: str(v).replace(" ", "").lower() if pd.notna(v) else v)
    )
    matches = df_norm[df_norm.isin([target]).any(axis=1)].index
    return int(matches[0]) if len(matches) > 0 else None
 
 
# ─────────────────────────────────────────────
# PARSE: Slice DataFrame so header row becomes columns
# ─────────────────────────────────────────────
def extract_table(df: pd.DataFrame, header_row: int) -> pd.DataFrame:
    header = df.iloc[header_row]
 
    # ── FIX: deduplicate column names to avoid InvalidIndexError on concat ──
    seen = {}
    new_cols = []
    for col in header:
        if pd.isna(col):
            col = f"_unnamed_{len(new_cols)}"
        col = str(col).strip()
        if col in seen:
            seen[col] += 1
            col = f"{col}_{seen[col]}"
        else:
            seen[col] = 0
        new_cols.append(col)
 
    df = df.iloc[header_row + 1:].reset_index(drop=True)
    df.columns = new_cols
 
    # Drop fully-unnamed columns (were NaN in header)
    df = df.loc[:, ~df.columns.str.startswith("_unnamed_")]
 
    return df
 
 
# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────
def main():
    config = load_config()
    folder_in  = input("Enter Input  BOM folder path : ").strip()
    folder_out = input("Enter Output BOM folder path : ").strip()
 
    target_key   = str(config["columnsName"]).replace(" ", "").lower()
    dedup_cols   = config.get("removeDuplicate", [])
 
    column_map   = {}   # filename → column list  (for error report)
    master_col   = None # normalised column set from first valid file
    frames       = []
    error_flag   = False
 
    for filename in os.listdir(folder_in):
        print(f"\n==== {filename} Processing ... ====")
 
        df_raw = read_file(folder_in, filename)

        if df_raw.empty:
            column_map[filename] = f"{filename} — could not open"
            error_flag = True
            continue
        

        header_row = find_header_row(df_raw, target_key)

        if header_row is None:
            print(f"  [WARN] Column '{config['columnsName']}' not found in '{filename}'")
            column_map[filename] = f"'{config['columnsName']}' — column not found"
            error_flag = True
            continue
 
        df = extract_table(df_raw, header_row)
        column_map[filename] = df.columns.tolist() + ['fileName']
 
        # Column consistency check against first file
        norm = set(df.columns.str.replace(" ", "").str.lower())
        if master_col is None:
            master_col = norm
        else:
            missing = master_col.difference(norm)
            if missing:
                print(f"  [WARN] Columns missing vs master: {missing}")
                error_flag = True
        
        df['fileName'] = filename

        frames.append(df)
 
    # ── OUTPUT ──────────────────────────────────────────────────────────────
    ts = datetime.now().strftime("%Y-%m-%d %H-%M-%S")
 
    if error_flag:
        err_df = pd.DataFrame({k: pd.Series(v) for k, v in column_map.items()})
        out_path = os.path.join(folder_out, f"Error Consolidation {ts}.xlsx")
        err_df.to_excel(out_path, sheet_name="Error Data", index=False)
        print(f"\n[DONE] Error report saved → {out_path}")
 
    else:
        master_df = pd.concat(frames, ignore_index=True)
        out_path  = os.path.join(folder_out, f"Consolidation {ts}.xlsx")
 
        with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
            master_df.to_excel(writer, sheet_name="Data", index=False)
 
            if dedup_cols:
                dedup_df = master_df.drop_duplicates(subset=dedup_cols, keep="first")
                dedup_df.to_excel(writer, sheet_name="Removed Duplicate Data", index=False)
 
        print(f"\n[DONE] Consolidation saved → {out_path}")
 
    print("\n========== Completed ==========")
 
 
if __name__ == "__main__":
    main()