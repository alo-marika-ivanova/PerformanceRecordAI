import os
import pandas as pd
from unidecode import unidecode

# ---------- Configuration / inputs ----------
relevant_workers = ["Holotík", "Pomahačová", "Třísková", "Horová", "Janpinit", "Troson", "Kumdang", "Bungtong",
                    "Mirvald", "Norsungnoen", "Yaemsrualdee", "Moukazi", "Kolářová"]
output_cols = ['id', 'sarze', 'priorita', 'id_material', 'odeslano', 'datum_vydeje']

performance_file = r"performance_record.xlsx"  # file to read (sheet per worker)

# Example inputs (the real df_pruvodky_polozky and df_pruvodky should be provided)
# df_pruvodky_polozky = pd.read_csv(...) or created earlier
# df_pruvodky = pd.read_csv(...) or created earlier


# ---------- helper utilities ----------

def normalize_column_names(columns):
    new_columns = []
    for col_name in columns:
        new_col = unidecode(col_name).lower()
        new_col = new_col.replace(" ", "_")
        new_col = new_col.replace(".", "_")
        new_columns.append(new_col)
    return new_columns
def is_missing(val):
    """Return True for None/NaN/empty-string (ignoring whitespace)."""
    return pd.isna(val) or (isinstance(val, str) and val.strip() == "")

def ensure_columns(df, cols):
    """Return df that contains all cols (adding missing ones filled with pd.NA)."""
    for c in cols:
        if c not in df.columns:
            df[c] = pd.NA
    return df[cols]  # return in exact order


# ---------- my_union implementation ----------
def my_union(df_orig: pd.DataFrame, df_new: pd.DataFrame) -> pd.DataFrame:
    """
    Merge df_new rows into df_orig based on the key (sarze, id_material).
    Rules:
      - If (sarze, id_material) not in df_orig -> append full row (only output_cols kept)
      - If present, update missing (None/NaN/'') values in df_orig with values from df_new
      - Keep existing non-empty values in df_orig
    Returns updated df_orig (a new DataFrame object).
    """
    # Work on copies
    df_orig = ensure_columns(df_orig.copy(), output_cols).reset_index(drop=True)
    df_new = ensure_columns(df_new.copy(), output_cols).reset_index(drop=True)

    # For convenience, convert keys to tuple series (handle NaN consistently)
    def key_tuple(row):
        return (None if is_missing(row.get('sarze')) else row.get('sarze'),
                None if is_missing(row.get('id_material')) else row.get('id_material'))

    # Build index mapping from (sarze, id_material) -> index in df_orig
    orig_key_to_idx = {}
    for i, r in df_orig.iterrows():
        orig_key_to_idx[key_tuple(r)] = i

    # Iterate new rows
    rows_to_append = []
    for _, new_row in df_new.iterrows():
        k = key_tuple(new_row)
        if k not in orig_key_to_idx:
            # append row (preserve values as-is)
            rows_to_append.append(new_row.to_dict())
        else:
            idx = orig_key_to_idx[k]
            # Update missing fields in orig with non-missing from new_row
            for col in output_cols:
                orig_val = df_orig.at[idx, col]
                new_val = new_row[col]
                if is_missing(orig_val) and not is_missing(new_val):
                    df_orig.at[idx, col] = new_val

    if rows_to_append:
        df_append = pd.DataFrame(rows_to_append)
        df_orig = pd.concat([df_orig, df_append], ignore_index=True)

    # Keep only output_cols and return
    return ensure_columns(df_orig, output_cols)


# ---------- main logic ----------
def build_existing_performance_dict(relevant_workers, performance_file):
    """
    If performance_file exists, read it as dict of DataFrames (sheet_name=None).
    Keep only sheets matching relevant_workers (case-insensitive match).
    For any worker missing in the file, create an empty dataframe with output_cols.
    """
    existing = {}
    if os.path.exists(performance_file):
        # read all sheets
        try:
            all_sheets = pd.read_excel(performance_file, sheet_name=None, engine='openpyxl')
        except Exception:
            # fallback without explicit engine if openpyxl not available
            all_sheets = pd.read_excel(performance_file, sheet_name=None)

        # Normalize sheet names for matching (lowercase stripped)
        sheets_norm = {name.strip().lower(): (name, df) for name, df in all_sheets.items()}

        for w in relevant_workers:
            key = w.strip().lower()
            if key in sheets_norm:
                original_name, df_sheet = sheets_norm[key]
                existing[w] = ensure_columns(df_sheet.copy(), output_cols)
            else:
                # create empty DF with columns
                existing[w] = pd.DataFrame(columns=output_cols)
    else:
        # file doesn't exist -> create empty dataframes for each worker
        for w in relevant_workers:
            existing[w] = pd.DataFrame(columns=output_cols)

    return existing


def create_new_performance(df_pruvodky_polozky: pd.DataFrame,
                           df_pruvodky: pd.DataFrame,
                           relevant_workers,
                           performance_file) -> dict:
    """
    Implements main pseudocode and returns new_performance_dict (updated per-worker DataFrames).
    """
    # Prepare existing dict
    existing_performance_dict = build_existing_performance_dict(relevant_workers, performance_file)

    # Left join df_pruvodky_polozky (left) with df_pruvodky (right) on rid_pruvodky=rid
    # We'll keep all columns needed: rid_pruvodky -> 'id', sarze (if present), id_material, odelsano, datum_vydeje,
    # and 'Pracovnik', 'posledni_pracoviste' and other helper cols from df_pruvodky as needed.
    # First create a copy to avoid mutating input
    left = df_pruvodky_polozky.copy()
    right = df_pruvodky.copy()

    # Rename left's rid_pruvodky to 'id' to match output column name (keep original name too if needed)
    # But we'll keep a column 'id' for output
    if 'rid_pruvodky' not in left.columns:
        raise KeyError("df_pruvodky_polozky must contain column 'rid_pruvodky'")
    if 'rid' not in right.columns:
        raise KeyError("df_pruvodky must contain column 'rid'")

    # Perform left join
    df_ppp = left.merge(right, how='left', left_on='rid_pruvodky', right_on='rid', suffixes=('', '_right'))

    # Now keep only rows where Pracovnik is in relevant_workers (case-insensitive)
    if 'Pracovnik' not in df_ppp.columns and 'pracovnik' not in df_ppp.columns:
        raise KeyError("Joined dataframe must contain 'Pracovnik' (or 'pracovnik') column")

    # normalize column name to 'Pracovnik' for logic
    if 'pracovnik' in df_ppp.columns and 'Pracovnik' not in df_ppp.columns:
        df_ppp = df_ppp.rename(columns={'pracovnik': 'Pracovnik'})

    #df_ppp['Pracovnik_clean'] = df_ppp['Pracovnik'].astype(str).str.strip()
    workers_lower = {w.strip().lower() for w in relevant_workers}
    df_ppp['Pracovnik'] = df_ppp['Pracovnik'].replace(
        ["nan", "None", "NONE", "NaN", ""],
        pd.NA
    )
    mask_workers1 = df_ppp['Pracovnik'].str.lower().isin(workers_lower)
    mask_workers2 = (df_ppp['pracovnik_right'].str.lower().isin(workers_lower)) & (df_ppp['Pracovnik'].isna())
    df_ppp = df_ppp[mask_workers1 | mask_workers2].copy()
    # only relevant rows with operations
    df_ppp = df_ppp[df_ppp["druh"] == "K"]
    if df_ppp.empty:
        # nothing to do
        return {w: existing_performance_dict[w].copy() for w in relevant_workers}

    # Ensure important columns exist in df_ppp: id_material, posledni_pracoviste, odeslano, datum_vydeje, sarze
    # (if sarze not present, we will create it empty later)
    if 'id_material' not in df_ppp.columns:
        raise KeyError("Joined dataframe must contain 'id_material' column")
    if 'posledni_pracoviste' not in df_ppp.columns:
        # if posledni_pracoviste comes from df_pruvodky, maybe it's named differently — user should fix accordingly.
        # For safety, create as NaN and warn
        df_ppp['posledni_pracoviste'] = pd.NA

    if 'odeslano' not in df_ppp.columns:
        df_ppp['odeslano'] = pd.NA
    if 'datum_vydeje' not in df_ppp.columns:
        df_ppp['datum_vydeje'] = pd.NA
    if 'sarze' not in df_ppp.columns:
        # maybe variants 'šarže' etc; keep simple: create empty sarze
        df_ppp['sarze'] = pd.NA

    # Now change datum_odeslani to None except where posledni_pracoviste == id_material
    # We treat missing values carefully; use equality with casting to str for stable comparison if needed.
    # If both are missing then keep None.
    def keep_odeslani(row):
        try:
            if is_missing(row['posledni_pracoviste']) or is_missing(row['id_material']):
                return pd.NA
            # direct comparison (works for numeric or string)
            return row['odeslano'] if row['posledni_pracoviste'] == row['id_material'] else pd.NA
        except Exception:
            return pd.NA


    def add_possibly_pracovnik(row):
        if is_missing(row["Pracovnik"]) and (not is_missing(row['odeslano'])):
            return row["pracovnik_right"]
        return row["Pracovnik"]


    df_ppp['odeslano'] = df_ppp.apply(keep_odeslani, axis=1)
    df_ppp['Pracovnik'] = df_ppp.apply(add_possibly_pracovnik, axis=1)
    df_ppp["datum_vydeje"] = df_ppp["datum_vydeje"].replace("00.00.0000", pd.NA)

    # Prepare groupby by Pracovnik_clean
    groups = df_ppp.groupby('Pracovnik')

    # Build new_performance_dict
    new_performance_dict = {}

    for worker_name, grp in groups:
        # create a sheet-like df for this worker with the requested output columns
        out_df = pd.DataFrame({
            'id': grp['id'].astype(object),
            'sarze': grp['sarze'].astype(object),
            'priorita': grp['priorita'].astype(object),
            'id_material': grp['id_material'].astype(object),
            'odeslano': grp['odeslano'],
            'datum_vydeje': grp['datum_vydeje'],
        })[output_cols]

        # get existing df for this worker (if absent in dict, create empty)
        # worker keys in existing_performance_dict are the original relevant_workers strings,
        # so we attempt to match by case-insensitive worker_name.
        matched_key = None
        for k in existing_performance_dict.keys():
            if k.strip().lower() == worker_name.strip().lower():
                matched_key = k
                break
        if matched_key is None:
            # create on the fly
            existing_df = pd.DataFrame(columns=output_cols)
            existing_performance_dict[worker_name] = existing_df
            matched_key = worker_name

        df_orig = existing_performance_dict[matched_key]
        updated = my_union(df_orig, out_df)
        new_performance_dict[matched_key] = updated

    # For workers that had no rows in df_ppp, keep the original unchanged
    for w in relevant_workers:
        if w not in new_performance_dict:
            new_performance_dict[w] = existing_performance_dict[w].copy()

    return new_performance_dict


K2 = r"\\10.0.132.133\data\99_AI"
shared_drive_path = rf"{K2}\Vyroba\ProductionScheduling"
K2_OUT_vyroba = rf"{K2}\K2 OUT\Vyroba"
df_pruvodky = pd.read_csv(rf"{K2_OUT_vyroba}\PruvodkyA.csv", encoding='cp1250',
                               sep="\t")  # self.schedule_path = rf"Y:\GrpAI\ProductionScheduling\data\schedule_for_k2.csv"
df_pruvodky.columns = normalize_column_names(df_pruvodky.columns.values)
df_pruvodky_polozky = pd.read_csv(rf"{K2_OUT_vyroba}\Pruvodky polozkyA.csv",
                                       # self.schedule_path_xlsx = r"Y:\GrpAI\ProductionScheduling\data\schedule_for_k2.xlsx"
                                       encoding='cp1250', sep="\t")
df_pruvodky_polozky.columns = normalize_column_names(df_pruvodky_polozky.columns.values)
df_pruvodky_polozky.drop(columns=["sarze"], inplace=True)



new_dict = create_new_performance(df_pruvodky_polozky, df_pruvodky, relevant_workers, performance_file)
#write back to Excel:
with pd.ExcelWriter("performance_record.xlsx", engine="openpyxl") as writer:
    for worker, df in new_dict.items():
        sheet = worker[:31]  # Excel sheet name limit
        df.to_excel(writer, sheet_name=sheet, index=False)

