import pandas as pd
import os
from tkinter import Tk, filedialog

# ---------- Helpers ----------
def ask_file(prompt):  # ---- Defining the prompt for the user to select excel files required ----
    print(prompt)
    fname = filedialog.askopenfilename(title=prompt, filetypes=[("Excel files", "*.xlsx *.xls")])
    if not fname:
        raise SystemExit("No file selected. Exiting.")
    return fname

def find_col(df, candidates):   # ---- Finds the first matching column from candidates ----
    cols_lower = {c.lower(): c for c in df.columns}
    for cand in candidates:
        cand_lower = cand.lower()
        if cand_lower in cols_lower:
            return cols_lower[cand_lower]
    return None

def clean_series_for_key(s):   # ---- Cleans a pandas Series for use as a lookup key ----
    s2 = s.astype(str).str.strip()
    s2 = s2.replace({"": pd.NA, "nan": pd.NA, "null": pd.NA, "na": pd.NA, "n/a": pd.NA}, regex=False)
    return s2.str.upper()

def clean_name_series(s):   # ---- Cleans a pandas Series for name-based lookup ----
    s2 = s.astype(str).str.strip()
    s2 = s2.replace({"": pd.NA, "nan": pd.NA, "null": pd.NA, "na": pd.NA, "n/a": pd.NA}, regex=False)
    return s2.str.lower()

def build_lookup_by_key(df, key_col, desired_cols):   # ---- Builds a lookup dictionary from a dataframe based on a key column ----
    tmp = df.dropna(subset=[key_col])
    tmp = tmp.drop_duplicates(subset=[key_col], keep="first")
    lookup = {}
    for _, row in tmp.iterrows():
        k = row[key_col]
        lookup[k] = {c: row[c] if c in row.index else pd.NA for c in desired_cols}
    return lookup


# ---------- Main ----------
def main():
    Tk().withdraw()

    user_file = ask_file("Select the file containing your INCHIKEYs (user data):")   # ---- User file selection ----
    hmdb_file = ask_file("Select the HMDB database file (headers on second row):")   # ---- HMDB file selection ----
    chebi_file = ask_file("Select the ChEBI database file:")   # ---- ChEBI file selection ----
    common_file = ask_file("Select the Common metabolites database file:")   # ---- Common metabolites between ChEBI and HMDB ----
    gnps_file = ask_file("Select the GNPS database file:")   # ---- GNPS file selection ----

    user_df = pd.read_excel(user_file)   # ---- Reading user file ----

    if "INCHIKEY" not in user_df.columns:
        raise SystemExit("User file must have header 'INCHIKEY'")   # ---- Checking for INCHIKEY column and if none returns error ----

    result_df = user_df.copy()

    # Added columns
    added_cols = ["HMDB_ID", "KEGG_ID", "Kingdom", "Super Class", "Class", "Sub Class", "Annotation Comment"]
    for c in added_cols:
        if c not in result_df.columns:
            result_df[c] = pd.NA

    result_df["INCHIKEY"] = clean_series_for_key(result_df["INCHIKEY"])

    # Tracking sources for the final comment: will explain if value was found using INCHIKEY or name and what database
    source_hmdb = {}
    source_kegg = {}
    source_class = {}

    # ---------- Using HMDB excel ----------
    hmdb_df = pd.read_excel(hmdb_file, header=1)
    hmdb_key_col = find_col(hmdb_df, ["Inchikey", "InChIKey", "INCHIKEY"])
    hmdb_hmdbid_col = find_col(hmdb_df, ["HMDB_ID", "HMDB ID", "hmdb_id", "HMDBID"])
    hmdb_kegg_col = find_col(hmdb_df, ["KEGG_ID", "KEGG ID", "KEGGID"])
    kingdom_col = find_col(hmdb_df, ["Kingdom", "kingdom"])
    super_col = find_col(hmdb_df, ["Super Class", "SuperClass", "superclass", "Super Class "])
    class_col = find_col(hmdb_df, ["Class", "class"])
    sub_class_col = find_col(hmdb_df, ["Sub Class", "SubClass", "subclass", "Sub Class "])

    hmdb_desired = [c for c in [hmdb_hmdbid_col, hmdb_kegg_col, kingdom_col, super_col, class_col, sub_class_col] if c]

    if hmdb_key_col:
        hmdb_df["_KEY_NORMALIZED"] = clean_series_for_key(hmdb_df[hmdb_key_col])
        lookup_hmdb = build_lookup_by_key(hmdb_df, "_KEY_NORMALIZED", hmdb_desired)
        for i in result_df.index:
            key = result_df.at[i, "INCHIKEY"]
            if pd.isna(key):
                continue
            if key in lookup_hmdb:
                rowvals = lookup_hmdb[key]
                if hmdb_hmdbid_col:
                    result_df.at[i, "HMDB_ID"] = rowvals.get(hmdb_hmdbid_col, pd.NA)
                    source_hmdb[i] = "INCHIKEY from HMDB"
                if hmdb_kegg_col:
                    result_df.at[i, "KEGG_ID"] = rowvals.get(hmdb_kegg_col, pd.NA)
                    source_kegg[i] = "INCHIKEY from HMDB"
                for c, tag in zip(["Kingdom", "Super Class", "Class", "Sub Class"],
                                  [kingdom_col, super_col, class_col, sub_class_col]):
                    if tag:
                        result_df.at[i, c] = rowvals.get(tag, pd.NA)
                        source_class[i] = "INCHIKEY from HMDB"

    # ---------- Using ChEBI excel ----------
    chebi_df = pd.read_excel(chebi_file)
    chebi_key_col = find_col(chebi_df, ["InChIKey", "Inchikey", "INCHIKEY"])
    chebi_kegg_col = find_col(chebi_df, ["KEGG_ID", "KEGG ID", "KEGGID", "KEGG"])
    if chebi_key_col:
        chebi_df["_KEY_NORMALIZED"] = clean_series_for_key(chebi_df[chebi_key_col])
        cols_chebi = [c for c in [chebi_kegg_col] if c]
        lookup_chebi = build_lookup_by_key(chebi_df, "_KEY_NORMALIZED", cols_chebi) if cols_chebi else {}
        for i in result_df.index:
            key = result_df.at[i, "INCHIKEY"]
            if pd.isna(key) or key not in lookup_chebi:
                continue
            rowvals = lookup_chebi[key]
            if chebi_kegg_col:
                val = rowvals.get(chebi_kegg_col, pd.NA)
                if not pd.isna(val):
                    result_df.at[i, "KEGG_ID"] = val
                    source_kegg[i] = "INCHIKEY from ChEBI"

    # ---------- Using Common Database excel ----------
    common_df = pd.read_excel(common_file)
    common_key_col = find_col(common_df, ["Inchikey", "InChIKey", "INCHIKEY"])
    common_hmdbid_col = find_col(common_df, ["HMDB_ID", "HMDB ID", "HMDBID"])
    common_kegg_col = find_col(common_df, ["KEGG_ID", "KEGG ID", "KEGGID"])
    common_kingdom_col = find_col(common_df, ["Kingdom", "kingdom"])
    common_super_col = find_col(common_df, ["Super Class", "SuperClass", "superclass"])
    common_class_col = find_col(common_df, ["Class", "class"])
    common_sub_col = find_col(common_df, ["Sub Class", "SubClass", "subclass"])
    if common_key_col:
        common_df["_KEY_NORMALIZED"] = clean_series_for_key(common_df[common_key_col])
        common_desired = [c for c in [common_hmdbid_col, common_kegg_col, common_kingdom_col,
                                      common_super_col, common_class_col, common_sub_col] if c]
        lookup_common = build_lookup_by_key(common_df, "_KEY_NORMALIZED", common_desired)
        for i in result_df.index:
            key = result_df.at[i, "INCHIKEY"]
            if pd.isna(key) or key not in lookup_common:
                continue
            rowvals = lookup_common[key]
            if pd.isna(result_df.at[i, "HMDB_ID"]) and common_hmdbid_col:
                result_df.at[i, "HMDB_ID"] = rowvals.get(common_hmdbid_col, pd.NA)
                source_hmdb[i] = "INCHIKEY from Common Database"
            if pd.isna(result_df.at[i, "KEGG_ID"]) and common_kegg_col:
                result_df.at[i, "KEGG_ID"] = rowvals.get(common_kegg_col, pd.NA)
                source_kegg[i] = "INCHIKEY from Common Database"
            for c, tag in zip(["Kingdom", "Super Class", "Class", "Sub Class"],
                              [common_kingdom_col, common_super_col, common_class_col, common_sub_col]):
                if tag and pd.isna(result_df.at[i, c]):
                    result_df.at[i, c] = rowvals.get(tag, pd.NA)
                    source_class[i] = "INCHIKEY from Common Database"

    # ---------- Using GNPS excel ----------
    gnps_df = pd.read_excel(gnps_file)
    gnps_key_col = find_col(gnps_df, ["INCHIKEY", "Inchikey", "InChIKey"])
    gnps_kingdom = find_col(gnps_df, ["kingdom", "Kingdom"])
    gnps_super = find_col(gnps_df, ["superclass", "SuperClass"])
    gnps_class = find_col(gnps_df, ["class", "Class"])
    gnps_subclass = find_col(gnps_df, ["subclass", "SubClass"])
    if gnps_key_col:
        gnps_df["_KEY_NORMALIZED"] = clean_series_for_key(gnps_df[gnps_key_col])
        gnps_desired = [c for c in [gnps_kingdom, gnps_super, gnps_class, gnps_subclass] if c]
        lookup_gnps = build_lookup_by_key(gnps_df, "_KEY_NORMALIZED", gnps_desired)
        for i in result_df.index:
            key = result_df.at[i, "INCHIKEY"]
            if pd.isna(key) or key not in lookup_gnps:
                continue
            rowvals = lookup_gnps[key]
            for c, tag in zip(["Kingdom", "Super Class", "Class", "Sub Class"],
                              [gnps_kingdom, gnps_super, gnps_class, gnps_subclass]):
                if tag and pd.isna(result_df.at[i, c]):
                    result_df.at[i, c] = rowvals.get(tag, pd.NA)
                    source_class[i] = "INCHIKEY from GNPS"

    # ---------- Name-based recovery: if some are not found with INCHIKEY, try names ----------
    user_name_col = find_col(result_df, ["Metabolite name", "Metabolite Name", "Name"])

    hmdb_name_col = find_col(hmdb_df, ["Metabolite Name", "Name"])
    hmdb_syn_col = find_col(hmdb_df, ["Synonym Names", "Sysnonym Names", "Synonyms"])
    hmdb_name_map = {}
    if hmdb_name_col:
        for _, r in hmdb_df.dropna(subset=[hmdb_name_col]).iterrows():
            hmdb_name_map[str(r[hmdb_name_col]).strip().lower()] = r
    if hmdb_syn_col:
        for _, r in hmdb_df.dropna(subset=[hmdb_syn_col]).iterrows():
            for syn in str(r[hmdb_syn_col]).replace(";", ",").split(","):
                syn = syn.strip().lower()
                if syn and syn not in hmdb_name_map:
                    hmdb_name_map[syn] = r

    chebi_name_col = find_col(chebi_df, ["Metabolite Name", "Name"])
    chebi_name_map = {str(r[chebi_name_col]).strip().lower(): r for _, r in chebi_df.dropna(subset=[chebi_name_col]).iterrows()} if chebi_name_col else {}

    common_name_col = find_col(common_df, ["Metabolite Name", "Name"])
    common_name_map = {str(r[common_name_col]).strip().lower(): r for _, r in common_df.dropna(subset=[common_name_col]).iterrows()} if common_name_col else {}

    # Identify rows missing ANY key info
    need_name_fill_idxs = [
        i for i in result_df.index
        if any(pd.isna(result_df.at[i, c]) for c in ["HMDB_ID", "KEGG_ID", "Kingdom", "Super Class", "Class", "Sub Class"])
    ]

    if user_name_col and need_name_fill_idxs:
        for i in need_name_fill_idxs:
            name = str(result_df.at[i, user_name_col]).strip().lower()
            if not name:
                continue

            # ---------- Try HMDB ----------
            if name in hmdb_name_map:
                r = hmdb_name_map[name]
                if pd.isna(result_df.at[i, "HMDB_ID"]) and hmdb_hmdbid_col:
                    result_df.at[i, "HMDB_ID"] = r.get(hmdb_hmdbid_col, pd.NA)
                    source_hmdb[i] = "Name from HMDB"
                if pd.isna(result_df.at[i, "KEGG_ID"]) and hmdb_kegg_col:
                    result_df.at[i, "KEGG_ID"] = r.get(hmdb_kegg_col, pd.NA)
                    source_kegg[i] = "Name from HMDB"
                for c, tag in zip(["Kingdom", "Super Class", "Class", "Sub Class"],
                                  [kingdom_col, super_col, class_col, sub_class_col]):
                    if tag and pd.isna(result_df.at[i, c]):
                        result_df.at[i, c] = r.get(tag, pd.NA)
                        source_class[i] = "Name from HMDB"

            # ---------- Try ChEBI ----------
            elif name in chebi_name_map:
                r = chebi_name_map[name]
                if pd.isna(result_df.at[i, "KEGG_ID"]) and chebi_kegg_col:
                    result_df.at[i, "KEGG_ID"] = r.get(chebi_kegg_col, pd.NA)
                    source_kegg[i] = "Name from ChEBI"

            # ---------- Try Common ----------
            elif name in common_name_map:
                r = common_name_map[name]
                if pd.isna(result_df.at[i, "HMDB_ID"]) and common_hmdbid_col:
                    result_df.at[i, "HMDB_ID"] = r.get(common_hmdbid_col, pd.NA)
                    source_hmdb[i] = "Name from Common Database"
                if pd.isna(result_df.at[i, "KEGG_ID"]) and common_kegg_col:
                    result_df.at[i, "KEGG_ID"] = r.get(common_kegg_col, pd.NA)
                    source_kegg[i] = "Name from Common Database"
                for c, tag in zip(["Kingdom", "Super Class", "Class", "Sub Class"],
                                  [common_kingdom_col, common_super_col, common_class_col, common_sub_col]):
                    if tag and pd.isna(result_df.at[i, c]):
                        result_df.at[i, c] = r.get(tag, pd.NA)
                        source_class[i] = "Name from Common Database"

    # ---------- Annotation Comment ----------
    comments = []
    for i in result_df.index:
        comments.append(
            f"HMDB ID: {source_hmdb.get(i, 'NA')}, "
            f"KEGG ID: {source_kegg.get(i, 'NA')}, "
            f"Classes: {source_class.get(i, 'NA')}"
        )
    result_df["Annotation Comment"] = comments

    # ---------- Save ----------
    output_file = os.path.splitext(user_file)[0] + "_with_annotations.xlsx"
    result_df.to_excel(output_file, index=False)
    print(f"\n✅ Done. Annotated file saved to:\n{output_file}")


if __name__ == "__main__":
    main()
