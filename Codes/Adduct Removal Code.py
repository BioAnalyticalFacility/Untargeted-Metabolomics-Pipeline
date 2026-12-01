import pandas as pd
import numpy as np
import tkinter as tk
from tkinter import filedialog, simpledialog
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.styles.colors import Color

first_diff_pass_count = 0
second_diff_pass_count = 0

# --- Helper Functions: Defines all small functions used later in code ---
# How it picks the best candidate from a group based on Total score and S/N average
def compare_candidates(group):
    if group.empty:
        return None
    group = group.copy()
    group["Total score"] = pd.to_numeric(group["Total score"], errors='coerce')
    group["S/N average"] = pd.to_numeric(group["S/N average"], errors='coerce')
    max_score = group["Total score"].max()
    max_sn = group["S/N average"].max()
    # If both S/N average and Total score are highest for one candidate, pick that one
    candidate = group[(group["Total score"] == max_score) & (group["S/N average"] == max_sn)]
    if len(candidate) == 1:
        return candidate.iloc[0]
    # First fallback: pick the one with Total score >= 5, highest Total score
    fallback = group[group["Total score"] >= 5]
    if not fallback.empty:
        top_score = fallback["Total score"].max()
        top_score_rows = fallback[fallback["Total score"] == top_score]
        if len(top_score_rows) > 1:
            return top_score_rows.loc[top_score_rows["S/N average"].idxmax()]
        return fallback.loc[fallback["Total score"].idxmax()]
    # Final fallback: pick the one with highest S/N average
    return group.loc[group["S/N average"].idxmax()]

# Extract m/z values from MS/MS spectrum string
def extract_msms_masses(spectrum_string):
    if not isinstance(spectrum_string, str):
        return []
    try:
        return [float(frag.split(':')[0]) for frag in spectrum_string.strip().split() if ':' in frag]
    except:
        return []

# Calculate similarity between two MS/MS spectra based on m/z matches within a tolerance
def spectrum_similarity(list1, list2, tolerance=0.005):
    if not list1 or not list2:
        return 0.0
    matched = sum(any(abs(m1 - m2) <= tolerance for m2 in list2) for m1 in list1)
    return matched / max(len(list1), len(list2)) if max(len(list1), len(list2)) > 0 else 0.0

# Check if the adduct match is valid based on mz difference, adduct data, and MS/MS similarity
def is_valid_adduct_match(row, other, adduct_df):
    global first_diff_pass_count
    mz1, mz2 = row["Average Mz"], other["Average Mz"]
    mz_diff = round(abs(mz1 - mz2), 4)
    for _, adduct in adduct_df.iterrows():
        if adduct["color"] != "black":
            continue
        if abs(mz_diff - adduct["adduct"]) <= adduct["range"]:
            sim = spectrum_similarity(
                extract_msms_masses(row.get("MS/MS spectrum", "")),
                extract_msms_masses(other.get("MS/MS spectrum", ""))
            )
            if sim >= 0.25:
                first_diff_pass_count += 1
                return True
    return False

# Check if the 2M adduct match is valid based on another calculated mass difference, adduct data, and MS/MS similarity
def is_valid_secondary_match(row, other, polarity, adduct_df):
    global second_diff_pass_count
    mz1, mz2 = row["Average Mz"], other["Average Mz"]
    first_diff = round(abs(mz1 - mz2), 4)
    smaller_mz = min(mz1, mz2)
    neutral_mass = smaller_mz - 2.0146 if polarity == "positive" else smaller_mz + 2.0146
    second_diff = abs(first_diff - neutral_mass)
    for _, adduct in adduct_df.iterrows():
        if adduct["color"] != "red":
            continue
        if abs(second_diff - adduct["adduct"]) <= adduct["range"]:
            sim = spectrum_similarity(
                extract_msms_masses(row.get("MS/MS spectrum", "")),
                extract_msms_masses(other.get("MS/MS spectrum", ""))
            )
            if sim >= 0.20:
                second_diff_pass_count += 1
                return True
    return False


# --- File Selection ---
root = tk.Tk()
root.withdraw()
input_file_path = filedialog.askopenfilename(title="Select Adduct Removal Excel File", filetypes=[["Excel files", "*.xlsx"]])
adduct_file_path = filedialog.askopenfilename(title="Select Adducts Excel File (Neg or Pos)", filetypes=[["Excel files", "*.xlsx"]])
polarity = simpledialog.askstring("Polarity Mode", "Enter polarity mode (positive or negative):").strip().lower()

# --- Load Input Data ---
wb = load_workbook(input_file_path)
ws_input = wb["Input Data"]
headers = [cell.value for cell in ws_input[1]]
data = [row for row in ws_input.iter_rows(min_row=2, values_only=True)]
input_df = pd.DataFrame(data, columns=headers)

input_df["S/N average"] = pd.to_numeric(input_df["S/N average"], errors='coerce').fillna(0)
input_df["Average Mz"] = pd.to_numeric(input_df["Average Mz"], errors='coerce').round(4)
input_df["Total score"] = pd.to_numeric(input_df["Total score"], errors='coerce')
input_df["Average Rt(min)"] = pd.to_numeric(input_df["Average Rt(min)"], errors='coerce').round(2)

input_df = input_df.sort_values(by="Average Rt(min)").reset_index(drop=True)


# --- Load Adducts ---
adduct_wb = load_workbook(adduct_file_path, data_only=True)
adduct_ws = adduct_wb.active

adduct_data = []
for row in adduct_ws.iter_rows(min_row=2):
    adduct_val = row[0].value
    tolerance = row[1].value
    color = row[0].font.color
    font_color = "black"
    if color and isinstance(color, Color):
        if color.type == "rgb" and color.rgb.lower() in ["ffff0000", "ff0000"]:
            font_color = "red"
        elif color.type == "theme" and color.theme == 10:
            font_color = "red"
    if adduct_val is not None and tolerance is not None:
        try:
            adduct_data.append({
                "adduct": round(float(adduct_val), 4),
                "range": round(float(tolerance), 4),
                "color": font_color
            })
        except:
            continue
adduct_df = pd.DataFrame(adduct_data)

# --- Main Logic ---
highlight_scores = pd.Series(False, index=input_df.index)
# Removes anchor rows that have already been used as reference
used_as_reference = set()
# Iterate through each row in the input data and compare with others in the RT window
for i in input_df.index:
    if i in used_as_reference:
        continue
    anchor_row = input_df.loc[i]
    anchor_rt = anchor_row["Average Rt(min)"]
    rt_window = input_df[
        (input_df["Average Rt(min)"] >= anchor_rt) &
        (input_df["Average Rt(min)"] <= anchor_rt + 0.10) &
        (~input_df.index.isin(used_as_reference))
    ]
    valid_indices = {i}
    for idx in rt_window.index:
        if idx == i:
            continue
        target_row = input_df.loc[idx]
        if is_valid_adduct_match(anchor_row, target_row, adduct_df):
            valid_indices.add(idx)
        elif is_valid_secondary_match(anchor_row, target_row, polarity, adduct_df):
            valid_indices.add(idx)
    if len(valid_indices) > 1:
        group_df = input_df.loc[list(valid_indices)]
        winner = compare_candidates(group_df)
        for idx in valid_indices:
            highlight_scores.at[idx] = (input_df.loc[idx]['Alignment ID'] != winner['Alignment ID'])
    used_as_reference.add(i)

# --- Output Sheets ---
highlighted_df = input_df.copy()
highlighted_df["highlight"] = highlight_scores
highlight_sheet = wb["Output Highlighted"]
removed_sheet = wb["Output Removed"]

for ws in [highlight_sheet, removed_sheet]:
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.value = None
            cell.fill = PatternFill(fill_type=None)
            cell.font = Font(bold=False, color="000000")
            cell.alignment = Alignment(horizontal="left", vertical="center")

for c, header in enumerate(highlighted_df.columns[:-1], start=1):
    highlight_sheet.cell(row=1, column=c).value = header

for r, (_, row) in enumerate(highlighted_df.iterrows(), start=2):
    for c, value in enumerate(row[:-1], start=1):
        cell = highlight_sheet.cell(row=r, column=c)
        cell.value = value
        cell.font = Font(bold=False, color="000000")
        cell.alignment = Alignment(horizontal="left", vertical="center")
        if row["highlight"]:
            cell.fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

removed_df = highlighted_df[~highlighted_df["highlight"]].drop(columns=["highlight"])
for c, header in enumerate(removed_df.columns, start=1):
    removed_sheet.cell(row=1, column=c).value = header

for r, (_, row) in enumerate(removed_df.iterrows(), start=2):
    for c, value in enumerate(row, start=1):
        cell = removed_sheet.cell(row=r, column=c)
        cell.value = value
        cell.font = Font(bold=False, color="000000")
        cell.alignment = Alignment(horizontal="left", vertical="center")

print(f"First mass difference matches (black, MS/MS ≥ 0.25): {first_diff_pass_count}")
print(f"Second mass difference matches (red, MS/MS ≥ 0.20): {second_diff_pass_count}")

wb.save(input_file_path)
print(f"Done. Results saved to '{input_file_path}'")
