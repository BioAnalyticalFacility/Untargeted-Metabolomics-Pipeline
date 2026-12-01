import pandas as pd
import numpy as np
import tkinter as tk
from tkinter import filedialog
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment

# --- Helper Functions: Defines all small functions used later in code ---
    # Get the font color of a cell, returning 'red' for red text and 'black' otherwise
def get_font_color(cell):
    color = cell.font.color
    if color is None or color.rgb is None:
        return 'black'
    rgb_str = str(color.rgb)
    return 'red' if rgb_str[-6:].upper() == 'FF0000' else 'black'
    # Determine the polarity based on the color, returning '+' for red and '-' for black
def determine_polarity(color):
    return '+' if color == 'red' else '-'
    # Check if the adduct match is valid based on mz difference, polarity, adduct data, and mass difference direction
def is_valid_adduct_match(row, other, adduct_df):
    current_mz, current_pol = row["Average Mz"], row["Polarity"]
    other_mz, other_pol = other["Average Mz"], other["Polarity"]

    if current_pol == other_pol:
        return None

    mz_diff = round(abs(current_mz - other_mz), 4)

    for _, adduct in adduct_df.iterrows():
        adduct_val = adduct["adduct"]
        tolerance = adduct["range"]
        color = adduct["color"]

        diff = round(abs(mz_diff - adduct_val), 4)
        polarity_match = (
            (color == "black" and ((current_pol == "-" and current_mz > other_mz) or (other_pol == "-" and other_mz > current_mz))) or
            (color == "red" and ((current_pol == "+" and current_mz > other_mz) or (other_pol == "+" and other_mz > current_mz)))
        )

        if diff <= tolerance and polarity_match:
            return (adduct_val, diff, tolerance, color)
    return None
    # Compare candidates within a group based on total score and S/N average, returning the best candidate
def compare_candidates(group):
    if group.empty:
        return None

    group = group.copy()
    group["Total score"] = pd.to_numeric(group["Total score"], errors='coerce')
    group["S/N average"] = pd.to_numeric(group["S/N average"], errors='coerce')

    max_score = group["Total score"].max()
    max_sn = group["S/N average"].max()
    candidate = group[(group["Total score"] == max_score) & (group["S/N average"] == max_sn)]
    if len(candidate) == 1:
        return candidate.iloc[0]

    fallback = group[group["Total score"] >= 5]
    if not fallback.empty:
        top_score = fallback["Total score"].max()
        top_score_rows = fallback[fallback["Total score"] == top_score]
        if len(top_score_rows) > 1:
            return top_score_rows.loc[top_score_rows["S/N average"].idxmax()]
        return fallback.loc[fallback["Total score"].idxmax()]

    return group.loc[group["S/N average"].idxmax()]

# --- File Selection: prompts user to input an Amalgamation file and the neg/pos adducts file ---
root = tk.Tk()
root.withdraw()

amalg_file_path = filedialog.askopenfilename(title="Select Amalgamation Excel File", filetypes=[["Excel files", "*.xlsx"]])
adduct_file_path = filedialog.askopenfilename(title="Select Neg/Pos Adduct Excel File", filetypes=[["Excel files", "*.xlsx"]])

# --- Load Input Data ---
wb = load_workbook(amalg_file_path)
ws_input = wb["Input Data"]
headers = [cell.value for cell in ws_input[1]]
data, polarities, font_colors = [], [], []
    # Iterate through the rows of the input data, extracting values and determining font color and polarity
for row in ws_input.iter_rows(min_row=2, values_only=False):
    font_color = get_font_color(row[0])
    polarities.append(determine_polarity(font_color))
    font_colors.append(font_color)
    data.append([cell.value for cell in row])

input_df = pd.DataFrame(data, columns=headers)
input_df["Polarity"] = polarities
input_df["FontColor"] = font_colors
# Convert necessary columns to numeric, handle errors
input_df["S/N average"] = pd.to_numeric(input_df["S/N average"], errors='coerce').fillna(0)
input_df["Average Mz"] = pd.to_numeric(input_df["Average Mz"], errors='coerce').round(4)
input_df["Total score"] = pd.to_numeric(input_df["Total score"], errors='coerce')
input_df["Average Rt(min)"] = pd.to_numeric(input_df["Average Rt(min)"], errors='coerce').round(2)

input_df = input_df.sort_values(by="Average Rt(min)").reset_index(drop=True)


# --- Load Adducts file ---
adduct_wb = load_workbook(adduct_file_path)
adduct_ws = adduct_wb.active
adduct_data = []
    # Iterate through the adducts worksheet, extracting neutral mass, range, and color
for row in adduct_ws.iter_rows(min_row=2, max_col=2, values_only=False):
    neutral_cell, range_cell = row[0], row[1]
    if neutral_cell.value is None or range_cell.value is None:
        continue
    try:
        neutral = round(float(neutral_cell.value), 4)
        tolerance = round(float(range_cell.value), 4)
        color = get_font_color(neutral_cell)
        adduct_data.append({
            "adduct": neutral,
            "range": tolerance,
            "color": color,
            "polarity": determine_polarity(color)
        })
    except:
        continue

adduct_df = pd.DataFrame(adduct_data)

# --- Comparison Logic ---
highlight_scores = pd.Series(False, index=input_df.index)
visited = set()

# Iterate through the input DataFrame, grouping by RT and checking for valid adduct matches
for i, row in input_df.iterrows():
    if i in visited:
        continue

    current_rt = row["Average Rt(min)"]
    upper_rt_bound = round(current_rt + 0.10, 2)

    # Only include rows with RT >= current_rt and <= upper_rt_bound AND index > i (i.e., only later rows)
    rt_group = input_df[
        (input_df["Average Rt(min)"] >= current_rt) &
        (input_df["Average Rt(min)"] <= upper_rt_bound) &
        (input_df.index > i)
    ]

    valid_indices = [i]  # include anchor row itself

    # Iterate through the RT group to find valid adduct matches
    for idx, other in rt_group.iterrows():
        match_info = is_valid_adduct_match(row, other, adduct_df)
        if match_info:
            adduct_val, diff, tolerance, color = match_info
            valid_indices.append(idx)

    # If multiple candidates, pick winner and highlight others
    if len(valid_indices) > 1:
        group_df = input_df.loc[valid_indices]
        winner = compare_candidates(group_df)

        for idx in valid_indices:
            highlight_scores.at[idx] = (input_df.loc[idx]['Alignment ID'] != winner['Alignment ID'])

    # Mark only the anchor row as visited
    visited.add(i)


# --- Output ---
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

removed_df = highlighted_df[highlighted_df["highlight"] == False].drop(columns=["highlight"])

for c, header in enumerate(removed_df.columns, start=1):
    removed_sheet.cell(row=1, column=c).value = header

for r, (_, row) in enumerate(removed_df.iterrows(), start=2):
    for c, value in enumerate(row, start=1):
        cell = removed_sheet.cell(row=r, column=c)
        cell.value = value
        cell.font = Font(bold=False, color="000000")
        cell.alignment = Alignment(horizontal="left", vertical="center")
# Saves to same file inputted, overwriting the existing sheets
wb.save(amalg_file_path)
print(f"Done. Results saved to '{amalg_file_path}'")
