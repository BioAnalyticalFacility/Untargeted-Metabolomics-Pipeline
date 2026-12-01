import pandas as pd
import tkinter as tk
from tkinter import filedialog
import os
import numpy as np # Needed for NaN checks if we expand error handling later

def process_excel_data_by_group_snr():
    """
    Prompts the user to select an Excel file, processes the data by group's
    average Signal-to-Noise Ratio (SNR), filters rows based on a threshold
    (SNR >= 5), and saves the result back to the original file.
    """
    print("Starting data processing script...")

    # 1. Use Tkinter to prompt the user for a file selection
    root = tk.Tk()
    root.withdraw() 
    file_path = filedialog.askopenfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx *.xls")],
        title="Select the Excel file to process"
    )

    if not file_path:
        print("\n**File selection cancelled. Exiting.**")
        return

    print(f"\nProcessing file: {os.path.basename(file_path)}")

    try:
        # 2. Load the Excel file. 
        df_full = pd.read_excel(file_path, header=None)
        
        if df_full.shape[0] < 3:
            print("\n**Error:** The file must have at least 3 header rows.")
            return

        # 3. Process Header Information
        # Ensure header values are treated as strings for concatenation
        group_names = [str(x) for x in df_full.iloc[0].tolist()]
        data_types = [str(x) for x in df_full.iloc[1].tolist()]
        
        # The data starts from row 3 (index 3) onwards
        df_data = df_full.iloc[3:].copy()
        
        # Create combined column names (e.g., 'Group A___Signal to Noise')
        new_columns = [f'{group_names[i]}___{data_types[i]}' for i in range(len(group_names))]
        df_data.columns = new_columns

        # 4. Identify relevant columns (Signal to Noise)
        snr_cols = [col for col in new_columns if col.endswith('___Signal to Noise')]
        
        if not snr_cols:
             print("\n**Error:** No 'Signal to Noise' columns found in the file.")
             return

        # 5. Identify the groups to EXCLUDE
        exclude_groups = ["Blank", "Standard", "QC", "IS", "B"]
        
        # 6. Filter and Calculate Averages 
        keep_row_mask = pd.Series([False] * len(df_data), index=df_data.index)
        unique_groups = sorted(list(set(group_names)))
        
        # Create a dictionary to hold the group average results
        group_averages = {}

        for group in unique_groups:
            if group in exclude_groups:
                print(f"Skipping group: '{group}' (as requested).")
                continue
            
            group_snr_cols = [col for col in snr_cols if col.startswith(f'{group}___')]
            
            if not group_snr_cols:
                print(f"No 'Signal to Noise' data found for group: '{group}'. Skipping.")
                continue
                
            print(f"Calculating average SNR for group: '{group}'...")
            
            # Isolate the columns for the current group
            group_data_subset = df_data[group_snr_cols]
            
            # Any errors (text) to NaN.
            group_data_numeric = group_data_subset.apply(pd.to_numeric, errors='coerce')

            # Calculate the row-wise average of SNR.
            snr_average = group_data_numeric.mean(axis=1) 
            
            # Use: if ANY group meets the criteria, the row is kept
            keep_row_mask = keep_row_mask | (snr_average >= 5)

        # 7. Apply the filter
        retained_data_indices = df_data[keep_row_mask].index.tolist()
        
        final_indices_to_keep = [0, 1, 2] + retained_data_indices
        
        df_processed = df_full.loc[final_indices_to_keep]

        # 8. Report and Save
        rows_removed = df_full.shape[0] - df_processed.shape[0]
        
        if len(retained_data_indices) == 0 and df_full.shape[0] > 3:
            print("\n**Warning:** No data rows met the criteria. Only header rows will remain.")

        print(f"\n--- Processing Complete ---")
        print(f"Total rows in original file (including headers): {df_full.shape[0]}")
        print(f"Total rows removed: **{rows_removed}**")
        print(f"Total rows retained: {df_processed.shape[0]}")

        # Save the filtered DataFrame back to the original file path
        print(f"\nSaving results to: {os.path.basename(file_path)}")
        df_processed.to_excel(file_path, index=False, header=False)
        print("\n✅ File saved successfully. You can now close this window.")

    except FileNotFoundError:
        print(f"\n**Error:** File not found at {file_path}")
    except Exception as e: 
        print(f"\n**A final check failed with an error:** {e}")

# Execute the function
if __name__ == "__main__":
    process_excel_data_by_group_snr()