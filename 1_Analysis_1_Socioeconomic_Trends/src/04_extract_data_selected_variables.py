"""
Navigates through the DataView folder, and reads each survey dataset.
Extracts selected variables according to the lookup file, and standarizes variable names across surveys.
Saves all the new files in the interim data folder.
Household Recode files - household
Household Member Recode files -individual household members
"""

import pandas as pd
from pathlib import Path

# ============================================================
# FOLDERS
# ============================================================

# script directory
script_dir = Path(__file__).resolve().parent

# input folder
input_folder = script_dir.parent / "data" / "01_raw" / "Household Recode files (xlsx)" / "DataView"

# output folder
output_folder = script_dir.parent / "data" / "02_interim" / "03_Data" / "Data_Selected" / "Household Recode files (xlsx)"

# look for the folder or make one if it doesn't
output_folder.mkdir(parents=True, exist_ok=True)

# variable lookup folder
lookup_file = script_dir.parent / "data" / "02_interim" / "02_Lookup" / "variable_lookup(HR).xlsx"

# ============================================================
# LOAD LOOKUP TABLE
# ============================================================

lookup = pd.read_excel(lookup_file)

# First column = desired output variable name
label_column = lookup.columns[0]

# Remaining columns = survey names
survey_columns = lookup.columns[1:]

# ============================================================
# PROCESS EACH SURVEY
# ============================================================

for survey in survey_columns:

    data_file = input_folder / f"{survey}.xlsx"

    if not data_file.exists():
        print(f"Error: {survey}.xlsx not found")
        continue

    print(f"\nProcessing {survey}...")

    # Load survey data
    df = pd.read_excel(data_file)

    rename_dict = {}

    # Create an empty output DataFrame
    new_df = pd.DataFrame(index=df.index)

    # Build every column listed in the lookup file
    for _, row in lookup.iterrows():

        label = row[label_column]
        original_variable = row[survey]

        # Variable does not exist in this survey
        if pd.isna(original_variable) or str(original_variable).strip() == "-":
            new_df[label] = pd.NA
            continue

        original_variable = str(original_variable).strip()

        # Variable exists in the data
        if original_variable in df.columns:
            new_df[label] = df[original_variable]
        else:
            # Variable listed in lookup but not found in dataset
            new_df[label] = pd.NA
            print(f"⚠ {survey}: '{original_variable}' not found. Created empty column '{label}'.")

    # Rename using Label column
    new_df.rename(columns=rename_dict, inplace=True)

    # Save
    output_file = output_folder / f"{survey}_selected.xlsx"
    new_df.to_excel(output_file, index=False)

    print(f"   Variables extracted : {len(new_df.columns)}")
    print(f"   Saved to            : {output_file.name}")

print("\nDone!") 