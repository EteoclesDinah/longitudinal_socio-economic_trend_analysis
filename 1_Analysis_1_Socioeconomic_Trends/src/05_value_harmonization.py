"""
Applies value harmonization to the selected datasets to selected variables using a lookup table and 
saves harmonized versions of each survey dataset.
"""

import pandas as pd
from pathlib import Path

# script directory
script_dir = Path(__file__).resolve().parent

# input folder
input_folder = script_dir.parent / "data" / "02_interim" / "03_Data" / "Data_Selected" / "Household Recode files (xlsx)"

# output folder
output_folder = script_dir.parent / "data" / "02_interim" / "03_Data" / "Harmonized" / "Household Recode files (xlsx)"

# look for the folder or make one if it doesn't
output_folder.mkdir(parents=True, exist_ok=True)

# variable lookup folder
lookup_file = script_dir.parent / "data" / "02_interim" / "02_Lookup" / "value_harmonization_lookup.xlsx"

mapping = pd.read_excel(lookup_file)

# process survey

for file in input_folder.glob("*.xlsx"):

    if file.name.startswith("~$") or file.name.startswith("."):
        continue

    survey_lookup = file.name
    survey_output = file.stem.replace("_selected", "")

    print(f"\nProcessing {survey_lookup}")

    df = pd.read_excel(file)

    survey_map = mapping[mapping["Survey"] == survey_lookup]

    if survey_map.empty:
        print(f"No mapping found for: {survey_lookup}")
        print("Saving original file with harmonized name.")

        output = output_folder / f"{survey_output}_harmonized.xlsx"
        df.to_excel(output, index=False)

        print(f"Saved -> {output.name}")
        continue

    # Process each variable separately
    for variable in survey_map["Variable"].unique():

        if variable not in df.columns:
            print(f"  Missing column : {variable}")
            continue

        variable_map = survey_map[survey_map["Variable"] == variable]

        recode = {}

        for _, row in variable_map.iterrows():

            old = row["Old Value"]
            new = row["New Value"]

            if pd.isna(new):
                recode[old] = pd.NA
            else:
                recode[old] = new

        # Apply mapping
        df[variable] = pd.to_numeric(df[variable], errors="coerce")
        df[variable] = df[variable].replace(recode)

        print(f"  Harmonized : {variable}")

    output = output_folder / f"{survey_output}_harmonized.xlsx"

    df.to_excel(output, index=False)

    print(f"Saved -> {output.name}")

print("\nFinished.")