"""
Fills Province and Development_region in harmonized Household Recode datasets
using the harmonized District value and the 'geography' sheet from the
value_harmonization_lookup.xlsx file.
Province was harmonized across survey rounds using district-level geographic correspondence.
"""

import pandas as pd
from pathlib import Path

# script directory
script_dir = Path(__file__).resolve().parent

# input folder
input_folder = script_dir.parent / "data" / "02_interim" / "03_Data" / "Harmonized" / "Household Recode files (xlsx)"

# output folder
output_folder = script_dir.parent / "data" / "03_processed" / "Harmonized_all" / "Household Recode files (xlsx)"

# look for the folder or make one if it doesn't
output_folder.mkdir(parents=True, exist_ok=True)

# lookup file
lookup_file = script_dir.parent / "data" / "02_interim" / "02_Lookup" / "value_harmonization_lookup.xlsx"

# read geography sheet of value_harmonization_lookup.xlsx
geography = pd.read_excel(
    lookup_file,
    sheet_name="geography"
)

print("Geography lookup loaded.")
print(f"Number of districts in lookup: {len(geography)}")

# check required columns in lookup
required_lookup_columns = [
    "District",
    "Province",
    "Region"
]

missing_lookup_columns = [
    col for col in required_lookup_columns
    if col not in geography.columns
]

if missing_lookup_columns:
    raise ValueError(
        f"Missing columns in geography sheet: {missing_lookup_columns}"
    )

# prepare lookup dictonaries

district_to_province = dict(
    zip(
        geography["District"],
        geography["Province"]
    )
)

district_to_Region = dict(
    zip(
        geography["District"],
        geography["Region"]
    )
)

# process each harmonized excel file
for file in input_folder.glob("*.xlsx"):

    # Skip temporary Excel files
    if file.name.startswith("~$") or file.name.startswith("."):
        continue

    print(f"\nProcessing: {file.name}")

    # Read dataset
    df = pd.read_excel(file)

    # Check required columns
    required_columns = [
        "District",
        "Province",
        "Region"
    ]

    missing_columns = [
        col for col in required_columns
        if col not in df.columns
    ]

    if missing_columns:
        print(
            f"  Skipping file - missing columns: {missing_columns}"
        )
        continue

    # Convert District to numeric
    df["District"] = pd.to_numeric(
        df["District"],
        errors="coerce"
    )

    # Fill Province
    df["Province"] = df["District"].map(
        district_to_province
    )

    # Fill Development Region
    df["Region"] = df["District"].map(
        district_to_Region
    )

    # Check for unmatched districts
    unmatched = df.loc[
        df["District"].notna()
        & df["Province"].isna(),
        "District"
    ].unique()

    if len(unmatched) > 0:
        print(
            f"  WARNING: Districts not found in geography lookup: "
            f"{unmatched.tolist()}"
        )

    # Save
    df.to_excel(output_folder / file.name, index=False)

    print("  Province filled.")
    print("  Region filled.")
    print(f"  Saved: {file.name}")

print("\nFinished.")