"""
Generates a master variable mapping.
Extracts selected variables from all VariableView Excel files, standarizes variable names using a predefined label mapping,
and combines the result into a single Excel file for cross-survey harmonization.
Saves the file in the interim data folder.
"""

import pandas as pd
from pathlib import Path
import os
from glob import glob

# ----------------------------
# Paths
# ----------------------------
script_dir = Path(__file__).resolve().parent

input_folder = script_dir.parent / "data" / "01_raw" / "Household Recode files (xlsx)" / "VariableView"

output_folder = script_dir.parent / "data" / "02_interim" / "01_Variables" / "Household Recode files (xlsx)"

output_folder.mkdir(parents=True, exist_ok=True)

# ----------------------------
# Mapping:
# Label -> Standard Name
# ----------------------------
label_mapping = {

    "Ecological region": "ecological_region",
    "HH Ecozone": "ecological_region",
    "Ecological zone": "ecological_region",

    #"Educational attainment": "educational",

    "Province": "province",

    "Region": "region",
    "Development region": "region",
    "HH Development Regions": "region",

    "District": "district",
    "District of residence": "district",

    "Type of place of residence": "residence",

    "Cluster number": "cluster_number",

    "Household number": "household_number",

    "Respondent's line number (answering Household questionnaire)": "respondent_line_number",
    "Respondent's line number": "respondent_line_number",

    "Wealth index combined": "wealth_index",
    "Wealth index": "wealth_index",

    "Has mobile telephone": "has_mobile_phone",
    "Has a mobile telephone": "has_mobile_phone",
    "Has telephone": "has_mobile_phone",

    "Has bank account": "has_bank_account",
    "Owns a bank account": "has_bank_account",

    "Native language of respondent": "native_language",

    "Has electricity": "electricity",

    "Type of toilet facility": "toilet",

    "Has refrigerator": "refrigerator",
    "Has refrigerator            NA": "refrigerator",

    "Has television": "television",

    "Has radio": "radio",

    "Has a computer": "computer",
    "Computer": "computer",

    #"Sex": "sex",
    #"Sex of household member": "sex"

}

selected_variables = list(label_mapping
                          .keys())

# ----------------------------
# Read all files
# ----------------------------
files = [
    f for f in glob(os.path.join(input_folder, "*.xlsx"))
    if not Path(f).name.startswith("~$")
]

all_variables = []

for file in files:

    df = pd.read_excel(file)

    filtered = df[df["Label"].isin(label_mapping.keys())].copy()

    filtered["Survey"] = Path(file).stem

    filtered["Standard_Name"] = filtered["Label"].map(label_mapping)

    filtered = filtered[
        [
            "Survey",
            "Standard_Name",
            "Name",
            "Label",
            "Values"
        ]
    ]

    all_variables.append(filtered)

# ----------------------------
# Combine all surveys
# ----------------------------
combined = pd.concat(all_variables, ignore_index=True)

combined = combined.sort_values(
    by=["Standard_Name", "Survey"]
).reset_index(drop=True)

# ----------------------------
# Save combined mapping
# ----------------------------
combined.to_excel(
    output_folder / "Master_Variable_Mapping_selected.xlsx",
    index=False
)

print("Master mapping saved as Master_Variable_Mapping.xlsx.")