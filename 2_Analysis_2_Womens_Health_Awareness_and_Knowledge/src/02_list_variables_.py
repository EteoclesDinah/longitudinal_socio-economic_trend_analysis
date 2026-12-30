import pandas as pd
from pathlib import Path
import os
from glob import glob


# ============================================================
# 1. PATHS
# ============================================================

# Script directory
SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_DIR = SCRIPT_DIR.parent

# input folder containing variables (raw)
input_folder = ( PROJECT_DIR / "data" / "01_raw" / "Individual Recode files (xlsx)" / "VariableView" )

# Excel file containing the variables you selected
lookup_file = ( PROJECT_DIR / "data" / "02_interim" / "02_Lookup"  / "variable_lookup-all.xlsx" )

# Worksheet in the lookup workbook containing the health-variable selection
lookup_sheet = "IR"

# Output folder
output = ( PROJECT_DIR / "data" / "02_interim" / "01_Variables" / "Individual Recode files (xlsx)" )

output.mkdir(parents=True, exist_ok=True)

# ============================================================
# 2. READ MASTER VARIABLE FILE
# ============================================================

master = pd.read_excel(
    lookup_file,
    sheet_name=lookup_sheet,
    usecols=["Domain", "Subdomain", "Name", "Label"]
)

print("Columns in master variable file:")
print(master.columns.tolist())


# Check required columns.  Name stores section headings and Label stores the
# variables that will be matched to each survey.
required_columns = {"Domain", "Subdomain", "Name", "Label"}
missing_columns = required_columns - set(master.columns)

if missing_columns:
    raise ValueError(
        "The health_variables_lookup worksheet must contain 'Name' and "
        f"'Label' columns. Missing: {sorted(missing_columns)}"
    )


# Keep the full lookup layout for the availability matrix. Rows without a
# Name or Label are domain/subdomain headings or blank spacer rows and remain
# in place.
lookup_layout = master[["Domain", "Subdomain", "Name", "Label"]].copy()

# Actual variables have both a variable name and a label. Rows without both
# are headings or blank spacers, which are retained only for matrix layout.
selected_master = master[master["Name"].notna() & master["Label"].notna()].copy()


def normalise(value):
    """Create a case-insensitive key for matching names and labels."""
    return str(value).strip().casefold()


selected_master["Name_Key"] = selected_master["Name"].map(normalise)
selected_master["Label_Key"] = selected_master["Label"].map(normalise)


# ============================================================
# 3. GET SELECTED LABELS
# ============================================================

print(f"\nNumber of lookup variables: {len(selected_master)}")


# ============================================================
# 4. FIND YEARLY VARIABLE VIEW FILES
# ============================================================

files = [
    file
    for file in glob(os.path.join(input_folder, "*.xlsx"))
    if not Path(file).name.startswith("~$")
]

if not files:
    raise FileNotFoundError(
        f"No .xlsx files found in:\n{input_folder}"
    )


# ============================================================
# 5. PROCESS EACH SURVEY
# ============================================================

all_mappings = []

# Keep every lookup row in the final matrix, including headings and spacers.
availability = lookup_layout.copy()
availability["Name_Key"] = availability["Name"].where(
    availability["Name"].notna() & availability["Label"].notna()
).map(lambda value: normalise(value) if pd.notna(value) else pd.NA)
availability["Label_Key"] = availability["Label"].where(
    availability["Name"].notna() & availability["Label"].notna()
).map(lambda value: normalise(value) if pd.notna(value) else pd.NA)

for file in files:
    survey_name = Path(file).stem
    print(f"\nProcessing: {survey_name}")

    df = pd.read_excel(file)

    if not {"Name", "Label"}.issubset(df.columns):
        print("  Skipped: 'Name' and/or 'Label' column not found")
        continue

    source = df[["Name", "Label"]].copy()
    source["Name_Key"] = source["Name"].map(normalise)
    source["Label_Key"] = source["Label"].map(normalise)

    # Find matches independently. A changed label can still be identified by
    # its stable variable name, and vice versa.
    by_name = source.drop_duplicates("Name_Key").set_index("Name_Key")
    by_label = source.drop_duplicates("Label_Key").set_index("Label_Key")

    name_matches = availability["Name_Key"].map(by_name["Name"])
    name_match_labels = availability["Name_Key"].map(by_name["Label"])
    label_matches = availability["Label_Key"].map(by_label["Name"])
    label_match_labels = availability["Label_Key"].map(by_label["Label"])

    # Prefer a Name match if both methods return different records, because
    # variable names are identifiers. The method column exposes that case.
    source_name = name_matches.fillna(label_matches)
    source_label = name_match_labels.fillna(label_match_labels)
    both_match = name_matches.notna() & label_matches.notna()
    different_matches = both_match & (name_matches != label_matches)
    match_method = pd.Series("-", index=availability.index, dtype="object")
    match_method.loc[name_matches.notna() & label_matches.isna()] = "Name"
    match_method.loc[name_matches.isna() & label_matches.notna()] = "Label"
    match_method.loc[both_match & ~different_matches] = "Name + Label"
    match_method.loc[different_matches] = "Name (also different Label match)"

    # Heading and spacer rows are not variables, so leave their survey cells blank.
    lookup_variable = availability["Name_Key"].notna()
    source_name.loc[lookup_variable & source_name.isna()] = "-"
    source_label.loc[lookup_variable & source_label.isna()] = "-"
    match_method.loc[~lookup_variable] = ""

    availability[f"{survey_name}_Name"] = source_name
    availability[f"{survey_name}_Label"] = source_label

    survey_mapping = availability.loc[
        lookup_variable,
        ["Domain", "Subdomain", "Name", "Label"]
    ].copy()
    survey_mapping.insert(0, "Survey", survey_name)
    survey_mapping = survey_mapping.rename(
        columns={"Name": "Lookup_Name", "Label": "Lookup_Label"}
    )
    survey_mapping["Source_Name"] = source_name.loc[lookup_variable].values
    survey_mapping["Source_Label"] = source_label.loc[lookup_variable].values
    survey_mapping["Match_Method"] = match_method.loc[lookup_variable].values
    all_mappings.append(survey_mapping)

    found = (match_method.loc[lookup_variable] != "-").sum()
    print(f"  Found {found} / {len(selected_master)} lookup variables")

# ============================================================
# 6. COMBINE ALL SURVEYS
# ============================================================

combined = pd.concat(all_mappings, ignore_index=True)


# Save combined file
combined_output = (
    output
    / "Master_Variable_Mapping(IR).xlsx"
)

combined.to_excel(
    combined_output,
    index=False
)

print(
    f"\nCombined file saved: "
    f"{combined_output.name}"
)


# ============================================================
# 7. CREATE VARIABLE AVAILABILITY MATRIX
# ============================================================

# Remove helper keys before saving the human-readable matrix.
availability = availability.drop(columns=["Name_Key", "Label_Key"])


# ============================================================
# 8. SAVE VARIABLE AVAILABILITY MATRIX
# ============================================================

matrix_output = (
    output
    / "Variable_Availability_Matrix(IR).xlsx"
)

availability.to_excel(
    matrix_output,
    index=False
)

print(
    f"Variable availability matrix saved: "
    f"{matrix_output.name}"
)
