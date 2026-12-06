"""Fill a variable-availability matrix with value labels from VariableView files.

Configure ``input_folder`` and ``lookup_sheet`` below for one recode type.
The output keeps the lookup sheet's original layout, but replaces the variable
names in Excel columns D:I with the corresponding VariableView ``Values``.
"""

import re
from pathlib import Path

import pandas as pd


# ============================================================
# 1. PATHS
# ============================================================

# Script directory
SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_DIR = SCRIPT_DIR.parent

# Input folder containing the VariableView Excel files for ONE recode type.

input_folder = (
    PROJECT_DIR
    / "data"
    / "01_raw"
    / "Male Recode files (xlsx)"
    / "VariableView"
)

# Availability matrix and the ONE worksheet to process.
lookup_file = (
    PROJECT_DIR
    / "data"
    / "02_interim"
    / "02_Lookup"
    / "variable_availability_matrix_all.xlsx"
)
lookup_sheet = "Mens Data"

# Output location
output_folder = (
    PROJECT_DIR
    / "data"
    / "02_interim"
    / "01_Variables"
    / "Male Recode files (xlsx)"
)
output_file = output_folder / "Master_Variable_Mapping_MR.xlsx"
output_folder.mkdir(parents=True, exist_ok=True)


# ============================================================
# 2. HELPERS
# ============================================================

def normalise(value):
    """Create a case-insensitive key for matching variable names."""
    return str(value).strip().casefold()


def survey_code(text):
    """Extract NPIR31FL from a name such as 1996_NPIR31FL_Name."""
    match = re.search(r"(NP[A-Z]+\d+[A-Z]*FL)", str(text).upper())
    return match.group(1) if match else None


def variable_view_code(file):
    """Return the DHS survey code embedded in a VariableView filename."""
    return survey_code(file.stem)


# ============================================================
# 3. READ LOOKUP MATRIX AND VARIABLE VIEW FILES
# ============================================================

if not lookup_file.exists():
    raise FileNotFoundError(f"Lookup file not found:\n{lookup_file}")

if not input_folder.exists():
    raise FileNotFoundError(f"VariableView input folder not found:\n{input_folder}")

matrix = pd.read_excel(lookup_file, sheet_name=lookup_sheet)

# Excel D:I = pandas positions 3:9.  They are the six year/survey columns in
# the availability matrix.  The headings and spacer rows remain unchanged.
survey_columns = list(matrix.columns[3:9])

files = [
    file for file in input_folder.glob("*.xlsx")
    if not file.name.startswith("~$")
]
if not files:
    raise FileNotFoundError(f"No .xlsx files found in:\n{input_folder}")

# Match each matrix column to its VariableView workbook via its survey code.
files_by_code = {variable_view_code(file): file for file in files if variable_view_code(file)}


# ============================================================
# 4. REPLACE VARIABLE NAMES WITH VARIABLEVIEW VALUES
# ============================================================

for column in survey_columns:
    code = survey_code(column)
    if code is None:
        print(f"Skipped {column}: it is not a survey variable-name column")
        continue

    variable_view_file = files_by_code.get(code)
    if variable_view_file is None:
        print(f"Skipped {column}: no VariableView file for {code}")
        continue

    variable_view = pd.read_excel(variable_view_file, usecols=["Name", "Values"])
    required_columns = {"Name", "Values"}
    missing_columns = required_columns - set(variable_view.columns)
    if missing_columns:
        raise ValueError(
            f"{variable_view_file.name} is missing: {sorted(missing_columns)}"
        )

    # A variable name is an identifier.  Map it directly to its Values field.
    values_by_name = (
        variable_view.dropna(subset=["Name"])
        .drop_duplicates(subset=["Name"])
        .assign(Name_Key=lambda frame: frame["Name"].map(normalise))
        .set_index("Name_Key")["Values"]
    )

    original_names = matrix[column]
    valid_name = original_names.notna() & ~original_names.astype(str).str.strip().isin(["", "-"])
    # A dash means the variable is unavailable for that survey.  The output
    # is a values matrix, so show it as an empty cell rather than retaining
    # the source variable-name placeholder.
    unavailable = original_names.astype(str).str.strip().eq("-")
    matrix.loc[unavailable, column] = pd.NA
    matrix.loc[valid_name, column] = original_names.loc[valid_name].map(
        lambda name: values_by_name.get(normalise(name), pd.NA)
    )

    found = matrix.loc[valid_name, column].notna().sum()
    print(f"{column}: filled Values for {found} / {valid_name.sum()} variables")


# ============================================================
# 5. SAVE MASTER VARIABLE MAPPING
# ============================================================

matrix.to_excel(output_file, index=False)
print(f"\nMaster variable mapping saved:\n{output_file}")
