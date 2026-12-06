"""
Generate a missingness report for all the harmonized survey files.
Reads all the harmonized excel files from data folder, and calculates the number and percentage of
missing and valid values for every variable in each survey.

The script produces an Excel workbook containing:
    1. Detailed Report
    2. Missing % Matrix
    3. Missing Count Matrix
    4. Survey Summary
    5. Variable Summary

Missing values include NaN, None, empty strings, and whitespace-only strings.
"""

import pandas as pd
from pathlib import Path

# script directory
script_dir = Path(__file__).resolve().parent

# input folder
input_folder = script_dir.parent / "data" / "02_interim" / "03_Data" / "Harmonized_all" / "Household Member Recode files (xlsx)"

# output folder
output_folder = script_dir.parent / "data" / "02_interim" / "03_Data" / "Harmonized_data_reports"

output_folder.mkdir(parents=True, exist_ok=True)

output_file = output_folder / "Missingness_Report_HMR.xlsx"

# find all excel files
files = sorted(input_folder.glob("*.xlsx"))

if not files:
    print("❌ No Excel files found.")
    print(f"Checked folder: {input_folder}")
    raise SystemExit


print("=" * 70)
print("MISSINGNESS REPORT")
print("=" * 70)

print(f"\nInput folder:")
print(input_folder)

print(f"\nFiles found: {len(files)}")

for file in files:
    print(f"  - {file.name}")

# function to identify missing values
def missing_mask(series):
    """
    Identify missing values.

    Missing:
        - NaN
        - None
        - empty string
        - whitespace-only string

    Values such as 0, 8, 9, etc. are NOT treated as missing.
    They remain valid values unless the DHS documentation
    explicitly defines them as missing.
    """

    mask = series.isna()

    # Check string values separately
    if series.dtype == "object" or pd.api.types.is_string_dtype(series):
        mask = mask | series.astype("string").str.strip().eq("")

    return mask

# process each survey
missingness_records = []

for file in files:

    print("\n" + "-" * 70)
    print(f"Processing: {file.name}")

    # read excel
    try:
        df = pd.read_excel(file, engine="openpyxl")
        print(f"Valid XLSX: {len(df)} rows, {len(df.columns)} variables")
    except Exception as e:
        print(f" Invalid/unreadable XLSX")
        print(f"  Error: {e}")

    total_rows = len(df)

    print(f"Rows: {total_rows}")
    print(f"Variables: {len(df.columns)}")

    # Determine survey/year from filename
    survey = file.stem[:4]

    # Calculate missingness for every variable
    for variable in df.columns:

        mask = missing_mask(df[variable])

        missing_count = int(mask.sum())
        valid_count = total_rows - missing_count

        if total_rows > 0:
            missing_pct = (missing_count / total_rows) * 100
            valid_pct = (valid_count / total_rows) * 100
        else:
            missing_pct = 0
            valid_pct = 0

        missingness_records.append({
            "Survey": survey,
            "File": file.name,
            "Variable": variable,
            "Total Rows": total_rows,
            "Missing Count": missing_count,
            "Valid Count": valid_count,
            "Missing %": round(missing_pct, 2),
            "Valid %": round(valid_pct, 2)
        })


# create a long form report
missingness_df = pd.DataFrame(missingness_records)

# Sort
missingness_df = missingness_df.sort_values(
    by=["Variable", "Survey"]
).reset_index(drop=True)

# create missingness matrix
missingness_matrix = missingness_df.pivot(
    index="Variable",
    columns="Survey",
    values="Missing %"
)

# Make survey columns chronological
survey_columns = sorted(missingness_matrix.columns)

missingness_matrix = missingness_matrix.reindex(
    columns=survey_columns
)

# Add % sign only for display
missingness_matrix_display = missingness_matrix.copy()

for col in missingness_matrix_display.columns:
    missingness_matrix_display[col] = (
        missingness_matrix_display[col]
        .apply(lambda x: f"{x:.2f}%" if pd.notna(x) else "NA")
    )

# create missing count matrix
missing_count_matrix = missingness_df.pivot(
    index="Variable",
    columns="Survey",
    values="Missing Count"
)

missing_count_matrix = missing_count_matrix.reindex(
    columns=survey_columns
)

# create summary by report
survey_summary = (
    missingness_df
    .groupby("Survey")
    .agg(
        Variables=("Variable", "count"),
        Total_Missing_Cells=("Missing Count", "sum")
    )
    .reset_index()
)

# create summary by variable
variable_summary = (
    missingness_df
    .groupby("Variable")
    .agg(
        Surveys=("Survey", "count"),
        Total_Missing_Cells=("Missing Count", "sum")
    )
    .reset_index()
)

# write everything to one excel file
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:

    # Detailed report
    missingness_df.to_excel(
        writer,
        sheet_name="Detailed Report",
        index=False
    )

    # Missing percentage matrix
    missingness_matrix_display.to_excel(
        writer,
        sheet_name="Missing % Matrix"
    )

    # Missing count matrix
    missing_count_matrix.to_excel(
        writer,
        sheet_name="Missing Count Matrix"
    )

    # Survey summary
    survey_summary.to_excel(
        writer,
        sheet_name="Survey Summary",
        index=False
    )

    # Variable summary
    variable_summary.to_excel(
        writer,
        sheet_name="Variable Summary",
        index=False
    )

# finsh
print("\n" + "=" * 70)
print("MISSINGNESS REPORT CREATED")
print("=" * 70)

print(f"\nOutput file:")
print(output_file)

print("\nSheets created:")
print("  1. Detailed Report")
print("  2. Missing % Matrix")
print("  3. Missing Count Matrix")
print("  4. Survey Summary")
print("  5. Variable Summary")

print("\nNo input data was modified.")