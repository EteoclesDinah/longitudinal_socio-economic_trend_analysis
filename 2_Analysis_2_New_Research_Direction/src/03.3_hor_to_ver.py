
import pandas as pd
import re
from pathlib import Path

# ============================================================
# 1. PATHS
# ============================================================

# Script directory
SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_DIR = SCRIPT_DIR.parent

INPUT_FILE = (
    PROJECT_DIR 
    / "data"
    / "02_interim" 
    / "01_Variables" 
    / "Individual Recode files (xlsx)" 
    / "Master_Variable_Mapping_IR.xlsx"
)
OUTPUT_FILE = (
    PROJECT_DIR 
    / "data"
    / "02_interim" 
    / "01_Variables" 
    / "Individual Recode files (xlsx)"
    / "Master_Variable_Mapping_IR_Vertical.xlsx"
)

ID_COLUMNS = ["Domain", "Subdomain", "Label"]

SURVEY_YEARS = ["1996", "2001", "2006", "2011", "2016", "2022"]

YEAR_ORDER = {year: i for i, year in enumerate(SURVEY_YEARS)}


# =====================================================
# CONVERSION FUNCTION
# =====================================================

def convert_horizontal_to_vertical(df):

    df = df.copy()

    df = df.dropna(how="all").dropna(axis=1, how="all")

    # Forward-fill hierarchical categories
    for col in ["Domain", "Subdomain"]:
        if col in df.columns:
            df[col] = df[col].ffill()

    # Identify year-specific columns
    year_columns = []

    for col in df.columns:
        col_name = str(col)

        if any(
            re.search(rf"(?<!\d){year}(?!\d)", col_name)
            for year in SURVEY_YEARS
        ):
            year_columns.append(col)

    if not year_columns:
        raise ValueError("No survey-year columns found.")

    identifier_columns = [
        col for col in ID_COLUMNS if col in df.columns
    ]

    # Convert into long format
    vertical_df = df.melt(
        id_vars=identifier_columns,
        value_vars=year_columns,
        var_name="Source Column",
        value_name="Variable Information"
    )

    # Extract survey year
    vertical_df["Survey Year"] = (
        vertical_df["Source Column"]
        .astype(str)
        .str.extract(r"(1996|2001|2006|2011|2016|2022)")
    )

    # Remove missing and empty values
    vertical_df = vertical_df.dropna(
        subset=["Variable Information", "Survey Year"]
    )

    vertical_df["Variable Information"] = (
        vertical_df["Variable Information"]
        .astype(str)
        .str.strip()
    )

    vertical_df = vertical_df[
        vertical_df["Variable Information"] != ""
    ]

    # Sort by variable first, then survey year
    vertical_df["_year_order"] = (
        vertical_df["Survey Year"].map(YEAR_ORDER)
    )

    sort_columns = [
        col for col in ["Domain", "Subdomain", "Label"]
        if col in vertical_df.columns
    ]

    vertical_df = vertical_df.sort_values(
        by=sort_columns + ["_year_order"],
        kind="stable",
        na_position="last"
    )

    vertical_df = vertical_df.drop(
        columns=["_year_order"]
    )

    # Arrange final columns
    output_columns = (
        identifier_columns
        + ["Survey Year", "Source Column", "Variable Information"]
    )

    return vertical_df[output_columns].reset_index(drop=True)


# =====================================================
# PROCESS ALL SHEETS
# =====================================================

def main():

    excel_file = pd.ExcelFile(INPUT_FILE)

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:

        for sheet_name in excel_file.sheet_names:

            print(f"Processing: {sheet_name}")

            df = pd.read_excel(
                INPUT_FILE,
                sheet_name=sheet_name
            )

            vertical_df = convert_horizontal_to_vertical(df)

            vertical_df.to_excel(
                writer,
                sheet_name=sheet_name[:31],
                index=False
            )

            print(f"Completed: {len(vertical_df)} rows")

    print("\nConversion completed!")
    print(f"Output saved to: {OUTPUT_FILE.resolve()}")


if __name__ == "__main__":
    main()
