"""
Generates a master data-value inventory.
Reads all selected data files.
Uses the first row as variable/column names and extracts all unique observed values for every variable.

Creates a single Excel file containing:
    Survey
    Variable
    Unique_Values
    Number_of_Unique_Values

Also creates a second sheet containing one row per
survey-variable-value combination.
"""

import pandas as pd
from pathlib import Path

# script directory
script_dir = Path(__file__).resolve().parent

# input folder
input_folder = script_dir.parent / "data" / "02_interim" / "03_Data" / "Harmonized_all" / "Household Recode files (xlsx)"

# output folder
output_folder = script_dir.parent / "data" / "02_interim" / "03_Data" / "Harmonized_data_reports"

output_folder.mkdir(parents=True, exist_ok=True)

# read all the data files
files = [
    f for f in input_folder.glob("*.xlsx")
    if not f.name.startswith("~$")
    and not f.name.startswith(".")
]

all_summary = []
all_values = []

# process each survey
for file in files:

    print(f"\nProcessing: {file.name}")

    # Read data
    df = pd.read_excel(file)

    survey = file.stem

    # Process every variable / column
    for variable in df.columns:

        # Get the column
        series = df[variable]

        # Remove missing values
        unique_values = series.dropna().unique()

        # Convert values to a consistent representation
        unique_values = sorted(
            unique_values,
            key=lambda x: str(x)
        )

        # Create comma-separated value list
        value_string = ", ".join(
            str(value)
            for value in unique_values
        )

        # Summary table
        all_summary.append(
            {
                "Survey": survey,
                "Variable": variable,
                "Unique_Values": value_string,
                "Number_of_Unique_Values": len(unique_values)
            }
        )

        # Detailed value table
        for value in unique_values:

            all_values.append(
                {
                    "Survey": survey,
                    "Variable": variable,
                    "Value": value
                }
            )

# CREATE DATAFRAMES
summary = pd.DataFrame(all_summary)

values = pd.DataFrame(all_values)

# SORT
summary = summary.sort_values(
    by=["Variable", "Survey"]
).reset_index(drop=True)

values = values.sort_values(
    by=["Variable", "Survey", "Value"]
).reset_index(drop=True)


# SAVE
output_file = (output_folder / "Master_Data_Mapping(HR).xlsx")

with pd.ExcelWriter(
    output_file,
    engine="openpyxl"
) as writer:

    summary.to_excel(
        writer,
        sheet_name="Summary",
        index=False
    )

    values.to_excel(
        writer,
        sheet_name="Values",
        index=False
    )


print("\nMaster data value inventory saved.")
print(f"File: {output_file}")