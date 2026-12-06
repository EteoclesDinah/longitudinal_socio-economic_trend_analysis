"""
Longitudinal DHS Plot Generation
================================

Creates longitudinal plots for HR and HMR datasets.

Plot rules
----------
Binary:
    Line chart showing BOTH 0 and 1 over time.

All other variable types:
    100% stacked bar chart showing category distributions.

Years:
    1996, 2001, 2006, 2011, 2016, 2022

Variable classification file:
    data/02_interim/02_Lookup/variable_classification.xlsx

Expected classification columns:
    Variable
    Variable type
    Value

Example Value:
    1.0 = Mountain; 2.0 = Hill; 3.0 = Terai

Input:
    data/03_processed/Harmonized_all/
        Household Member Recode files (xlsx)/
        Household Recode files (xlsx)/

Output:
    data/03_processed/Plots/
        HMR/
            Binary/
            Categorical/
            Plot_Data/
        HR/
            Binary/
            Categorical/
            Plot_Data/
"""


from pathlib import Path
import re
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt


# ============================================================
# 1. PROJECT PATHS
# ============================================================

SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_DIR = SCRIPT_DIR.parent

CLASSIFICATION_FILE = ( PROJECT_DIR / "data" / "02_interim" / "02_Lookup" / "variable_classification.xlsx" )

HARMONIZED_ROOT = ( PROJECT_DIR / "data" / "03_processed" / "Harmonized_all" )

HMR_FOLDER = ( HARMONIZED_ROOT / "Household Member Recode files (xlsx)" )

HR_FOLDER = ( HARMONIZED_ROOT / "Household Recode files (xlsx)" )

# Output
PLOT_ROOT = ( PROJECT_DIR / "plots" / "01_exploratory" )

HMR_PLOT_FOLDER = PLOT_ROOT / "HMR"
HR_PLOT_FOLDER = PLOT_ROOT / "HR"


# ============================================================
# 2. SETTINGS
# ============================================================

YEARS = [
    1996,
    2001,
    2006,
    2011,
    2016,
    2022
]

BINARY_TYPE = "Binary"

FIG_WIDTH = 12
FIG_HEIGHT = 6

DPI = 300

DECIMAL_PLACES = 1


# ============================================================
# 3. CREATE OUTPUT FOLDERS
# ============================================================

for folder in [
    HMR_PLOT_FOLDER / "Binary",
    HMR_PLOT_FOLDER / "Categorical",
    HMR_PLOT_FOLDER / "Plot_Data",

    HR_PLOT_FOLDER / "Binary",
    HR_PLOT_FOLDER / "Categorical",
    HR_PLOT_FOLDER / "Plot_Data",
]:
    folder.mkdir(
        parents=True,
        exist_ok=True
    )


# ============================================================
# 4. HELPER FUNCTIONS
# ============================================================

def clean_filename(text):
    """
    Convert a variable name into a safe filename.
    """

    text = str(text)

    text = re.sub(
        r'[\\/:*?"<>|]',
        "",
        text
    )

    text = re.sub(
        r"\s+",
        "_",
        text
    )

    text = re.sub(
        r"_+",
        "_",
        text
    )

    return text.strip("_")


def normalize_column_name(name):
    """
    Normalize column names for matching.
    """

    return (
        str(name)
        .strip()
        .lower()
        .replace("_", " ")
        .replace("-", " ")
    )


def normalize_value(value):
    """
    Normalize numeric category values.

    Examples:
        0.0 -> 0
        1.0 -> 1
        2.0 -> 2
        '1.0' -> 1

    Text values remain text.
    """

    if pd.isna(value):
        return np.nan

    # Numeric values
    if isinstance(
        value,
        (int, float, np.integer, np.floating)
    ):
        if float(value).is_integer():
            return int(value)

        return float(value)

    # Numeric strings
    value_str = str(value).strip()

    try:

        numeric = float(value_str)

        if numeric.is_integer():
            return int(numeric)

        return numeric

    except ValueError:

        return value_str


def format_category_value(value):
    """
    Convert category values into clean display strings.

    1.0 -> 1
    2.0 -> 2
    """

    value = normalize_value(value)

    if pd.isna(value):
        return ""

    return str(value)


# ============================================================
# 5. PARSE VALUE MAPPING
# ============================================================

def parse_value_mapping(value_text):
    """
    Parse the Value column from variable_classification.xlsx.

    Example:

        1.0 = Mountain;
        2.0 = Hill;
        3.0 = Terai

    Returns:

        {
            1: "Mountain",
            2: "Hill",
            3: "Terai"
        }

    Also handles comma-separated mappings.
    """

    mapping = {}

    if pd.isna(value_text):
        return mapping

    text = str(value_text).strip()

    if not text:
        return mapping

    # Split using semicolon
    parts = re.split(
        r";",
        text
    )

    # If semicolon is not present, also support commas
    if len(parts) == 1:
        parts = re.split(
            r",(?=\s*\d)",
            text
        )

    for part in parts:

        part = part.strip()

        if not part:
            continue

        # Match:
        # 1.0 = Mountain
        # 2 = Hill
        # 3.0=Terai

        match = re.match(
            r"^\s*([+-]?\d+(?:\.\d+)?)\s*=\s*(.+?)\s*$",
            part
        )

        if not match:
            continue

        raw_code = match.group(1)
        label = match.group(2).strip()

        try:

            numeric_code = float(raw_code)

            if numeric_code.is_integer():
                code = int(numeric_code)
            else:
                code = numeric_code

        except ValueError:

            code = raw_code

        mapping[code] = label

    return mapping


# ============================================================
# 6. FIND DATASET COLUMN
# ============================================================

def find_variable_column(
    df,
    variable_name
):
    """
    Find the dataset column corresponding to the standardized variable name.
    """

    target = normalize_column_name(
        variable_name
    )

    normalized_columns = {
        normalize_column_name(column): column
        for column in df.columns
    }

    # Exact match
    if target in normalized_columns:

        return normalized_columns[target]

    # Substring match
    for normalized, original in normalized_columns.items():

        if target in normalized:

            return original

    return None


# ============================================================
# 7. FIND SURVEY FILE
# ============================================================

def find_year_file(
    folder,
    year
):
    """
    Find Excel file corresponding to a survey year.
    """

    if not folder.exists():
        return None

    files = [
        f
        for f in folder.glob("*.xlsx")
        if not f.name.startswith("~$")
    ]

    pattern = re.compile(
        rf"(?<!\d){year}(?!\d)"
    )

    matches = [
        f
        for f in files
        if pattern.search(f.name)
    ]

    if not matches:
        return None

    return sorted(matches)[0]


# ============================================================
# 8. CALCULATE BINARY PERCENTAGES
# ============================================================

def calculate_binary_percentages(series):
    """
    Calculate percentage for BOTH binary values:
        0
        1
    0.0 and 0 are treated as the same.
    1.0 and 1 are treated as the same.
    Returns:
        {
            0: percentage,
            1: percentage
        }
    """

    # Normalize values
    normalized = (
        series
        .dropna()
        .apply(normalize_value)
    )

    if normalized.empty:

        return {
            0: np.nan,
            1: np.nan
        }

    # Explicitly convert numeric binary values
    numeric = pd.to_numeric(
        normalized,
        errors="coerce"
    )

    percentages = {}

    for value in [0, 1]:

        valid = numeric.dropna()

        if len(valid) == 0:

            percentages[value] = np.nan

        else:

            percentages[value] = (
                (valid == value).mean()
                * 100
            )

    return percentages


# ============================================================
# 9. CALCULATE CATEGORICAL PERCENTAGES
# ============================================================

def calculate_category_percentages(series):
    """
    Calculate percentage distribution of categories.

    Numeric values are normalized so that:

        1
        1.0

    become the same category.
    """

    normalized = (
        series
        .dropna()
        .apply(normalize_value)
    )

    if normalized.empty:

        return pd.Series(
            dtype=float
        )

    percentages = (
        normalized
        .value_counts(
            normalize=True
        )
        .mul(100)
    )

    return percentages


# ============================================================
# 10. LOAD CLASSIFICATION FILE
# ============================================================

print("=" * 70)
print("LOADING VARIABLE CLASSIFICATION")
print("=" * 70)

classification = pd.read_excel(
    CLASSIFICATION_FILE
)

classification.columns = [
    str(column).strip()
    for column in classification.columns
]

required_columns = {
    "Variable",
    "Variable type",
    "Value"
}

missing_columns = (
    required_columns
    - set(classification.columns)
)

if missing_columns:

    raise ValueError(
        "The following required columns are missing "
        f"from variable_classification.xlsx: "
        f"{missing_columns}"
    )

classification = classification[
    [
        "Variable",
        "Variable type",
        "Value"
    ]
].copy()

classification["Variable"] = (
    classification["Variable"]
    .astype(str)
    .str.strip()
)

classification["Variable type"] = (
    classification["Variable type"]
    .astype(str)
    .str.strip()
)

# Parse Value column
classification["Value Mapping"] = (
    classification["Value"]
    .apply(parse_value_mapping)
)

print(
    f"Variables found: "
    f"{len(classification)}"
)

print()

print(
    classification[
        "Variable type"
    ].value_counts()
)

print()


# ============================================================
# 11. PROCESS DATASET
# ============================================================

def process_dataset(
    dataset_name,
    data_folder,
    plot_folder
):

    print()
    print("=" * 70)
    print(
        f"PROCESSING: {dataset_name}"
    )
    print("=" * 70)

    # --------------------------------------------------------
    # Load survey data
    # --------------------------------------------------------

    yearly_data = {}

    for year in YEARS:

        file_path = find_year_file(
            data_folder,
            year
        )

        if file_path is None:

            print(
                f"[WARNING] No file found for {year}"
            )

            continue

        print(
            f"[{year}] Reading "
            f"{file_path.name}"
        )

        try:

            df = pd.read_excel(
                file_path
            )

            yearly_data[year] = df

            print(
                f"       Rows: {len(df):,}"
            )

        except Exception as error:

            print(
                f"[ERROR] Could not read "
                f"{file_path.name}: {error}"
            )

    if not yearly_data:

        print(
            f"[ERROR] No data found "
            f"for {dataset_name}"
        )

        return

    # ========================================================
    # PROCESS EACH VARIABLE
    # ========================================================

    for _, row in classification.iterrows():

        variable = row["Variable"]

        variable_type = (
            row["Variable type"]
        )

        value_mapping = (
            row["Value Mapping"]
        )

        print()
        print(
            f"Processing: {variable} "
            f"[{variable_type}]"
        )

        # ====================================================
        # BINARY VARIABLE
        # ====================================================

        if variable_type == BINARY_TYPE:

            binary_results = []

            for year in YEARS:

                if year not in yearly_data:

                    continue

                df = yearly_data[year]

                column = find_variable_column(
                    df,
                    variable
                )

                if column is None:

                    print(
                        f"   [WARNING] {variable} "
                        f"not found in {year}"
                    )

                    binary_results.append({
                        "Year": year,
                        "0": np.nan,
                        "1": np.nan
                    })

                    continue

                percentages = (
                    calculate_binary_percentages(
                        df[column]
                    )
                )

                binary_results.append({
                    "Year": year,
                    "0": percentages[0],
                    "1": percentages[1]
                })

            result_df = pd.DataFrame( binary_results )

            # ------------------------------------------------
            # Save data used for plot
            # ------------------------------------------------

            data_filename = (
                clean_filename(variable)
                + "_plot_data.xlsx"
            )

            result_df.to_excel(
                plot_folder
                / "Plot_Data"
                / data_filename,
                index=False
            )

            # ------------------------------------------------
            # Create binary line chart
            # ------------------------------------------------

            plt.figure(
                figsize=(
                    FIG_WIDTH,
                    FIG_HEIGHT
                )
            )

            plt.plot(
                result_df["Year"],
                result_df["0"],
                marker="o",
                linewidth=2,
                label="No"
            )

            plt.plot(
                result_df["Year"],
                result_df["1"],
                marker="o",
                linewidth=2,
                label="Yes"
            )

            # Add labels
            for _, point in result_df.iterrows():

                if pd.notna(point["0"]):

                    plt.text(
                        point["Year"],
                        point["0"],
                        f'{point["0"]:.1f}%',
                        ha="center",
                        va="bottom",
                        fontsize=9
                    )

                if pd.notna(point["1"]):

                    plt.text(
                        point["Year"],
                        point["1"],
                        f'{point["1"]:.1f}%',
                        ha="center",
                        va="bottom",
                        fontsize=9
                    )

            plt.title(
                f"{variable}\n"
                f"{dataset_name} (1996–2022)"
            )

            plt.xlabel(
                "Survey Year"
            )

            plt.ylabel(
                "Percentage (%)"
            )

            plt.xticks(
                YEARS
            )

            plt.ylim(
                0,
                100
            )

            plt.grid(
                axis="y",
                alpha=0.3
            )

            plt.legend(
                title=variable
            )

            plt.tight_layout()

            output_path = (
                plot_folder
                / "Binary"
                / (
                    clean_filename(variable)
                    + ".png"
                )
            )

            plt.savefig(
                output_path,
                dpi=DPI,
                bbox_inches="tight"
            )

            plt.close()

            print(
                f"   Saved: {output_path.name}"
            )

        # ====================================================
        # CATEGORICAL / ORDINAL / DEMOGRAPHIC / SPECIAL
        # ====================================================

        else:

            all_years = {}

            for year in YEARS:

                if year not in yearly_data:

                    continue

                df = yearly_data[year]

                column = find_variable_column(
                    df,
                    variable
                )

                if column is None:

                    print(
                        f"   [WARNING] {variable} "
                        f"not found in {year}"
                    )

                    continue

                percentages = (
                    calculate_category_percentages(
                        df[column]
                    )
                )

                all_years[year] = percentages

            if not all_years:

                print(
                    f"   [WARNING] No data available "
                    f"for {variable}"
                )

                continue

            # ------------------------------------------------
            # Get all categories
            # ------------------------------------------------

            categories = sorted(
                set(
                    category
                    for percentages
                    in all_years.values()
                    for category
                    in percentages.index
                ),
                key=lambda x: (
                    isinstance(x, str),
                    x
                )
            )

            # ------------------------------------------------
            # Create percentage dataframe
            # ------------------------------------------------

            plot_data = pd.DataFrame(
                0.0,
                index=YEARS,
                columns=categories
            )

            for year, percentages in all_years.items():

                for category, percentage in (
                    percentages.items()
                ):

                    plot_data.loc[
                        year,
                        category
                    ] = percentage

            # ------------------------------------------------
            # Replace codes with labels
            # ------------------------------------------------

            renamed_columns = []

            for category in plot_data.columns:

                normalized_category = (
                    normalize_value(category)
                )

                if normalized_category in value_mapping:

                    label = value_mapping[
                        normalized_category
                    ]

                    renamed_columns.append(
                        label
                    )

                else:

                    # If no mapping exists,
                    # retain the original value.
                    renamed_columns.append(
                        format_category_value(
                            category
                        )
                    )

            plot_data.columns = (
                renamed_columns
            )

            # ------------------------------------------------
            # Save plot data
            # ------------------------------------------------

            data_filename = (
                clean_filename(variable)
                + "_plot_data.xlsx"
            )

            plot_data.reset_index(
                names="Year"
            ).to_excel(
                plot_folder
                / "Plot_Data"
                / data_filename,
                index=False
            )

            # ------------------------------------------------
            # Create stacked bar chart
            # ------------------------------------------------

            ax = plot_data.plot(
                kind="bar",
                stacked=True,
                figsize=(
                    FIG_WIDTH,
                    FIG_HEIGHT
                ),
                width=0.75
            )

            plt.title(
                f"{variable}\n"
                f"{dataset_name} (1996–2022)"
            )

            plt.xlabel(
                "Survey Year"
            )

            plt.ylabel(
                "Percentage (%)"
            )

            plt.xticks(
                rotation=0
            )

            plt.ylim(
                0,
                100
            )

            plt.legend(
                title=variable,
                bbox_to_anchor=(
                    1.02,
                    1
                ),
                loc="upper left"
            )

            plt.grid(
                axis="y",
                alpha=0.3
            )

            plt.tight_layout()

            output_path = (
                plot_folder
                / "Categorical"
                / (
                    clean_filename(variable)
                    + ".png"
                )
            )

            plt.savefig(
                output_path,
                dpi=DPI,
                bbox_inches="tight"
            )

            plt.close()

            print(
                f"   Saved: {output_path.name}"
            )


# ============================================================
# 12. PROCESS HMR
# ============================================================

process_dataset(
    dataset_name="Household Member Recode",
    data_folder=HMR_FOLDER,
    plot_folder=HMR_PLOT_FOLDER
)


# ============================================================
# 13. PROCESS HR
# ============================================================

process_dataset(
    dataset_name="Household Recode",
    data_folder=HR_FOLDER,
    plot_folder=HR_PLOT_FOLDER
)


# ============================================================
# 14. FINISHED
# ============================================================

print()
print("=" * 70)
print("PLOT GENERATION COMPLETE")
print("=" * 70)

print()
print(
    f"HMR plots saved to:\n"
    f"{HMR_PLOT_FOLDER}"
)

print()
print(
    f"HR plots saved to:\n"
    f"{HR_PLOT_FOLDER}"
)

print()
print("Done.")