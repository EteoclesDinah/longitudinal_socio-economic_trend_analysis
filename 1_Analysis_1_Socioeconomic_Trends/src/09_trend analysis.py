from pathlib import Path
import pandas as pd
import numpy as np
import re
import warnings
from openpyxl.styles import Font

warnings.filterwarnings("ignore")


# ============================================================
# 1. PROJECT PATHS
# ============================================================

SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_DIR = SCRIPT_DIR.parent

# ------------------------------------------------------------
# Master variable classification
# ------------------------------------------------------------

CLASSIFICATION_FILE = ( PROJECT_DIR / "data" / "02_interim" / "02_Lookup" / "variable_classification.xlsx" )

# ------------------------------------------------------------
# Harmonized data
# ------------------------------------------------------------

HARMONIZED_ROOT = ( PROJECT_DIR / "data" / "03_processed" / "Harmonized_all" )

HMR_FOLDER = ( HARMONIZED_ROOT / "Household Member Recode files (xlsx)" )

HR_FOLDER = ( HARMONIZED_ROOT / "Household Recode files (xlsx)" )

# ------------------------------------------------------------
# Output
# ------------------------------------------------------------

OUTPUT_ROOT = ( PROJECT_DIR  / "reports" / "01_exploratory" / "Trend_Analysis" )

OUTPUT_ROOT.mkdir(
    parents=True,
    exist_ok=True
)


# ============================================================
# 2. SETTINGS
# ============================================================

# Toilet facility is currently treated as nominal because
# its numerical codes are category identifiers rather than
# an ordered scale.
TOILET_VARIABLE = "Type of toilet facility"

# Labels that should not be treated as substantive values
SPECIAL_LABEL_WORDS = [
    "dk",
    "don't know",
    "dont know",
    "do not know",
    "unknown",
    "missing",
    "not applicable",
    "not stated",
    "not reported"
]


# ============================================================
# 3. GENERAL HELPER FUNCTIONS
# ============================================================

def clean_text(value):
    if pd.isna(value):
        return ""

    return str(value).strip()


def normalize_text(value):
    return re.sub(
        r"\s+",
        " ",
        clean_text(value)
    ).strip().lower()


def extract_year(filename):
    match = re.search(
        r"(19|20)\d{2}",
        filename
    )

    if match:
        return int(match.group())

    return None


def find_excel_files(folder):

    if not folder.exists():
        print(f"WARNING: Folder not found: {folder}")
        return []

    files = [
        f for f in folder.glob("*.xlsx")
        if not f.name.startswith("~$")
    ]

    files.sort(
        key=lambda f: (
            extract_year(f.name)
            if extract_year(f.name) is not None
            else 9999
        )
    )

    return files


def safe_numeric(series):
    return pd.to_numeric(
        series,
        errors="coerce"
    )


def parse_value_labels(value_string):

    labels = {}

    if pd.isna(value_string):
        return labels

    text = str(value_string).strip()

    if not text:
        return labels

    parts = re.split(
        r";\s*",
        text
    )

    for part in parts:

        match = re.match(
            r"^\s*(-?\d+(?:\.\d+)?)\s*=\s*(.*?)\s*$",
            part
        )

        if not match:
            continue

        code_text = match.group(1)
        label = match.group(2).strip()

        try:

            code = float(code_text)

            if code.is_integer():
                code = int(code)

            labels[code] = label

        except ValueError:
            pass

    return labels


def is_special_label(label):

    label = normalize_text(label)

    for word in SPECIAL_LABEL_WORDS:

        if label == word:
            return True

    return False


def get_label(code, labels):

    if pd.isna(code):
        return "Missing"

    try:

        numeric_code = float(code)

        if numeric_code.is_integer():
            numeric_code = int(numeric_code)

        if numeric_code in labels:
            return labels[numeric_code]

    except Exception:
        pass

    return str(code)


def percent_change(first, last):

    if pd.isna(first) or pd.isna(last):
        return np.nan

    if first == 0:
        return np.nan

    return (
        (last - first)
        / abs(first)
        * 100
    )


def direction(change):

    if pd.isna(change):
        return "Not available"

    if change > 0:
        return "Increasing"

    if change < 0:
        return "Decreasing"

    return "No change"


def safe_sheet_name(name, used_names):

    # Excel sheet maximum = 31 characters
    base = re.sub(
        r"[\[\]\:\*\?\/\\]",
        "_",
        str(name)
    )

    base = base[:31]

    if not base:
        base = "Variable"

    sheet_name = base
    counter = 1

    while sheet_name in used_names:

        suffix = f"_{counter}"

        sheet_name = (
            base[:31 - len(suffix)]
            + suffix
        )

        counter += 1

    used_names.add(sheet_name)

    return sheet_name


# ============================================================
# 4. LOAD MASTER CLASSIFICATION
# ============================================================

print("=" * 80)
print("LOADING VARIABLE CLASSIFICATION")
print("=" * 80)

if not CLASSIFICATION_FILE.exists():

    raise FileNotFoundError(
        f"Variable classification file not found:\n"
        f"{CLASSIFICATION_FILE}"
    )

classification = pd.read_excel(
    CLASSIFICATION_FILE
)

classification.columns = [
    clean_text(c)
    for c in classification.columns
]

required_columns = [
    "Variable",
    "Variable type",
    "Value"
]

missing_columns = [
    c for c in required_columns
    if c not in classification.columns
]

if missing_columns:

    raise ValueError(
        "Missing columns in variable_classification.xlsx: "
        + str(missing_columns)
    )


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

classification["Value"] = (
    classification["Value"]
    .fillna("")
    .astype(str)
    .str.strip()
)

classification["Variable_key"] = (
    classification["Variable"]
    .map(normalize_text)
)

classification["Value_labels"] = (
    classification["Value"]
    .map(parse_value_labels)
)

# Keep first definition if duplicates exist
classification = (
    classification
    .drop_duplicates(
        subset="Variable_key",
        keep="first"
    )
    .reset_index(drop=True)
)

print(
    f"Variables in master table: "
    f"{len(classification)}"
)


# ============================================================
# 5. PROCESS ONE DATASET
# ============================================================

def process_dataset(
    data_folder,
    dataset_name
):

    print("\n")
    print("=" * 80)
    print(f"PROCESSING {dataset_name}")
    print("=" * 80)

    files = find_excel_files(
        data_folder
    )

    if not files:

        print(
            f"No Excel files found in:\n"
            f"{data_folder}"
        )

        return None

    print(
        f"Survey files found: {len(files)}"
    )

    # --------------------------------------------------------
    # Read every survey into memory
    # --------------------------------------------------------

    survey_data = {}

    for file in files:

        year = extract_year(
            file.name
        )

        if year is None:

            print(
                f"WARNING: Could not determine "
                f"year from {file.name}"
            )

            continue

        print(
            f"Reading {year}: {file.name}"
        )

        try:

            df = pd.read_excel(
                file
            )

            survey_data[year] = df

        except Exception as e:

            print(
                f"ERROR reading {file.name}: "
                f"{e}"
            )

    if not survey_data:
        return None

    years = sorted(
        survey_data.keys()
    )

    # --------------------------------------------------------
    # Output folder
    # --------------------------------------------------------

    dataset_output = ( OUTPUT_ROOT / dataset_name )

    dataset_output.mkdir(
        parents=True,
        exist_ok=True
    )

    workbook_file = (
        dataset_output
        / f"{dataset_name}_trend_analysis.xlsx"
    )

    # --------------------------------------------------------
    # Summary containers
    # --------------------------------------------------------

    trend_summary_rows = []

    annual_summary_rows = []

    missingness_rows = []

    # --------------------------------------------------------
    # Excel writer
    # --------------------------------------------------------

    with pd.ExcelWriter(
        workbook_file,
        engine="openpyxl"
    ) as writer:

        used_sheet_names = set()

        # ====================================================
        # PROCESS EVERY VARIABLE
        # ====================================================

        for _, meta in classification.iterrows():

            variable = meta["Variable"]

            variable_type = (
                meta["Variable type"]
            )

            labels = (
                meta["Value_labels"]
            )

            variable_key = (
                meta["Variable_key"]
            )

            print(
                f"  Analyzing: {variable}"
            )

            # ------------------------------------------------
            # Determine effective type
            # ------------------------------------------------

            effective_type = (
                normalize_text(variable_type)
            )

            # Toilet facility currently treated as nominal
            if (
                normalize_text(variable)
                ==
                normalize_text(TOILET_VARIABLE)
            ):

                effective_type = (
                    "categorical nominal"
                )

            # ------------------------------------------------
            # Yearly category percentage table
            # ------------------------------------------------

            yearly_distribution = []

            # ------------------------------------------------
            # Yearly numeric statistics
            # ------------------------------------------------

            yearly_numeric_stats = []

            # ------------------------------------------------
            # Overall observations
            # ------------------------------------------------

            total_observations = 0
            total_missing = 0

            # ------------------------------------------------
            # Process every year
            # ------------------------------------------------

            for year in years:

                df = survey_data[year]

                column_lookup = {
                    normalize_text(col): col
                    for col in df.columns
                }

                if (
                    variable_key
                    not in column_lookup
                ):

                    # Variable unavailable this year
                    continue

                actual_column = (
                    column_lookup[
                        variable_key
                    ]
                )

                series = df[
                    actual_column
                ]

                n_total = len(series)

                missing = (
                    series.isna().sum()
                )

                total_observations += (
                    n_total
                )

                total_missing += (
                    missing
                )

                nonmissing = (
                    series.dropna()
                )

                # ------------------------------------------------
                # Numeric version
                # ------------------------------------------------

                numeric = safe_numeric(
                    series
                )

                # =================================================
                # CATEGORY DISTRIBUTION
                # =================================================

                if labels:

                    row = {
                        "Year": year
                    }

                    valid_for_percentage = (
                        numeric.dropna()
                    )

                    # For ordinal variables, exclude
                    # DK/special categories from denominator
                    if (
                        effective_type
                        in [
                            "categorical ordinal",
                            "ordinal"
                        ]
                    ):

                        valid_codes = []

                        for code, label in labels.items():

                            if not is_special_label(
                                label
                            ):

                                valid_codes.append(
                                    float(code)
                                )

                        if valid_codes:

                            valid_for_percentage = (
                                numeric[
                                    numeric.isin(
                                        valid_codes
                                    )
                                ]
                            )

                    denominator = len(
                        valid_for_percentage
                    )

                    # --------------------------------------------
                    # Every category
                    # --------------------------------------------

                    for code, label in labels.items():

                        count = (
                            numeric
                            == float(code)
                        ).sum()

                        percentage = (
                            count
                            / denominator
                            * 100
                            if denominator > 0
                            else np.nan
                        )

                        row[label] = percentage

                    yearly_distribution.append(
                        row
                    )

                # =================================================
                # NUMERIC STATISTICS
                # =================================================

                numeric_valid = (
                    numeric.dropna()
                )

                # For ordinal variables exclude
                # DK and other special categories
                if (
                    effective_type
                    in [
                        "categorical ordinal",
                        "ordinal"
                    ]
                ):

                    valid_codes = []

                    for code, label in labels.items():

                        if not is_special_label(
                            label
                        ):

                            valid_codes.append(
                                float(code)
                            )

                    if valid_codes:

                        numeric_valid = (
                            numeric[
                                numeric.isin(
                                    valid_codes
                                )
                            ]
                            .dropna()
                        )

                if len(numeric_valid) > 0:

                    mean_value = (
                        numeric_valid.mean()
                    )

                    std_value = (
                        numeric_valid.std()
                    )

                    q1 = (
                        numeric_valid.quantile(
                            0.25
                        )
                    )

                    q3 = (
                        numeric_valid.quantile(
                            0.75
                        )
                    )

                    median = (
                        numeric_valid.median()
                    )

                    min_value = (
                        numeric_valid.min()
                    )

                    max_value = (
                        numeric_valid.max()
                    )

                else:

                    mean_value = np.nan
                    std_value = np.nan
                    q1 = np.nan
                    q3 = np.nan
                    median = np.nan
                    min_value = np.nan
                    max_value = np.nan

                yearly_numeric_stats.append({

                    "Year": year,

                    "Total N": n_total,

                    "Missing N": missing,

                    "Missing %": (
                        missing
                        / n_total
                        * 100
                        if n_total > 0
                        else np.nan
                    ),

                    "Valid N": len(
                        numeric_valid
                    ),

                    "Mean": mean_value,

                    "Standard Deviation": std_value,

                    "Median": median,

                    "Q1": q1,

                    "Q3": q3,

                    "Minimum": min_value,

                    "Maximum": max_value
                })

                # Missingness record
                missingness_rows.append({

                    "Dataset": dataset_name,

                    "Variable": variable,

                    "Variable type": variable_type,

                    "Year": year,

                    "Total N": n_total,

                    "Missing N": missing,

                    "Valid N": (
                        n_total - missing
                    ),

                    "Missing %": (
                        missing
                        / n_total
                        * 100
                        if n_total > 0
                        else np.nan
                    )
                })

            # ====================================================
            # IF VARIABLE DOES NOT EXIST IN ANY YEAR
            # ====================================================

            if not yearly_numeric_stats:

                continue

            # ====================================================
            # DATAFRAMES FOR THIS VARIABLE
            # ====================================================

            distribution_df = (
                pd.DataFrame(
                    yearly_distribution
                )
            )

            numeric_stats_df = (
                pd.DataFrame(
                    yearly_numeric_stats
                )
            )

            # ====================================================
            # FIRST / LAST STATISTICS
            # ====================================================
            # Use the first and last year with ACTUAL usable data
            # for this variable.
            #
            # A variable may have a column in a survey but contain
            # only missing/unusable values. Such a year should NOT
            # be treated as the first available year.
            # ====================================================

            usable_numeric_stats = (
                numeric_stats_df[
                    numeric_stats_df["Valid N"] > 0
                ]
                .sort_values("Year")
                .reset_index(drop=True)
            )

            if usable_numeric_stats.empty:
                continue

            first_row = (
                usable_numeric_stats.iloc[0]
            )

            last_row = (
                usable_numeric_stats.iloc[-1]
            )

            first_year = int(
                first_row["Year"]
            )

            last_year = int(
                last_row["Year"]
            )

            first_mean = (
                first_row["Mean"]
            )

            last_mean = (
                last_row["Mean"]
            )

            absolute_change = (
                last_mean - first_mean
                if (
                    pd.notna(first_mean)
                    and pd.notna(last_mean)
                )
                else np.nan
            )

            relative_change = (
                percent_change(
                    first_mean,
                    last_mean
                )
            )

            mean_direction = direction(
                absolute_change
            )

            # ====================================================
            # AVERAGE PERCENTAGE
            # ====================================================

            average_percentage = np.nan

            if not distribution_df.empty:

                percentage_values = (
                    distribution_df
                    .drop(columns=["Year"])
                    .values
                    .flatten()
                )

                percentage_values = (
                    pd.Series(
                        percentage_values
                    )
                    .dropna()
                )

                if len(
                    percentage_values
                ):

                    average_percentage = (
                        percentage_values.mean()
                    )

            # ====================================================
            # OVERALL STATISTICS
            # ====================================================

            overall_mean = (
                numeric_stats_df["Mean"]
                .mean()
            )

            overall_std = (
                numeric_stats_df[
                    "Standard Deviation"
                ].mean()
            )

            overall_q1 = (
                numeric_stats_df["Q1"]
                .mean()
            )

            overall_q3 = (
                numeric_stats_df["Q3"]
                .mean()
            )

            overall_missing = (
                sum(
                    r["Missing N"]
                    for r in missingness_rows
                    if (
                        r["Dataset"]
                        == dataset_name
                        and r["Variable"]
                        == variable
                    )
                )
            )

            overall_total = (
                sum(
                    r["Total N"]
                    for r in missingness_rows
                    if (
                        r["Dataset"]
                        == dataset_name
                        and r["Variable"]
                        == variable
                    )
                )
            )

            overall_missing_pct = (
                overall_missing
                / overall_total
                * 100
                if overall_total > 0
                else np.nan
            )

            # ====================================================
            # BINARY-SPECIFIC TREND
            # ====================================================

            yes_first = np.nan
            yes_last = np.nan
            pp_change = np.nan
            binary_relative_change = np.nan
            binary_direction = "Not applicable"

            if (
                effective_type
                == "binary"
                and not distribution_df.empty
            ):

                # Find label corresponding to 1
                yes_label = None

                for code, label in labels.items():

                    if float(code) == 1:

                        yes_label = label
                        break

                if (
                    yes_label
                    and yes_label
                    in distribution_df.columns
                ):

                    yes_first = (
                        distribution_df
                        .sort_values("Year")
                        .iloc[0][yes_label]
                    )

                    yes_last = (
                        distribution_df
                        .sort_values("Year")
                        .iloc[-1][yes_label]
                    )

                    pp_change = (
                        yes_last
                        - yes_first
                    )

                    binary_relative_change = (
                        percent_change(
                            yes_first,
                            yes_last
                        )
                    )

                    binary_direction = (
                        direction(
                            pp_change
                        )
                    )

            # ====================================================
            # CATEGORY FIRST/LAST CHANGES
            # ====================================================

            category_change_rows = []

            if not distribution_df.empty:

                # ------------------------------------------------
                # Keep only years where the variable actually has
                # usable category percentages.
                #
                # This removes years where the variable column
                # exists but all category percentages are NaN.
                # ------------------------------------------------

                category_columns = [
                    column
                    for column in distribution_df.columns
                    if column != "Year"
                ]

                usable_distribution = (
                    distribution_df[
                        distribution_df[
                            category_columns
                        ]
                        .notna()
                        .any(axis=1)
                    ]
                    .sort_values("Year")
                    .reset_index(drop=True)
                )

                if not usable_distribution.empty:

                    first_distribution = (
                        usable_distribution.iloc[0]
                    )

                    last_distribution = (
                        usable_distribution.iloc[-1]
                    )

                    category_first_year = int(
                        first_distribution["Year"]
                    )

                    category_last_year = int(
                        last_distribution["Year"]
                    )

                    for column in category_columns:

                        first_pct = (
                            first_distribution[column]
                        )

                        last_pct = (
                            last_distribution[column]
                        )

                        change_pp = (
                            last_pct - first_pct
                            if (
                                pd.notna(first_pct)
                                and pd.notna(last_pct)
                            )
                            else np.nan
                        )

                        category_change_rows.append({

                            "Category": column,

                            f"{category_first_year} %":
                                first_pct,

                            f"{category_last_year} %":
                                last_pct,

                            "Percentage-point change":
                                change_pp,

                            "Relative % change":
                                percent_change(
                                    first_pct,
                                    last_pct
                                ),

                            "Direction":
                                direction(
                                    change_pp
                                )
                        })

            category_changes_df = (
                pd.DataFrame(
                    category_change_rows
                )
            )

            # ====================================================
            # TREND SUMMARY RECORD
            # ====================================================

            trend_summary_rows.append({

                "Dataset": dataset_name,

                "Variable": variable,

                "Variable type": variable_type,

                "First Year": first_year,

                "Last Year": last_year,

                "Total N": overall_total,

                "Total Missing N":
                    overall_missing,

                "Overall Missing %":
                    overall_missing_pct,

                "Mean":
                    overall_mean,

                "Standard Deviation":
                    overall_std,

                "Q1":
                    overall_q1,

                "Q3":
                    overall_q3,

                "Average Percentage":
                    average_percentage,

                "First Mean":
                    first_mean,

                "Last Mean":
                    last_mean,

                "Absolute Change":
                    absolute_change,

                "Percentage Change":
                    relative_change,

                "Direction":
                    mean_direction,

                "First % (Binary Yes)":
                    yes_first,

                "Last % (Binary Yes)":
                    yes_last,

                "Binary PP Change":
                    pp_change,

                "Binary Relative % Change":
                    binary_relative_change,

                "Binary Direction":
                    binary_direction
            })

            # ====================================================
            # CREATE VARIABLE SHEET
            # ====================================================

            sheet_name = safe_sheet_name(
                variable,
                used_sheet_names
            )

            # ----------------------------------------------------
            # Write percentage and numbers tables side-by-side
            # ----------------------------------------------------

            start_row = 0

            if not distribution_df.empty:

                # =================================================
                # CREATE NUMBERS TABLE
                # =================================================

                numbers_distribution = []

                for year in distribution_df["Year"]:

                    df_year = survey_data[year]

                    column_lookup = {
                        normalize_text(col): col
                        for col in df_year.columns
                    }

                    # Variable should exist because this year is
                    # already present in distribution_df
                    if variable_key not in column_lookup:
                        continue

                    actual_column = (
                        column_lookup[variable_key]
                    )

                    series = safe_numeric(
                        df_year[actual_column]
                    )

                    number_row = {
                        "Year": year
                    }

                    # Same category labels as percentage table
                    for code, label in labels.items():

                        count = (
                            series
                            == float(code)
                        ).sum()

                        number_row[label] = count

                    numbers_distribution.append(
                        number_row
                    )

                numbers_distribution_df = pd.DataFrame(
                    numbers_distribution
                )

                # =================================================
                # WRITE PERCENTAGE TABLE FIRST
                # This creates the worksheet.
                # =================================================

                distribution_df.to_excel(
                    writer,
                    sheet_name=sheet_name,
                    index=False,
                    startrow=start_row + 1,
                    startcol=0
                )

                # Now the worksheet exists
                ws = writer.sheets[sheet_name]

                # =================================================
                # NUMBERS TABLE POSITION
                # =================================================

                numbers_start_col = (
                    len(distribution_df.columns) + 3
                )

                # =================================================
                # WRITE SECTION HEADERS
                # =================================================

                ws.cell(
                    row=start_row + 1,
                    column=1,
                    value="Percentage (%)"
                ).font = Font(bold=True)

                ws.cell(
                    row=start_row + 1,
                    column=numbers_start_col,
                    value="Numbers"
                ).font = Font(bold=True)

                # =================================================
                # WRITE NUMBERS TABLE
                # =================================================

                numbers_distribution_df.to_excel(
                    writer,
                    sheet_name=sheet_name,
                    index=False,
                    startrow=start_row + 1,
                    startcol=numbers_start_col - 1
                )

                # Move down after the two side-by-side tables
                start_row += (
                    max(
                        len(distribution_df),
                        len(numbers_distribution_df)
                    )
                    + 5
                )

            # ----------------------------------------------------
            # Write category change table
            # ----------------------------------------------------

            if not category_changes_df.empty:

                category_changes_df.to_excel(
                    writer,
                    sheet_name=sheet_name,
                    index=False,
                    startrow=start_row
                )

                start_row += (
                    len(category_changes_df)
                    + 3
                )

            # ----------------------------------------------------
            # Write yearly statistics
            # ----------------------------------------------------

            yearly_stats_start = start_row

            numeric_stats_df.to_excel(
                writer,
                sheet_name=sheet_name,
                index=False,
                startrow=yearly_stats_start
            )

            start_row += (
                len(numeric_stats_df)
                + 3
            )

            # ----------------------------------------------------
            # Overall statistics table
            # ----------------------------------------------------

            overall_stats = pd.DataFrame({

                "Statistic": [

                    "Dataset",

                    "Variable",

                    "Variable type",

                    "First year",

                    "Last year",

                    "Total observations",

                    "Total missing",

                    "Missing %",

                    "Mean",

                    "Standard deviation",

                    "Q1",

                    "Q3",

                    "Average percentage",

                    "First mean",

                    "Last mean",

                    "Absolute change",

                    "Percentage change",

                    "Direction",

                    "First % (Binary Yes)",

                    "Last % (Binary Yes)",

                    "Binary percentage-point change",

                    "Binary relative % change",

                    "Binary direction"
                ],

                "Value": [

                    dataset_name,

                    variable,

                    variable_type,

                    first_year,

                    last_year,

                    overall_total,

                    overall_missing,

                    overall_missing_pct,

                    overall_mean,

                    overall_std,

                    overall_q1,

                    overall_q3,

                    average_percentage,

                    first_mean,

                    last_mean,

                    absolute_change,

                    relative_change,

                    mean_direction,

                    yes_first,

                    yes_last,

                    pp_change,

                    binary_relative_change,

                    binary_direction
                ]
            })

            overall_stats.to_excel(
                writer,
                sheet_name=sheet_name,
                index=False,
                startrow=start_row
            )

        # ========================================================
        # SUMMARY SHEETS
        # ========================================================

        trend_summary_df = (
            pd.DataFrame(
                trend_summary_rows
            )
        )

        missingness_df = (
            pd.DataFrame(
                missingness_rows
            )
        )

        trend_summary_df.to_excel(
            writer,
            sheet_name="Trend Summary",
            index=False
        )

        missingness_df.to_excel(
            writer,
            sheet_name="Missingness Summary",
            index=False
        )

    # ========================================================
    # SAVE SUMMARY XLSX FILES
    # ========================================================

    trend_summary_df.to_excel(
        dataset_output
        / f"{dataset_name}_trend_summary.xlsx",
        index=False
    )

    missingness_df.to_excel(
        dataset_output
        / f"{dataset_name}_missingness.xlsx",
        index=False
    )

    print()
    print(
        f"{dataset_name} completed."
    )

    print(
        f"Workbook:\n{workbook_file}"
    )

    print(
        f"Variable sheets: "
        f"{len(trend_summary_df)}"
    )

    return {
        "trend_summary":
            trend_summary_df,

        "missingness":
            missingness_df
    }


# ============================================================
# 6. RUN HMR
# ============================================================

hmr_results = process_dataset(
    HMR_FOLDER,
    "HMR"
)


# ============================================================
# 7. RUN HR
# ============================================================

hr_results = process_dataset(
    HR_FOLDER,
    "HR"
)


# ============================================================
# 8. CREATE COMBINED SUMMARY
# ============================================================

print("\n")
print("=" * 80)
print("CREATING COMBINED SUMMARY")
print("=" * 80)

combined_summary = []

if hmr_results is not None:

    combined_summary.append(
        hmr_results["trend_summary"]
    )

if hr_results is not None:

    combined_summary.append(
        hr_results["trend_summary"]
    )

if combined_summary:

    combined_summary_df = pd.concat(
        combined_summary,
        ignore_index=True
    )

else:

    combined_summary_df = pd.DataFrame()


combined_file = (
    OUTPUT_ROOT
    / "HMR_HR_Trend_Summary.xlsx"
)

with pd.ExcelWriter(
    combined_file,
    engine="openpyxl"
) as writer:

    combined_summary_df.to_excel(
        writer,
        sheet_name="Trend Summary",
        index=False
    )

print(
    f"\nCombined summary saved to:\n"
    f"{combined_file}"
)

print("\n")
print("=" * 80)
print("ANALYSIS COMPLETED")
print("=" * 80)