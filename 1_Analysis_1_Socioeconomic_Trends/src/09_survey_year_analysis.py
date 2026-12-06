from pathlib import Path
import pandas as pd
import numpy as np
import re
import warnings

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

OUTPUT_ROOT = ( PROJECT_DIR / "reports" / "01_exploratory" / "Survey_Year_Profiles" )

OUTPUT_ROOT.mkdir(
    parents=True,
    exist_ok=True
)


# ============================================================
# 2. SETTINGS
# ============================================================

TOILET_VARIABLE = "Type of toilet facility"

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

        print(
            f"WARNING: Folder not found: {folder}"
        )

        return []

    files = [
        f
        for f in folder.glob("*.xlsx")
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


def safe_sheet_name(name, used_names):

    base = re.sub(
        r"[\[\]\:\*\?\/\\]",
        "_",
        str(name)
    )

    base = base[:31]

    if not base:
        base = "Survey"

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
    c
    for c in required_columns
    if c not in classification.columns
]

if missing_columns:

    raise ValueError(
        "Missing columns in "
        "variable_classification.xlsx: "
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
    print(
        f"CREATING {dataset_name} SURVEY-YEAR PROFILE"
    )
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
    # Read every survey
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
    # Output workbook
    # --------------------------------------------------------

    workbook_file = (
        OUTPUT_ROOT
        / f"{dataset_name}_Survey_Year_Profiles.xlsx"
    )

    # ========================================================
    # CREATE WORKBOOK
    # ========================================================

    with pd.ExcelWriter(
        workbook_file,
        engine="openpyxl"
    ) as writer:

        used_sheet_names = set()

        # ====================================================
        # PROCESS EACH SURVEY YEAR
        # ====================================================

        for year in years:

            print()
            print(
                "-" * 80
            )

            print(
                f"Creating profile for {year}"
            )

            df = survey_data[year]

            # ------------------------------------------------
            # Create sheet
            # ------------------------------------------------

            sheet_name = safe_sheet_name(
                f"{year} Profile",
                used_sheet_names
            )

            # ------------------------------------------------
            # Explicitly create the worksheet
            # ------------------------------------------------
            worksheet = writer.book.create_sheet(
                title=sheet_name
            )

            worksheet.cell(
                row=1,
                column=1,
                value=f"Survey Year: {year}"
            )

            worksheet.cell(
                row=2,
                column=1,
                value="No variables from the master classification were available in this survey."
            )

            # ------------------------------------------------
            # We will write sections sequentially
            # ------------------------------------------------

            current_row = 0

            variable_count = 0

            # =================================================
            # PROCESS EVERY VARIABLE
            # =================================================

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

                # ------------------------------------------------
                # Find actual column
                # ------------------------------------------------

                column_lookup = {
                    normalize_text(col): col
                    for col in df.columns
                }

                if (
                    variable_key
                    not in column_lookup
                ):

                    # Variable unavailable in this survey
                    continue

                actual_column = (
                    column_lookup[
                        variable_key
                    ]
                )

                series = df[
                    actual_column
                ]

                numeric = safe_numeric(
                    series
                )

                # ------------------------------------------------
                # Variable section heading
                # ------------------------------------------------

                variable_count += 1

                # =================================================
                # CATEGORY VARIABLES
                # =================================================

                if labels:

                    # ---------------------------------------------
                    # Determine effective type
                    # ---------------------------------------------

                    effective_type = (
                        normalize_text(
                            variable_type
                        )
                    )

                    if (
                        normalize_text(variable)
                        ==
                        normalize_text(
                            TOILET_VARIABLE
                        )
                    ):

                        effective_type = (
                            "categorical nominal"
                        )

                    # ---------------------------------------------
                    # Percentage denominator
                    # ---------------------------------------------

                    valid_for_percentage = (
                        numeric.dropna()
                    )

                    # For ordinal variables, exclude
                    # special/DK categories from denominator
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

                    # ---------------------------------------------
                    # Create percentage row
                    # ---------------------------------------------

                    percentage_row = {
                        "Year": year
                    }

                    # ---------------------------------------------
                    # Create number row
                    # ---------------------------------------------

                    number_row = {
                        "Year": year
                    }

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

                        percentage_row[
                            label
                        ] = percentage

                        number_row[
                            label
                        ] = count

                    percentage_df = pd.DataFrame(
                        [percentage_row]
                    )

                    numbers_df = pd.DataFrame(
                        [number_row]
                    )

                    # ---------------------------------------------
                    # Variable heading
                    # ---------------------------------------------

                    worksheet.cell(
                        row=current_row + 1,
                        column=1,
                        value=variable
                    )

                    # ---------------------------------------------
                    # Percentage heading
                    # ---------------------------------------------

                    worksheet.cell(
                        row=current_row + 2,
                        column=1,
                        value="Percentage (%)"
                    )

                    # ---------------------------------------------
                    # Numbers heading
                    # ---------------------------------------------

                    numbers_start_col = (
                        len(
                            percentage_df.columns
                        ) + 3
                    )

                    worksheet.cell(
                        row=current_row + 2,
                        column=numbers_start_col,
                        value="Numbers (N)"
                    )

                    # ---------------------------------------------
                    # Write percentage table
                    # ---------------------------------------------

                    percentage_df.to_excel(
                        writer,
                        sheet_name=sheet_name,
                        index=False,
                        startrow=current_row + 2,
                        startcol=0
                    )

                    # ---------------------------------------------
                    # Write numbers table
                    # ---------------------------------------------

                    numbers_df.to_excel(
                        writer,
                        sheet_name=sheet_name,
                        index=False,
                        startrow=current_row + 2,
                        startcol=numbers_start_col - 1
                    )

                    # ---------------------------------------------
                    # Move to next variable
                    # ---------------------------------------------

                    current_row += (
                        max(
                            len(percentage_df),
                            len(numbers_df)
                        )
                        + 6
                    )

                else:

                    # =================================================
                    # NUMERIC VARIABLE WITHOUT VALUE LABELS
                    # =================================================

                    numeric_valid = (
                        numeric.dropna()
                    )

                    if len(numeric_valid) == 0:

                        continue

                    # ---------------------------------------------
                    # Statistics for this survey year
                    # ---------------------------------------------

                    stats_df = pd.DataFrame({

                        "Statistic": [

                            "Year",

                            "Total N",

                            "Missing N",

                            "Missing %",

                            "Valid N",

                            "Mean",

                            "Standard Deviation",

                            "Median",

                            "Q1",

                            "Q3",

                            "Minimum",

                            "Maximum"
                        ],

                        "Value": [

                            year,

                            len(series),

                            series.isna().sum(),

                            (
                                series.isna().sum()
                                / len(series)
                                * 100
                                if len(series) > 0
                                else np.nan
                            ),

                            len(numeric_valid),

                            numeric_valid.mean(),

                            numeric_valid.std(),

                            numeric_valid.median(),

                            numeric_valid.quantile(
                                0.25
                            ),

                            numeric_valid.quantile(
                                0.75
                            ),

                            numeric_valid.min(),

                            numeric_valid.max()
                        ]
                    })

                    # ---------------------------------------------
                    # Variable heading
                    # ---------------------------------------------

                    worksheet.cell(
                        row=current_row + 1,
                        column=1,
                        value=variable
                    )

                    # ---------------------------------------------
                    # Write numeric statistics
                    # ---------------------------------------------

                    stats_df.to_excel(
                        writer,
                        sheet_name=sheet_name,
                        index=False,
                        startrow=current_row + 2
                    )

                    current_row += (
                        len(stats_df)
                        + 6
                    )

            print(
                f"  Variables included: "
                f"{variable_count}"
            )

    print()
    print(
        f"{dataset_name} survey-year profile completed."
    )

    print(
        f"Workbook:\n{workbook_file}"
    )

    return workbook_file


# ============================================================
# 6. RUN HMR
# ============================================================

hmr_profile = process_dataset(
    HMR_FOLDER,
    "HMR"
)


# ============================================================
# 7. RUN HR
# ============================================================

hr_profile = process_dataset(
    HR_FOLDER,
    "HR"
)


# ============================================================
# 8. FINAL MESSAGE
# ============================================================

print("\n")
print("=" * 80)
print("SURVEY-YEAR PROFILE ANALYSIS COMPLETED")
print("=" * 80)

if hmr_profile is not None:

    print(
        f"\nHMR profile:\n"
        f"{hmr_profile}"
    )

if hr_profile is not None:

    print(
        f"\nHR profile:\n"
        f"{hr_profile}"
    )

print("\n")
print("=" * 80)