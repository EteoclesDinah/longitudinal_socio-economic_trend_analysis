# ============================================================
# LONGITUDINAL DHS VARIABLE PROFILE PLOTS
#
# Binary variables:
#     -> Line charts
#
# All other variables:
#     -> 100% stacked bar charts
#
# Also creates HR-vs-HMR comparison plots where applicable.
#
# Survey years:
#     1996, 2001, 2006, 2011, 2016, 2022
# ============================================================

from pathlib import Path
import re
import warnings

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt


warnings.filterwarnings("ignore")


# ============================================================
# 1. PROJECT PATHS
# ============================================================

SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_DIR = SCRIPT_DIR.parent


# ------------------------------------------------------------
# Master variable classification
# ------------------------------------------------------------

CLASSIFICATION_FILE = (
    PROJECT_DIR
    / "data"
    / "02_interim"
    / "02_Lookup"
    / "variable_classification.xlsx"
)


# ------------------------------------------------------------
# Harmonized data
# ------------------------------------------------------------

HARMONIZED_ROOT = (
    PROJECT_DIR
    / "data"
    / "03_processed"
    / "Harmonized_all"
)

HMR_FOLDER = (
    HARMONIZED_ROOT
    / "Household Member Recode files (xlsx)"
)

HR_FOLDER = (
    HARMONIZED_ROOT
    / "Household Recode files (xlsx)"
)


# ------------------------------------------------------------
# Output
# ------------------------------------------------------------

OUTPUT_ROOT = (
    PROJECT_DIR
    / "plots"
    / "01_exploratory"
    / "Survey_Year_Profiles"
)


# ============================================================
# 2. SETTINGS
# ============================================================

SURVEY_YEARS = [1996, 2001, 2006, 2011, 2016, 2022]

# Set to True if you want percentage labels on stacked bars
SHOW_STACKED_PERCENTAGES = False

# Minimum percentage required to display a category label
LABEL_THRESHOLD = 5

# Figure size
FIG_WIDTH = 11
FIG_HEIGHT = 7

# DPI
FIG_DPI = 300


# ============================================================
# 3. CREATE OUTPUT DIRECTORIES
# ============================================================

OVERALL_BINARY_DIR = (
    OUTPUT_ROOT / "Overall" / "Binary_Line_Charts"
)

OVERALL_STACKED_DIR = (
    OUTPUT_ROOT / "Overall" / "Categorical_Stacked_Bar"
)

COMPARISON_BINARY_DIR = (
    OUTPUT_ROOT / "HR_vs_HMR" / "Binary_Line_Charts"
)

COMPARISON_STACKED_DIR = (
    OUTPUT_ROOT / "HR_vs_HMR" / "Categorical_Stacked_Bar"
)

SUMMARY_OVERALL_DIR = (
    OUTPUT_ROOT / "Summary_Data" / "Overall"
)

SUMMARY_COMPARISON_DIR = (
    OUTPUT_ROOT / "Summary_Data" / "HR_vs_HMR"
)


for folder in [
    OVERALL_BINARY_DIR,
    OVERALL_STACKED_DIR,
    COMPARISON_BINARY_DIR,
    COMPARISON_STACKED_DIR,
    SUMMARY_OVERALL_DIR,
    SUMMARY_COMPARISON_DIR,
]:
    folder.mkdir(parents=True, exist_ok=True)


# ============================================================
# 4. HELPER FUNCTIONS
# ============================================================

def clean_filename(text):
    """
    Make a safe filename.
    """
    text = str(text)
    text = re.sub(r'[<>:"/\\|?*]', '_', text)
    text = re.sub(r'\s+', '_', text)
    return text.strip("_")


def normalize_column_name(name):
    """
    Normalize a column name for matching.
    """
    return (
        str(name)
        .strip()
        .lower()
        .replace("_", " ")
        .replace("-", " ")
    )


def find_variable_column(df, variable):
    """
    Find the actual dataframe column corresponding
    to the standardized variable name.
    """

    if variable in df.columns:
        return variable

    target = normalize_column_name(variable)

    normalized_columns = {
        normalize_column_name(col): col
        for col in df.columns
    }

    if target in normalized_columns:
        return normalized_columns[target]

    # Slightly more flexible matching
    for normalized, original in normalized_columns.items():
        if normalized == target:
            return original

    return None


def extract_year_from_filename(filename):
    """
    Extract survey year from filename.
    """

    match = re.search(
        r'(?<!\d)(1996|2001|2006|2011|2016|2022)(?!\d)',
        filename
    )

    if match:
        return int(match.group(1))

    return None


def load_survey_files(folder):
    """
    Read all XLSX files in a folder and organize them by survey year.

    Returns:
        {
            1996: dataframe,
            2001: dataframe,
            ...
        }
    """

    survey_data = {}

    files = sorted(folder.glob("*.xlsx"))

    if not files:
        print(f"WARNING: No XLSX files found in {folder}")
        return survey_data

    for file in files:

        year = extract_year_from_filename(file.name)

        if year not in SURVEY_YEARS:
            print(
                f"Skipping file because survey year could not be identified: "
                f"{file.name}"
            )
            continue

        try:
            df = pd.read_excel(file)

            survey_data[year] = df

            print(
                f"Loaded {year}: "
                f"{file.name} "
                f"({len(df):,} rows, {len(df.columns)} columns)"
            )

        except Exception as e:
            print(
                f"ERROR reading {file.name}: {e}"
            )

    return survey_data


def prepare_series(series):
    """
    Clean a variable series before calculating percentages.

    Missing values are removed.
    """

    s = series.copy()

    # Convert obvious blank strings to NaN
    s = s.replace(
        [
            "",
            " ",
            "NA",
            "N/A",
            "na",
            "n/a",
            "NaN",
            "nan",
            ".",
        ],
        np.nan
    )

    s = s.dropna()

    return s


def calculate_percentages(series):
    """
    Calculate category percentages.

    Returns:
        DataFrame with:
            Category
            Number
            Percentage
    """

    s = prepare_series(series)

    if len(s) == 0:
        return pd.DataFrame(
            columns=["Category", "Number", "Percentage"]
        )

    counts = s.value_counts(dropna=False)

    result = pd.DataFrame({
        "Category": counts.index.astype(str),
        "Number": counts.values
    })

    result["Percentage"] = (
        result["Number"] / result["Number"].sum() * 100
    )

    return result


def sort_categories(categories):
    """
    Try to maintain sensible category ordering.

    Numeric categories are sorted numerically.
    Text categories remain in their existing order.
    """

    categories = list(categories)

    numeric_values = []

    for category in categories:
        try:
            numeric_values.append(float(category))
        except Exception:
            return categories

    sorted_pairs = sorted(
        zip(numeric_values, categories),
        key=lambda x: x[0]
    )

    return [x[1] for x in sorted_pairs]


# ============================================================
# 5. LOAD VARIABLE CLASSIFICATION
# ============================================================

print("\n" + "=" * 70)
print("LOADING VARIABLE CLASSIFICATION")
print("=" * 70)

classification = pd.read_excel(CLASSIFICATION_FILE)

required_columns = [
    "Variable",
    "Variable type"
]

missing_columns = [
    col
    for col in required_columns
    if col not in classification.columns
]

if missing_columns:
    raise ValueError(
        f"Classification file is missing columns: {missing_columns}"
    )


classification = classification[
    required_columns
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

print(
    f"Variables in classification file: "
    f"{len(classification)}"
)


# ============================================================
# 6. LOAD HR AND HMR DATA
# ============================================================

print("\n" + "=" * 70)
print("LOADING HMR DATA")
print("=" * 70)

HMR_DATA = load_survey_files(HMR_FOLDER)


print("\n" + "=" * 70)
print("LOADING HR DATA")
print("=" * 70)

HR_DATA = load_survey_files(HR_FOLDER)


# ============================================================
# 7. IDENTIFY VARIABLE TYPES
# ============================================================

BINARY_VARIABLES = classification.loc[
    classification["Variable type"].str.lower() == "binary",
    "Variable"
].tolist()

OTHER_VARIABLES = classification.loc[
    classification["Variable type"].str.lower() != "binary",
    "Variable"
].tolist()


print("\n" + "=" * 70)
print("VARIABLE CLASSIFICATION")
print("=" * 70)

print(f"Binary variables: {len(BINARY_VARIABLES)}")
print(f"Other variables:  {len(OTHER_VARIABLES)}")

print("\nBinary:")
for var in BINARY_VARIABLES:
    print(f"  - {var}")


# ============================================================
# 8. FIND VARIABLES AVAILABLE IN EACH DATASET
# ============================================================

def variable_availability(variable, data_dict):
    """
    Return survey years in which variable is available.
    """

    available = []

    for year, df in data_dict.items():

        column = find_variable_column(df, variable)

        if column is not None:
            available.append(year)

    return available


# ============================================================
# 9. OVERALL LONGITUDINAL PLOTS
# ============================================================

def create_binary_longitudinal_plot(
    variable,
    data_dict,
    output_dir,
    dataset_name
):
    """
    Create longitudinal line chart for a binary variable.

    Each available category is plotted as a line.
    """

    yearly_results = []

    for year in SURVEY_YEARS:

        if year not in data_dict:
            continue

        df = data_dict[year]

        column = find_variable_column(df, variable)

        if column is None:
            continue

        result = calculate_percentages(df[column])

        if result.empty:
            continue

        result["Year"] = year

        yearly_results.append(result)

    if not yearly_results:
        print(
            f"  No data found for binary variable: {variable}"
        )
        return

    combined = pd.concat(
        yearly_results,
        ignore_index=True
    )

    # Save summary data
    summary_file = (
        SUMMARY_OVERALL_DIR
        / f"{clean_filename(dataset_name)}_"
          f"{clean_filename(variable)}_summary.xlsx"
    )

    combined.to_excel(
        summary_file,
        index=False
    )

    # --------------------------------------------------------
    # Plot
    # --------------------------------------------------------

    pivot = combined.pivot_table(
        index="Year",
        columns="Category",
        values="Percentage",
        aggfunc="first"
    )

    pivot = pivot.sort_index()

    fig, ax = plt.subplots(
        figsize=(FIG_WIDTH, FIG_HEIGHT)
    )

    for category in pivot.columns:

        ax.plot(
            pivot.index,
            pivot[category],
            marker="o",
            linewidth=2,
            label=str(category)
        )

    ax.set_title(
        f"{variable} – {dataset_name}",
        fontsize=14,
        fontweight="bold"
    )

    ax.set_xlabel(
        "Survey Year",
        fontsize=11
    )

    ax.set_ylabel(
        "Percentage (%)",
        fontsize=11
    )

    ax.set_xticks(SURVEY_YEARS)

    ax.set_ylim(0, 100)

    ax.grid(
        True,
        alpha=0.3
    )

    ax.legend(
        title="Category",
        bbox_to_anchor=(1.02, 1),
        loc="upper left"
    )

    plt.tight_layout()

    output_file = (
        output_dir
        / f"{clean_filename(variable)}.png"
    )

    plt.savefig(
        output_file,
        dpi=FIG_DPI,
        bbox_inches="tight"
    )

    plt.close()

    print(
        f"  Created binary plot: {variable}"
    )


def create_stacked_longitudinal_plot(
    variable,
    data_dict,
    output_dir,
    dataset_name,
    summary_dir
):
    """
    Create a 100% stacked bar chart for a categorical variable.
    """

    yearly_results = []

    for year in SURVEY_YEARS:

        if year not in data_dict:
            continue

        df = data_dict[year]

        column = find_variable_column(df, variable)

        if column is None:
            continue

        result = calculate_percentages(df[column])

        if result.empty:
            continue

        result["Year"] = year

        yearly_results.append(result)

    if not yearly_results:
        print(
            f"  No data found for categorical variable: {variable}"
        )
        return

    combined = pd.concat(
        yearly_results,
        ignore_index=True
    )

    # --------------------------------------------------------
    # Save summary data
    # --------------------------------------------------------

    summary_file = (
        summary_dir
        / f"{clean_filename(dataset_name)}_"
          f"{clean_filename(variable)}_summary.xlsx"
    )

    combined.to_excel(
        summary_file,
        index=False
    )

    # --------------------------------------------------------
    # Create pivot
    # --------------------------------------------------------

    pivot = combined.pivot_table(
        index="Year",
        columns="Category",
        values="Percentage",
        aggfunc="first",
        fill_value=0
    )

    pivot = pivot.sort_index()

    # Try to preserve numerical category order
    ordered_categories = sort_categories(
        pivot.columns
    )

    pivot = pivot.reindex(
        columns=ordered_categories
    )

    # --------------------------------------------------------
    # Plot
    # --------------------------------------------------------

    fig, ax = plt.subplots(
        figsize=(FIG_WIDTH, FIG_HEIGHT)
    )

    bottom = np.zeros(
        len(pivot)
    )

    x = np.arange(
        len(pivot.index)
    )

    for category in pivot.columns:

        values = pivot[category].values

        ax.bar(
            x,
            values,
            bottom=bottom,
            width=0.7,
            label=str(category)
        )

        if SHOW_STACKED_PERCENTAGES:

            for i, value in enumerate(values):

                if value >= LABEL_THRESHOLD:

                    ax.text(
                        x[i],
                        bottom[i] + value / 2,
                        f"{value:.1f}%",
                        ha="center",
                        va="center",
                        fontsize=8
                    )

        bottom += values

    ax.set_title(
        f"{variable} – {dataset_name}",
        fontsize=14,
        fontweight="bold"
    )

    ax.set_xlabel(
        "Survey Year",
        fontsize=11
    )

    ax.set_ylabel(
        "Percentage (%)",
        fontsize=11
    )

    ax.set_xticks(x)

    ax.set_xticklabels(
        pivot.index
    )

    ax.set_ylim(
        0,
        100
    )

    ax.grid(
        axis="y",
        alpha=0.3
    )

    ax.legend(
        title="Category",
        bbox_to_anchor=(1.02, 1),
        loc="upper left"
    )

    plt.tight_layout()

    output_file = (
        output_dir
        / f"{clean_filename(variable)}.png"
    )

    plt.savefig(
        output_file,
        dpi=FIG_DPI,
        bbox_inches="tight"
    )

    plt.close()

    print(
        f"  Created stacked plot: {variable}"
    )


# ============================================================
# 10. CREATE OVERALL HMR PLOTS
# ============================================================

print("\n" + "=" * 70)
print("CREATING HMR LONGITUDINAL PLOTS")
print("=" * 70)

for variable in BINARY_VARIABLES:

    create_binary_longitudinal_plot(
        variable=variable,
        data_dict=HMR_DATA,
        output_dir=OVERALL_BINARY_DIR,
        dataset_name="HMR",
    )


for variable in OTHER_VARIABLES:

    create_stacked_longitudinal_plot(
        variable=variable,
        data_dict=HMR_DATA,
        output_dir=OVERALL_STACKED_DIR,
        dataset_name="HMR",
        summary_dir=SUMMARY_OVERALL_DIR
    )


# ============================================================
# 11. CREATE OVERALL HR PLOTS
# ============================================================

print("\n" + "=" * 70)
print("CREATING HR LONGITUDINAL PLOTS")
print("=" * 70)

for variable in BINARY_VARIABLES:

    create_binary_longitudinal_plot(
        variable=variable,
        data_dict=HR_DATA,
        output_dir=OVERALL_BINARY_DIR,
        dataset_name="HR",
    )


for variable in OTHER_VARIABLES:

    create_stacked_longitudinal_plot(
        variable=variable,
        data_dict=HR_DATA,
        output_dir=OVERALL_STACKED_DIR,
        dataset_name="HR",
        summary_dir=SUMMARY_OVERALL_DIR
    )


# ============================================================
# 12. FIND VARIABLES AVAILABLE IN BOTH HR AND HMR
# ============================================================

print("\n" + "=" * 70)
print("CHECKING HR vs HMR VARIABLE AVAILABILITY")
print("=" * 70)


HR_HMR_COMMON = []

for variable in classification["Variable"]:

    hr_years = variable_availability(
        variable,
        HR_DATA
    )

    hmr_years = variable_availability(
        variable,
        HMR_DATA
    )

    common_years = sorted(
        set(hr_years).intersection(
            hmr_years
        )
    )

    if common_years:

        HR_HMR_COMMON.append({
            "Variable": variable,
            "Variable type": classification.loc[
                classification["Variable"] == variable,
                "Variable type"
            ].iloc[0],
            "HR years": ", ".join(
                map(str, hr_years)
            ),
            "HMR years": ", ".join(
                map(str, hmr_years)
            ),
            "Common years": ", ".join(
                map(str, common_years)
            )
        })


availability_df = pd.DataFrame(
    HR_HMR_COMMON
)

availability_df.to_excel(
    SUMMARY_COMPARISON_DIR
    / "HR_HMR_variable_availability.xlsx",
    index=False
)


print(
    f"Variables available in both HR and HMR: "
    f"{len(availability_df)}"
)


# ============================================================
# 13. HR vs HMR COMPARISON PLOTS
# ============================================================

def create_hr_hmr_comparison_plot(
    variable,
    variable_type
):
    """
    Create HR vs HMR longitudinal comparison.

    This function compares percentages from HR and HMR
    for years where the variable is present in both.
    """

    rows = []

    for year in SURVEY_YEARS:

        if (
            year not in HR_DATA
            or year not in HMR_DATA
        ):
            continue

        hr_df = HR_DATA[year]
        hmr_df = HMR_DATA[year]

        hr_column = find_variable_column(
            hr_df,
            variable
        )

        hmr_column = find_variable_column(
            hmr_df,
            variable
        )

        if (
            hr_column is None
            or hmr_column is None
        ):
            continue

        hr_result = calculate_percentages(
            hr_df[hr_column]
        )

        hmr_result = calculate_percentages(
            hmr_df[hmr_column]
        )

        if hr_result.empty or hmr_result.empty:
            continue

        hr_result["Dataset"] = "HR"
        hmr_result["Dataset"] = "HMR"

        hr_result["Year"] = year
        hmr_result["Year"] = year

        rows.extend([
            hr_result,
            hmr_result
        ])

    if not rows:
        print(
            f"  No HR/HMR comparison available: {variable}"
        )
        return

    combined = pd.concat(
        rows,
        ignore_index=True
    )

    # Save comparison data
    summary_file = (
        SUMMARY_COMPARISON_DIR
        / f"{clean_filename(variable)}_"
          f"HR_vs_HMR_summary.xlsx"
    )

    combined.to_excel(
        summary_file,
        index=False
    )

    # --------------------------------------------------------
    # BINARY VARIABLE
    # --------------------------------------------------------

    if variable_type.lower() == "binary":

        pivot = combined.pivot_table(
            index="Year",
            columns=[
                "Dataset",
                "Category"
            ],
            values="Percentage",
            aggfunc="first"
        )

        fig, ax = plt.subplots(
            figsize=(FIG_WIDTH, FIG_HEIGHT)
        )

        categories = combined[
            "Category"
        ].unique()

        for category in categories:

            for dataset in ["HR", "HMR"]:

                subset = combined[
                    (combined["Category"] == category)
                    &
                    (combined["Dataset"] == dataset)
                ]

                if subset.empty:
                    continue

                subset = subset.sort_values(
                    "Year"
                )

                ax.plot(
                    subset["Year"],
                    subset["Percentage"],
                    marker="o",
                    linewidth=2,
                    label=f"{dataset} – {category}"
                )

        ax.set_title(
            f"{variable} – HR vs HMR",
            fontsize=14,
            fontweight="bold"
        )

        ax.set_xlabel(
            "Survey Year"
        )

        ax.set_ylabel(
            "Percentage (%)"
        )

        ax.set_xticks(
            SURVEY_YEARS
        )

        ax.set_ylim(
            0,
            100
        )

        ax.grid(
            True,
            alpha=0.3
        )

        ax.legend(
            bbox_to_anchor=(1.02, 1),
            loc="upper left"
        )

        plt.tight_layout()

        output_file = (
            COMPARISON_BINARY_DIR
            / f"{clean_filename(variable)}_"
              f"HR_vs_HMR.png"
        )

        plt.savefig(
            output_file,
            dpi=FIG_DPI,
            bbox_inches="tight"
        )

        plt.close()

    # --------------------------------------------------------
    # CATEGORICAL VARIABLE
    # --------------------------------------------------------

    else:

        categories = sort_categories(
            combined["Category"].unique()
        )

        years = sorted(
            combined["Year"].unique()
        )

        # Two panels: HR and HMR
        fig, axes = plt.subplots(
            2,
            1,
            figsize=(FIG_WIDTH, 11),
            sharex=True
        )

        for ax, dataset in zip(
            axes,
            ["HR", "HMR"]
        ):

            dataset_df = combined[
                combined["Dataset"] == dataset
            ]

            pivot = dataset_df.pivot_table(
                index="Year",
                columns="Category",
                values="Percentage",
                aggfunc="first",
                fill_value=0
            )

            pivot = pivot.reindex(
                index=years,
                columns=categories,
                fill_value=0
            )

            bottom = np.zeros(
                len(pivot)
            )

            x = np.arange(
                len(pivot.index)
            )

            for category in pivot.columns:

                values = pivot[
                    category
                ].values

                ax.bar(
                    x,
                    values,
                    bottom=bottom,
                    width=0.7,
                    label=str(category)
                )

                bottom += values

            ax.set_title(
                dataset,
                fontsize=12,
                fontweight="bold"
            )

            ax.set_ylabel(
                "Percentage (%)"
            )

            ax.set_ylim(
                0,
                100
            )

            ax.grid(
                axis="y",
                alpha=0.3
            )

        axes[-1].set_xlabel(
            "Survey Year"
        )

        axes[-1].set_xticks(
            np.arange(len(years))
        )

        axes[-1].set_xticklabels(
            years
        )

        axes[0].legend(
            title="Category",
            bbox_to_anchor=(1.02, 1),
            loc="upper left"
        )

        fig.suptitle(
            f"{variable} – HR vs HMR",
            fontsize=15,
            fontweight="bold"
        )

        plt.tight_layout(
            rect=[0, 0, 0.85, 0.96]
        )

        output_file = (
            COMPARISON_STACKED_DIR
            / f"{clean_filename(variable)}_"
              f"HR_vs_HMR.png"
        )

        plt.savefig(
            output_file,
            dpi=FIG_DPI,
            bbox_inches="tight"
        )

        plt.close()

    print(
        f"  Created HR vs HMR plot: {variable}"
    )


# ============================================================
# 14. RUN HR vs HMR COMPARISONS
# ============================================================

print("\n" + "=" * 70)
print("CREATING HR vs HMR COMPARISON PLOTS")
print("=" * 70)


for _, row in availability_df.iterrows():

    variable = row["Variable"]
    variable_type = row["Variable type"]

    create_hr_hmr_comparison_plot(
        variable=variable,
        variable_type=variable_type
    )


# ============================================================
# 15. CREATE MASTER AVAILABILITY REPORT
# ============================================================

print("\n" + "=" * 70)
print("CREATING MASTER VARIABLE REPORT")
print("=" * 70)


master_rows = []

for _, row in classification.iterrows():

    variable = row["Variable"]
    variable_type = row["Variable type"]

    hr_years = variable_availability(
        variable,
        HR_DATA
    )

    hmr_years = variable_availability(
        variable,
        HMR_DATA
    )

    common_years = sorted(
        set(hr_years).intersection(
            hmr_years
        )
    )

    master_rows.append({

        "Variable": variable,

        "Variable type": variable_type,

        "Plot type": (
            "Line chart"
            if variable_type.lower() == "binary"
            else "100% stacked bar"
        ),

        "HR available years": ", ".join(
            map(str, hr_years)
        ),

        "HMR available years": ", ".join(
            map(str, hmr_years)
        ),

        "HR-HMR common years": ", ".join(
            map(str, common_years)
        ),

        "HR-HMR comparison available": (
            "Yes"
            if common_years
            else "No"
        )
    })


master_report = pd.DataFrame(
    master_rows
)

master_report.to_excel(
    OUTPUT_ROOT
    / "Master_variable_plot_report.xlsx",
    index=False
)


# ============================================================
# 16. FINISHED
# ============================================================

print("\n" + "=" * 70)
print("ANALYSIS COMPLETE")
print("=" * 70)

print(
    f"\nOutput folder:\n{OUTPUT_ROOT}"
)

print("\nFolder structure:")

print(
    "  Overall/"
    "\n    Binary_Line_Charts/"
    "\n    Categorical_Stacked_Bar/"
)

print(
    "\n  HR_vs_HMR/"
    "\n    Binary_Line_Charts/"
    "\n    Categorical_Stacked_Bar/"
)

print(
    "\n  Summary_Data/"
    "\n    Overall/"
    "\n    HR_vs_HMR/"
)

print(
    "\nMaster report:"
    f"\n  {OUTPUT_ROOT / 'Master_variable_plot_report.xlsx'}"
)