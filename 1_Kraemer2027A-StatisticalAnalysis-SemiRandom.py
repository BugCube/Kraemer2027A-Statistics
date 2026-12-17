# # # # # # # # # # # # # # # # #
# Script by Dr. Frederic Strobl #
# # # # # # # # # # # # # # # # # # # # # # # # # # # # # # # #
# Chi-Squared Goodness-of-Fit Tests with Monte Carlo P-Values #
# Automated XLSX Import, Analysis, Formatting and XLSX Export #
# # # # # # # # # # # # # # # # # # # # # # # # # # # # # # # #


# -------------
#  1 - Imports
# -------------

import numpy as np
from copy import copy
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pathlib import Path
from scipy.stats import chisquare


# ----------------
#  2 - Parameters
# ----------------

# Specify input XLSX file
INPUT_FILE = Path(__file__).resolve().with_name("1_Kraemer2027A-CrossingData-SemiRandom.xlsx")

# Detailed results in K and compact summaries in M
RESULTS_COLUMN = "K"
FORMATTED_COLUMN = "M"

# Prefix identifying each subline in column A
PREFIX = "#"

# Set to 1 to include the compact summary column or 0 to omit it.
INCLUDE_RESULTS_COLUMN = 1

# Save the evaluated workbook beside the input file
OUTPUT_FILE = INPUT_FILE.with_name(f"{INPUT_FILE.stem}_Evaluated.xlsx")

# Specify number of iterations and seed
N_SIM = 100_000
SEED = 42

# Significance colors
# p < 0.05  -> light yellow
# p < 0.01  -> light orange
# p < 0.001 -> light red
FILL_P_005 = PatternFill(
    fill_type = "solid",
    fgColor = "FFF2CC",
)

FILL_P_001 = PatternFill(
    fill_type = "solid",
    fgColor = "FCE5CD",
)

FILL_P_0001 = PatternFill(
    fill_type = "solid",
    fgColor = "F4CCCC",
)

NO_FILL = PatternFill(
    fill_type = None,
)


# Each sheet has its own observed-count columns and expected probabilities.
# Excel columns use one-based indexing: A = 1, B = 2, C = 3, etc.
SHEET_CONFIGS = {
    "F3": {
        "count_columns": [2, 5, 6, 9], # B, E, F, I
        "expected_probs": [0.25, 0.25, 0.25, 0.25],
    },
    "F4": {
        "count_columns": [2, 3, 4, 5, 7, 8], # B, C, D, E, G, H
        "expected_probs": [0.25, 0.125, 0.125, 0.25, 0.125, 0.125],
    },
    "F5": {
        "count_columns": [2, 3, 4, 6], # B, C, D, F
        "expected_probs": [0.25, 0.25, 0.25, 0.25],
    },
    "F6": {
        "count_columns": [3, 4], # C, D
        "expected_probs": [0.5, 0.5],
    },
}


# ---------------
#  3 - Functions
# ---------------

def chi_square_gof(
    counts,
    expected_probs,
    n_sim = 100_000,
    seed = 42,
):
    """
    Perform a chi-squared goodness-of-fit test and calculate a
    Monte Carlo p-value.

    Parameters
    ----------
    counts : array-like
        Observed integer counts for the different phenotype or
        genotype categories.

    expected_probs : array-like
        Expected category probabilities under the null hypothesis.

    n_sim : int
        Number of Monte Carlo simulations.

    seed : int
        Random seed for reproducibility.

    Returns
    -------
    dict
        Dictionary containing the observed chi-squared statistic,
        degrees of freedom, Monte Carlo p-value, expected counts,
        and method description.
    """
    counts = np.asarray(
        counts,
        dtype = float,
    )

    expected_probs = np.asarray(
        expected_probs,
        dtype = float,
    )

    if counts.ndim != 1 or len(counts) < 2:
        raise ValueError(
            "Counts must contain at least two categories."
        )

    if len(expected_probs) != len(counts):
        raise ValueError(
            "Counts and expected_probs must contain the same number of categories."
        )

    if np.any(counts < 0):
        raise ValueError(
            "Counts must not contain negative values."
        )

    if not np.all(
        np.equal(
            counts,
            np.floor(counts),
        )
    ):
        raise ValueError(
            "Counts must contain integer values."
        )

    if np.any(expected_probs <= 0):
        raise ValueError(
            "All expected probabilities must be greater than zero."
        )

    expected_probs = (
        expected_probs
        / expected_probs.sum()
    )

    total_n = int(
        counts.sum()
    )

    if total_n == 0:
        raise ValueError(
            "The total observed count must be greater than zero."
        )

    expected_counts = (
        total_n
        * expected_probs
    )

    chi2_observed, _ = chisquare(
        counts,
        f_exp=expected_counts,
    )

    degrees_of_freedom = (
        len(counts)
        - 1
    )

    rng = np.random.default_rng(
        seed
    )

    simulated_counts = rng.multinomial(
        n = total_n,
        pvals = expected_probs,
        size = n_sim,
    )

    simulated_chi2 = np.sum(
        (
            simulated_counts
            - expected_counts
        ) ** 2
        / expected_counts,
        axis = 1,
    )

    # Include mathematical ties despite floating-point summation differences.
    tied = np.isclose(
        simulated_chi2,
        chi2_observed,
        rtol = 1e-13,
        atol = 0.0,
    )

    p_monte_carlo = np.mean(
        (simulated_chi2 >= chi2_observed)
        | tied
    )

    return {
        "chi2": float(
            chi2_observed
        ),
        "df": degrees_of_freedom,
        "p_value": float(
            p_monte_carlo
        ),
        "expected_counts": expected_counts,
        "method": (
            "chi-square "
            f"(Monte Carlo, n_sim = {n_sim})"
        ),
    }


def extract_counts(
    worksheet,
    count_row,
    count_columns,
):
    """
    Read and validate the observed counts from one worksheet row.
    """
    counts = []

    for column_number in count_columns:
        value = worksheet.cell(
            row = count_row,
            column = column_number,
        ).value

        if value is None:
            raise ValueError(
                f"Missing count in row {count_row}, "
                f"column {column_number}."
            )

        if (
            isinstance(value, bool)
            or not isinstance(value, (int, float))
        ):
            raise ValueError(
                f"Non-numeric count in row {count_row}, "
                f"column {column_number}: {value!r}"
            )

        counts.append(
            value
        )

    return counts


def significance_fill(
    p_value,
):
    """
    Return the appropriate cell fill for a p-value.
    """
    if p_value < 0.001:
        return FILL_P_0001

    if p_value < 0.01:
        return FILL_P_001

    if p_value < 0.05:
        return FILL_P_005

    return NO_FILL



def format_summary_p_value(
    p_value,
):
    """
    Format the p-value for the uncolored summary column.

    Non-significant values are rounded to two decimal places.
    Significant values are reported using threshold notation.
    """
    if p_value < 0.001:
        return "<0.001"

    if p_value < 0.01:
        return "<0.01"

    if p_value < 0.05:
        return "<0.05"

    return f"{p_value:.2f}"


def format_p_value(
    p_value,
    n_sim,
):
    """
    Format the Monte Carlo p-value for display.

    Estimated p-values below 0.0001 are reported
    using threshold notation.
    """
    if p_value < 0.0001:
        return "p < 0.0001"

    return (
        f"p = {p_value:.4f}"
    )


def copy_cell_completely(
    source_cell,
    destination_cell,
):
    """
    Copy a cell's value, style, and related display properties.

    copy() is required because openpyxl style objects are immutable
    and shared internally.
    """
    destination_cell.value = (
        source_cell.value
    )

    if source_cell.has_style:
        destination_cell.font = copy(
            source_cell.font
        )

        destination_cell.fill = copy(
            source_cell.fill
        )

        destination_cell.border = copy(
            source_cell.border
        )

        destination_cell.alignment = copy(
            source_cell.alignment
        )

        destination_cell.protection = copy(
            source_cell.protection
        )

        destination_cell.number_format = (
            source_cell.number_format
        )

    if source_cell.hyperlink:
        destination_cell._hyperlink = copy(
            source_cell.hyperlink
        )

    if source_cell.comment:
        destination_cell.comment = copy(
            source_cell.comment
        )


def copy_header_row(
    source_worksheet,
    destination_worksheet,
):
    """
    Copy header cells, column dimensions and row settings.
    The caller then adds the optional summary heading and sets row heights.
    """
    maximum_column = max(
        source_worksheet.max_column,
        destination_worksheet.max_column,
    )

    for column_number in range(
        1,
        maximum_column + 1,
    ):
        source_cell = source_worksheet.cell(
            row = 1,
            column = column_number,
        )

        destination_cell = destination_worksheet.cell(
            row = 1,
            column = column_number,
        )

        copy_cell_completely(
            source_cell,
            destination_cell,
        )

        column_letter = (
            source_cell.column_letter
        )

        source_dimension = (
            source_worksheet.column_dimensions[
                column_letter
            ]
        )

        destination_dimension = (
            destination_worksheet.column_dimensions[
                column_letter
            ]
        )

        destination_dimension.width = (
            source_dimension.width
        )

        destination_dimension.hidden = (
            source_dimension.hidden
        )

        destination_dimension.bestFit = (
            source_dimension.bestFit
        )

        destination_dimension.outlineLevel = (
            source_dimension.outlineLevel
        )

        destination_dimension.collapsed = (
            source_dimension.collapsed
        )

    source_row_dimension = (
        source_worksheet.row_dimensions[1]
    )

    destination_row_dimension = (
        destination_worksheet.row_dimensions[1]
    )

    destination_row_dimension.height = (
        source_row_dimension.height
    )

    destination_row_dimension.hidden = (
        source_row_dimension.hidden
    )

    destination_row_dimension.outlineLevel = (
        source_row_dimension.outlineLevel
    )

    destination_row_dimension.collapsed = (
        source_row_dimension.collapsed
    )


def process_workbook(
    input_file,
    output_file,
    sheet_configs,
    n_sim = 100_000,
    seed = 42,
):
    """
    Process every labelled dataset in all configured worksheets.

    Column A contains the subline ID. The same row shows the
    percentages and total. The next row contains the integer counts
    used in the test.

    Write the detailed result in column K on the labelled row.
    The optional Formatted list starts at M2 on each sheet and
    advances one row per completed test.
    """
    if not input_file.exists():
        raise FileNotFoundError(
            f"Input workbook not found: {input_file}"
        )

    # This workbook is modified.
    workbook = load_workbook(
        input_file
    )

    # This second copy remains untouched and serves only as the
    # source for the final header-row copy.
    header_reference_workbook = load_workbook(
        input_file
    )

    processed = 0
    skipped = 0

    for (
        sheet_name,
        configuration,
    ) in sheet_configs.items():

        if sheet_name not in workbook.sheetnames:
            print(
                f"Warning: worksheet {sheet_name!r} was not found; skipped."
            )

            continue

        worksheet = workbook[
            sheet_name
        ]

        header_reference_worksheet = (
            header_reference_workbook[
                sheet_name
            ]
        )

        formatted_row = 2

        for label_row in range(
            2,
            worksheet.max_row + 1,
        ):
            label = worksheet.cell(
                row = label_row,
                column = 1,
            ).value

            if not (
                isinstance(label, str)
                and label.strip().startswith(PREFIX)
            ):
                continue

            count_row = (
                label_row
                + 1
            )

            if count_row > worksheet.max_row:
                print(
                    f"Warning: {sheet_name} "
                    f"row {label_row} has no "
                    "following count row; skipped."
                )

                skipped += 1
                continue

            try:
                counts = extract_counts(
                    worksheet = worksheet,
                    count_row = count_row,
                    count_columns = configuration[
                        "count_columns"
                    ],
                )

                result = chi_square_gof(
                    counts = counts,
                    expected_probs=configuration[
                        "expected_probs"
                    ],
                    n_sim = n_sim,
                    seed = seed,
                )

            except ValueError as error:
                print(
                    f"Warning: {sheet_name} "
                    f"{label} skipped: {error}"
                )

                skipped += 1
                continue

            result_cell = worksheet[
                f"{RESULTS_COLUMN}{label_row}"
            ]

            result_cell.value = (
                f"χ² = {result['chi2']:.2f}\n"
                f"{format_p_value(result['p_value'], n_sim)}"
            )

            # Preserve all existing style properties of the result
            # cell except those deliberately changed below.
            result_cell.alignment = copy(
                result_cell.alignment
            )

            result_cell.alignment = Alignment(
                horizontal = (
                    result_cell.alignment.horizontal
                    or "center"
                ),
                vertical = (
                    result_cell.alignment.vertical
                    or "center"
                ),
                text_rotation = (
                    result_cell.alignment.textRotation
                ),
                wrap_text = True,
                shrink_to_fit = (
                    result_cell.alignment.shrinkToFit
                ),
                indent = (
                    result_cell.alignment.indent
                ),
            )

            result_cell.fill = copy(
                significance_fill(
                    result["p_value"]
                )
            )
            if INCLUDE_RESULTS_COLUMN == 1:
                summary_cell = worksheet[
                    f"{FORMATTED_COLUMN}{formatted_row}"
                ]

                summary_cell.font = copy(
                    result_cell.font
                )

                summary_cell.border = copy(
                    result_cell.border
                )

                summary_cell.alignment = Alignment(
                    horizontal = "center",
                    vertical = "center",
                    wrap_text = True,
                )

                summary_cell.number_format = (
                    result_cell.number_format
                )

                summary_cell.protection = copy(
                    result_cell.protection
                )

                summary_cell.fill = copy(
                    NO_FILL
                )

                summary_cell.value = (
                    f"{format_summary_p_value(result['p_value'])}\n"
                    f"({result['chi2']:.2f})"
                )

                formatted_row += 1

            print(
                f"{sheet_name} {label}: "
                f"counts = {counts}, "
                f"χ²({result['df']}) = "
                f"{result['chi2']:.4f}, "
                f"p = {result['p_value']:.6f}"
            )

            processed += 1

        # Restore the header from the untouched reference workbook.
        copy_header_row(
            source_worksheet = header_reference_worksheet,
            destination_worksheet = worksheet,
        )

        # Add the summary heading after copying the original header.
        if INCLUDE_RESULTS_COLUMN == 1:
            formatted_header = worksheet[
                f"{FORMATTED_COLUMN}1"
            ]

            reference_header = worksheet[
                f"{RESULTS_COLUMN}1"
            ]

            formatted_header.value = "Formatted"

            formatted_header.font = Font(
                name = reference_header.font.name,
                size = reference_header.font.size,
                bold = True,
                italic = False,
                color = copy(reference_header.font.color),
                charset = reference_header.font.charset,
                family = reference_header.font.family,
                scheme = reference_header.font.scheme,
            )

            formatted_header.fill = copy(
                reference_header.fill
            )

            formatted_header.border = copy(
                reference_header.border
            )

            formatted_header.alignment = copy(
                reference_header.alignment
            )

            formatted_header.number_format = (
                reference_header.number_format
            )

            formatted_header.protection = copy(
                reference_header.protection
            )

    # Set all row heights in the evaluated workbook.
    for worksheet in workbook.worksheets:
        for row_number in range(
            1,
            worksheet.max_row + 1,
        ):
            worksheet.row_dimensions[
                row_number
            ].height = 25.00

    workbook.save(
        output_file
    )

    print("")
    print(
        f"Processed datasets: {processed}"
    )

    print(
        f"Skipped datasets:   {skipped}"
    )

    print(
        f"Saved workbook:      "
        f"{output_file.resolve()}"
    )


# ------------------
#  4 - Main Program
# ------------------

if __name__ == "__main__":
    process_workbook(
        input_file = INPUT_FILE,
        output_file = OUTPUT_FILE,
        sheet_configs = SHEET_CONFIGS,
        n_sim = N_SIM,
        seed = SEED,
    )
