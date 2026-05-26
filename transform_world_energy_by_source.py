#!/usr/bin/env python3
"""
Transform the wide Excel workbook "World Energy By Source.xlsx" into a tidy,
database-style CSV.

Input workbook structure expected:
- Sheet "Final Energy"
- Sheet "Useful Energy"
- Sheet "Efficiency"
- Source names in the header row, with years in the column immediately to the left.

Output CSV structure:
- one row per year and source
- final_energy and useful_energy as numeric values from the workbook
- efficiency as useful_energy / final_energy only when the Efficiency sheet marks
  that year/source as relevant
- inactive year/source combinations are kept by default with blank efficiency and
  is_relevant_energy = false. Use --drop-inactive to remove those rows.

Example:
    python transform_world_energy_by_source.py \
        --input "World Energy By Source.xlsx" \
        --output "world_energy_by_source_database.csv"

Optional sparse output:
    python transform_world_energy_by_source.py \
        --input "World Energy By Source.xlsx" \
        --output "world_energy_by_source_database_active_only.csv" \
        --drop-inactive
"""

from __future__ import annotations

import argparse
import csv
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

REQUIRED_SHEETS = ("Final Energy", "Useful Energy", "Efficiency")
OUTPUT_COLUMNS = [
    "year",
    "source",
    "final_energy",
    "useful_energy",
    "efficiency",
    "is_relevant_energy",
]


def normalize_source_name(value: Any) -> str:
    """Return a clean source name for use in the CSV."""
    return str(value).strip()


def clean_number(value: Any) -> Optional[float]:
    """Convert Excel numeric cells to floats, preserving blanks as None."""
    if value is None or value == "":
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        raise ValueError(f"Expected a numeric value, got {value!r}")


def find_table_layout(ws: Worksheet) -> Tuple[int, int, List[str]]:
    """
    Find the table header row, year column, and source headers.

    The workbook has blank leading columns, so this function searches the first
    rows for a row containing multiple text headers. The year column is assumed
    to be immediately before the first source column.
    """
    for row_idx in range(1, min(ws.max_row, 20) + 1):
        row_values = [ws.cell(row_idx, col_idx).value for col_idx in range(1, ws.max_column + 1)]

        source_cells = []
        for col_idx, value in enumerate(row_values, start=1):
            if isinstance(value, str) and value.strip():
                source_cells.append((col_idx, normalize_source_name(value)))

        if len(source_cells) >= 2:
            first_source_col = source_cells[0][0]
            year_col = first_source_col - 1
            if year_col < 1:
                raise ValueError(f"Could not identify a year column in sheet {ws.title!r}")

            sources = [source for _, source in source_cells]
            return row_idx, year_col, sources

    raise ValueError(f"Could not find a source header row in sheet {ws.title!r}")


def read_energy_sheet(ws: Worksheet) -> Tuple[List[int], List[str], Dict[Tuple[int, str], Optional[float]]]:
    """Read a wide energy sheet into a dictionary keyed by (year, source)."""
    header_row, year_col, sources = find_table_layout(ws)
    first_source_col = year_col + 1

    data: Dict[Tuple[int, str], Optional[float]] = {}
    years: List[int] = []

    for row_idx in range(header_row + 1, ws.max_row + 1):
        raw_year = ws.cell(row_idx, year_col).value
        if raw_year is None or raw_year == "":
            continue

        try:
            year = int(raw_year)
        except (TypeError, ValueError):
            raise ValueError(f"Expected a year in {ws.title!r} row {row_idx}, got {raw_year!r}")

        years.append(year)
        for offset, source in enumerate(sources):
            col_idx = first_source_col + offset
            data[(year, source)] = clean_number(ws.cell(row_idx, col_idx).value)

    return years, sources, data


def read_relevance_mask(ws: Worksheet) -> Tuple[List[int], List[str], Dict[Tuple[int, str], bool]]:
    """
    Read the Efficiency sheet as a relevance mask.

    A non-empty efficiency cell means that source was relevant in that year.
    A blank efficiency cell means there was no relevant energy from that source
    in that year, so efficiency is not applicable.

    This uses formula/value presence rather than cached formula results, so it
    still works when Excel formula caches are unavailable.
    """
    header_row, year_col, sources = find_table_layout(ws)
    first_source_col = year_col + 1

    years: List[int] = []
    relevance: Dict[Tuple[int, str], bool] = {}

    for row_idx in range(header_row + 1, ws.max_row + 1):
        raw_year = ws.cell(row_idx, year_col).value
        if raw_year is None or raw_year == "":
            continue

        try:
            year = int(raw_year)
        except (TypeError, ValueError):
            raise ValueError(f"Expected a year in {ws.title!r} row {row_idx}, got {raw_year!r}")

        years.append(year)
        for offset, source in enumerate(sources):
            col_idx = first_source_col + offset
            cell_value = ws.cell(row_idx, col_idx).value
            relevance[(year, source)] = cell_value not in (None, "")

    return years, sources, relevance


def validate_same_structure(
    final_years: List[int],
    useful_years: List[int],
    efficiency_years: List[int],
    final_sources: List[str],
    useful_sources: List[str],
    efficiency_sources: List[str],
) -> None:
    """Make sure all three sheets describe the same year/source grid."""
    if final_years != useful_years or final_years != efficiency_years:
        raise ValueError("The three sheets do not contain the same year sequence.")

    if final_sources != useful_sources or final_sources != efficiency_sources:
        raise ValueError("The three sheets do not contain the same source columns.")


def build_records(input_path: Path, drop_inactive: bool = False) -> List[Dict[str, Any]]:
    """Build normalized records from the workbook."""
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    # data_only=True reads numeric values for Final/Useful sheets.
    values_wb = load_workbook(input_path, data_only=True, read_only=False)
    # data_only=False lets us identify which Efficiency cells have formulas/values.
    formulas_wb = load_workbook(input_path, data_only=False, read_only=False)

    missing = [sheet for sheet in REQUIRED_SHEETS if sheet not in values_wb.sheetnames]
    if missing:
        raise ValueError(f"Missing required sheet(s): {', '.join(missing)}")

    final_years, final_sources, final_energy = read_energy_sheet(values_wb["Final Energy"])
    useful_years, useful_sources, useful_energy = read_energy_sheet(values_wb["Useful Energy"])
    efficiency_years, efficiency_sources, relevance = read_relevance_mask(formulas_wb["Efficiency"])

    validate_same_structure(
        final_years,
        useful_years,
        efficiency_years,
        final_sources,
        useful_sources,
        efficiency_sources,
    )

    records: List[Dict[str, Any]] = []

    for year in final_years:
        for source in final_sources:
            is_relevant = relevance.get((year, source), False)

            if drop_inactive and not is_relevant:
                continue

            final_value = final_energy.get((year, source))
            useful_value = useful_energy.get((year, source))

            efficiency: Optional[float]
            if is_relevant and final_value not in (None, 0):
                efficiency = (useful_value or 0.0) / final_value
            else:
                efficiency = None

            records.append(
                {
                    "year": year,
                    "source": source,
                    "final_energy": final_value if final_value is not None else "",
                    "useful_energy": useful_value if useful_value is not None else "",
                    "efficiency": efficiency if efficiency is not None else "",
                    "is_relevant_energy": str(is_relevant).lower(),
                }
            )

    return records


def write_csv(records: Iterable[Dict[str, Any]], output_path: Path) -> None:
    """Write records to CSV using a stable, database-friendly column order."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8") as csv_file:
        writer = csv.DictWriter(csv_file, fieldnames=OUTPUT_COLUMNS)
        writer.writeheader()
        writer.writerows(records)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Convert World Energy By Source.xlsx into a normalized database-style CSV."
    )
    parser.add_argument(
        "--input",
        default="World Energy By Source.xlsx",
        help="Path to the input Excel workbook.",
    )
    parser.add_argument(
        "--output",
        default="world_energy_by_source_database.csv",
        help="Path to the output CSV file.",
    )
    parser.add_argument(
        "--drop-inactive",
        action="store_true",
        help="Drop year/source rows where the Efficiency sheet is blank. By default, they are kept with blank efficiency.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    records = build_records(Path(args.input), drop_inactive=args.drop_inactive)
    write_csv(records, Path(args.output))
    print(f"Wrote {len(records):,} rows to {args.output}")


if __name__ == "__main__":
    main()
