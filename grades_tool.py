import argparse
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import List, Sequence

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font


@dataclass
class Config:
    total: int | None
    total_column: str | None
    parts: int
    max_per_part: int
    max_list: list[int] | None
    name_column: str
    output: Path
    input_path: Path
    random_seed: int | None
    warn_color: str
    ok_color: str
    make_sample: bool


def parse_args(argv: Sequence[str]) -> Config:
    parser = argparse.ArgumentParser(
        description="Distribute total grade into bounded parts and export a formatted Excel file.",
    )
    parser.add_argument("input", help="Input Excel or CSV file containing a student name column")
    parser.add_argument("--total", type=int, help="Target total grade per student (fallback if no column)")
    parser.add_argument("--total-col", dest="total_column", help="Column that holds each student's total grade")
    parser.add_argument("--parts", type=int, required=True, help="Number of grade parts/columns")
    parser.add_argument("--max", dest="max_per_part", type=int, help="Maximum allowed per part (when no --max-list)")
    parser.add_argument(
        "--max-list",
        help="Comma-separated maxima per part, e.g. 5,4,6 (length must equal --parts). Overrides --max",
    )
    parser.add_argument("--name-col", default="Name", help="Column name for student names in the input file")
    parser.add_argument("--output", default="output.xlsx", help="Output Excel file path")
    parser.add_argument("--seed", dest="random_seed", type=int, help="Random seed for reproducibility")
    parser.add_argument(
        "--warn-color",
        default="FF9999",
        help="Fill color (hex) for rows with errors (default: FF9999)",
    )
    parser.add_argument(
        "--ok-color",
        default="CCFFCC",
        help="Fill color (hex) for rows without errors (default: CCFFCC)",
    )
    parser.add_argument(
        "--make-sample",
        action="store_true",
        help="Generate a sample input file next to the script and exit",
    )
    args = parser.parse_args(argv)

    max_list: list[int] | None = None

    if args.total is None and args.total_column is None:
        parser.error("Provide --total or --total-col to supply student totals.")

    if args.max_list:
        try:
            max_list = [int(x.strip()) for x in args.max_list.split(",") if x.strip() != ""]
        except ValueError:
            parser.error("--max-list must be comma-separated integers")
        if len(max_list) != args.parts:
            parser.error("--max-list length must equal --parts")

    if max_list is None and args.max_per_part is None:
        parser.error("Provide --max or --max-list to set per-part caps.")

    return Config(
        total=args.total,
        total_column=args.total_column,
        parts=args.parts,
        max_per_part=args.max_per_part,
        max_list=max_list,
        name_column=args.name_col,
        output=Path(args.output),
        input_path=Path(args.input),
        random_seed=args.random_seed,
        warn_color=args.warn_color,
        ok_color=args.ok_color,
        make_sample=args.make_sample,
    )


def write_sample(path: Path, name_column: str = "Name", total_column: str = "Total") -> None:
    sample = pd.DataFrame({
        name_column: ["Alice", "Bob", "Carlos", "Dana"],
        total_column: [20, 18, 15, 12],
    })
    path = path.with_suffix(".xlsx")
    sample.to_excel(path, index=False)
    print(f"Sample file created at: {path}")


def read_input(input_path: Path, name_column: str, total_column: str | None) -> pd.DataFrame:
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    if input_path.suffix.lower() == ".csv":
        df = pd.read_csv(input_path)
    else:
        df = pd.read_excel(input_path)

    if name_column not in df.columns:
        raise ValueError(
            f"Expected column '{name_column}' in input file. Found columns: {list(df.columns)}"
        )

    cols = [name_column]
    if total_column:
        if total_column not in df.columns:
            raise ValueError(
                f"Expected total column '{total_column}' in input file. Found columns: {list(df.columns)}"
            )
        cols.append(total_column)
    return df[cols].copy()


def generate_distribution(total: int, caps: Sequence[int], max_tries: int = 2000) -> np.ndarray:
    parts = len(caps)
    if sum(caps) < total:
        raise ValueError("Impossible constraints: sum(max_list) < total")
    if total < 0 or parts <= 0 or any(c < 0 for c in caps):
        raise ValueError("Constraints must be non-negative and parts>0")

    for _ in range(max_tries):
        # Start with a random split, then adjust.
        values = np.array([np.random.randint(0, cap + 1) for cap in caps], dtype=int)
        diff = total - values.sum()

        attempts = 0
        while diff != 0 and attempts < 10_000:
            idx = np.random.randint(0, parts)
            cap = caps[idx]
            if diff > 0 and values[idx] < cap:
                values[idx] += 1
                diff -= 1
            elif diff < 0 and values[idx] > 0:
                values[idx] -= 1
                diff += 1
            attempts += 1

        if values.sum() == total and np.all(values <= caps):
            return values

    raise ValueError("Failed to generate a valid distribution within constraints")


def validate_distribution(values: np.ndarray, total: int, caps: Sequence[int]) -> list[str]:
    errors: list[str] = []
    s = int(values.sum())
    if s != total:
        errors.append(f"Sum {s} != target {total}")
    if np.any(values > caps):
        errors.append("A part exceeds its cap")
    return errors


def write_output(
    df: pd.DataFrame,
    parts_values: list[np.ndarray],
    errors: list[list[str]],
    output_path: Path,
    parts: int,
    warn_color: str,
    ok_color: str,
    name_column: str,
    caps: Sequence[int],
) -> None:
    part_cols = [f"Part_{i+1}" for i in range(parts)]
    for idx, col in enumerate(part_cols):
        df[col] = [int(vals[idx]) for vals in parts_values]

    df["Total"] = [int(vals.sum()) for vals in parts_values]
    df["Errors"] = ["; ".join(err) for err in errors]

    cap_row = {name_column: "Max per part"}
    for col_name, cap in zip(part_cols, caps):
        cap_row[col_name] = int(cap)
    cap_row["Total"] = int(sum(caps))
    cap_row["Errors"] = ""

    df_out = pd.concat([pd.DataFrame([cap_row]), df], ignore_index=True)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    df_out.to_excel(output_path, index=False)

    # Summary sheet
    total_students = len(df)
    error_flags = [len(e) > 0 for e in errors]
    error_count = sum(error_flags)
    ok_count = total_students - error_count
    error_names = [df.iloc[i][name_column] for i, flag in enumerate(error_flags) if flag]

    summary_rows = [
        {"Metric": "Total students", "Value": total_students},
        {"Metric": "OK rows", "Value": ok_count},
        {"Metric": "Rows with errors", "Value": error_count},
    ]
    if error_names:
        summary_rows.append({"Metric": "Names with errors", "Value": ", ".join(map(str, error_names))})

    with pd.ExcelWriter(output_path, mode="a", if_sheet_exists="replace") as writer:
        pd.DataFrame(summary_rows).to_excel(writer, sheet_name="Summary", index=False)

    wb = load_workbook(output_path)
    ws = wb.active

    warn_fill = PatternFill(start_color=warn_color, end_color=warn_color, fill_type="solid")
    ok_fill = PatternFill(start_color=ok_color, end_color=ok_color, fill_type="solid")
    bold_font = Font(bold=True)

    # Header styling
    for cell in ws[1]:
        cell.font = bold_font

    # Apply row-level highlighting
    error_col_idx = df_out.columns.get_loc("Errors") + 1
    for row in range(2, ws.max_row + 1):
        has_error = bool(ws.cell(row=row, column=error_col_idx).value)
        fill = warn_fill if has_error else ok_fill
        for col in range(1, ws.max_column + 1):
            ws.cell(row=row, column=col).fill = fill

    wb.save(output_path)


def process(cfg: Config) -> None:
    if cfg.make_sample:
        write_sample(Path("sample_input"), name_column=cfg.name_column, total_column=cfg.total_column or "Total")
        return

    if cfg.random_seed is not None:
        np.random.seed(cfg.random_seed)

    df = read_input(cfg.input_path, cfg.name_column, cfg.total_column)
    parts_values: list[np.ndarray] = []
    errors: list[list[str]] = []

    caps: list[int] = cfg.max_list if cfg.max_list is not None else [cfg.max_per_part] * cfg.parts

    def resolve_total(row_total: object) -> int | None:
        if row_total is None or (isinstance(row_total, float) and pd.isna(row_total)):
            return None
        try:
            return int(row_total)
        except (TypeError, ValueError):
            return None

    for _, row in df.iterrows():
        target_total = None
        if cfg.total_column and cfg.total_column in row:
            target_total = resolve_total(row[cfg.total_column])
        if target_total is None:
            target_total = cfg.total

        row_errors: list[str] = []
        if target_total is None:
            row_errors.append("Missing total (provide --total or a total column)")
            parts_values.append(np.zeros(cfg.parts, dtype=int))
            errors.append(row_errors)
            continue

        if target_total < 0:
            row_errors.append("Total is negative")
        if target_total > sum(caps):
            row_errors.append("Total exceeds sum of part caps")

        if row_errors:
            parts_values.append(np.zeros(cfg.parts, dtype=int))
            errors.append(row_errors)
            continue

        values = generate_distribution(target_total, caps)
        err = validate_distribution(values, target_total, caps)
        parts_values.append(values)
        errors.append(err)

    write_output(
        df,
        parts_values,
        errors,
        cfg.output,
        cfg.parts,
        cfg.warn_color,
        cfg.ok_color,
        cfg.name_column,
        caps,
    )
    print(f"Created file: {cfg.output}")


def main(argv: Sequence[str] | None = None) -> None:
    cfg = parse_args(argv if argv is not None else sys.argv[1:])
    try:
        process(cfg)
    except Exception as exc:  # surface concise errors to user
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
