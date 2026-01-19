# Grades Distributor Tool

Python script to split each student's provided total grade (from a column or a global value) across bounded parts with per-part caps, validate, and export a formatted Excel file.

## Features
- Reads Excel or CSV with a student name column; optionally reads a per-student total column.
- Generates constrained distributions so each row's parts sum to the row's total (or a global fallback) without exceeding per-part caps (either one cap for all parts or a list like 5,4,6).
- Flags rows with errors (sum mismatch or part exceeds max).
- Color-highlights rows: green for OK, red for warning.
- Adds a reference row showing per-part caps, and a Summary sheet (counts + names with errors).
- Comes with a PowerShell helper (run_tool.ps1).
- Customizable column names, colors, seed, output path.
- Generates a sample input file for quick testing.

## Quick Start
1) Install deps (inside your Python env):
# Grades Distributor Tool

Python script to split each student's total grade (from a column or a global value) across parts with per-part caps, validate, and export a formatted Excel file.

## Features
- Reads Excel or CSV with a student name column; optionally reads a per-student total column.
- Generates distributions so each row's parts sum to the row total (or a global fallback) without exceeding per-part caps (single cap or a list like 5,4,6).
- Flags rows with errors (sum mismatch or part exceeds cap) and color-highlights: green for OK, red for warning.
- Inserts a reference row for part caps and a Summary sheet (counts of OK/error rows and names with errors).
- Customizable column names, colors, seed, and output path; can generate a sample input file for quick testing.
- PowerShell helper (run_tool.ps1) for non-technical users.

## Quick Start
1) Install dependencies (inside your Python env):
```bash
pip install -r requirements.txt
```
2) Create a sample input file (includes Name + Total):
```bash
python grades_tool.py sample.xlsx --total 20 --parts 4 --max 5 --make-sample
```
This writes `sample_input.xlsx` next to the script.

3a) Run using a total column in the input:
```bash
python grades_tool.py sample_input.xlsx --total-col Total --parts 4 --max 5 --output output.xlsx --name-col Name
```

3b) Run with one global total for everyone:
```bash
python grades_tool.py sample_input.xlsx --total 20 --parts 4 --max 5 --output output.xlsx --name-col Name
```

3c) Use per-part caps (length must equal parts):
```bash
python grades_tool.py sample_input.xlsx --total-col Total --parts 4 --max-list 5,4,6,5 --output output.xlsx --name-col Name
```

3d) Interactive helper (PowerShell):
```pwsh
./run_tool.ps1
```
It will prompt for input file, output file, parts count, caps (single or list), name column, total column or global total, and seed.

## Arguments
- `input` (positional): Input Excel/CSV file.
- `--total`: Global total per student (fallback if no per-row total).
- `--total-col`: Column name that holds each student's total.
- `--parts` (required): Number of grade parts.
- `--max`: Single cap per part (required unless using --max-list).
- `--max-list`: Comma-separated caps per part (e.g., `5,4,6,5`) overriding `--max`.
- `--name-col` (default: `Name`): Column with student names.
- `--output` (default: `output.xlsx`): Output Excel path.
- `--seed`: Random seed for reproducibility.
- `--warn-color` (default `FF9999`): Hex fill for rows with errors.
- `--ok-color` (default `CCFFCC`): Hex fill for valid rows.
- `--make-sample`: Create `sample_input.xlsx` and exit.

### File run_tool.ps1
- Interactive runner; invokes `.venv/Scripts/python.exe` and asks for the needed inputs. Edit default values at the top if desired.

## How it works
- For each student, read the per-row total from `--total-col` if provided; otherwise use `--total`.
- Generate part scores that sum to that total without exceeding caps (single max or `--max-list`).
- Validate that sum == target and each part <= cap; color rows with issues using the warn color.
- Export parts, Total, Errors, a reference row for caps, and a Summary sheet (OK/error counts and names with errors).

## Tips for resale
- Bundle a short before/after GIF showing Excel coloring.
- Add a simple price sheet and support contact in the README.
- Offer presets for common totals (e.g., 20, 25, 30) as ready commands.

## License
Choose a license before publishing (e.g., MIT for permissive use, or a commercial EULA if selling directly).
