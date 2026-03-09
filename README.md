# XLSX-sheet-combiner

A command-line tool that scans a folder of Excel files, finds a named sheet in each one, and combines all matching sheets into a single timestamped output file. Handles large datasets — loads each file individually to keep memory usage bounded, shows live progress, skips already-processed files automatically, and logs every warning and error to a file.

![Runtime GIF](./media/runtime_sample.gif)
---

## Requirements

- Python 3.10+
- Dependencies: `openpyxl`, `tqdm`

---

## Installation

**1. Clone or download the repository**

```
git clone https://www.github.com/hamidurrk/xlsx-sheet-combiner.git
cd xlsx-sheet-combiner
```

**2. Create and activate a virtual environment**

```bash
# Windows (PowerShell)
python -m venv .venv
& .venv\Scripts\Activate.ps1

# macOS / Linux
python3 -m venv .venv
source .venv/bin/activate
```

**3. Install dependencies**

```
pip install -r requirements.txt
```

---

## Usage

**1. Drop your `.xlsx` files into the `data/` folder.**

**2. Run the script:**

```
python main.py
```

**3. Answer the prompts:**

```
--- Settings ---
Target sheet name: 
Header row number (1-based): 
Data start row number (1-based): 
Rows to remove from the end of each file (0 = none): 
```

| Prompt | What it means |
|---|---|
| **Target sheet name** | The exact name of the worksheet tab to extract from each file |
| **Header row number** | Which row (1-based) in the sheet contains the column headers — written once to the output |
| **Data start row number** | From which row (1-based) data rows begin — rows above this are ignored |
| **Rows to remove from the end** | How many trailing rows to drop from each file (e.g. totals or footnotes). `0` means no trimming. Dropped rows are printed to the terminal |

All four values are saved to `settings/defaults.json` after each run. On subsequent runs they appear in `[brackets]` — press **Enter** to reuse them, or type a new value to override.

**4. Find your results in `output/`:**

```
output/
  combined_2026-03-09_143022.xlsx   ← combined data
  run_2026-03-09_143022.log         ← per-run log
```

---

## Skipping already-combined files

The tool tracks every processed file in `settings/combined_history.json`. On each run, files that were already combined are skipped automatically and listed at startup:

```
Skipping 3 already-combined file(s):
  january.xlsx  →  combined_2026-03-09_143022.xlsx
  february.xlsx  →  combined_2026-03-09_143022.xlsx
  march.xlsx  →  combined_2026-03-09_143022.xlsx
```

If a file is **modified** after being combined (its size or timestamp changes), it will be re-processed on the next run.

To reset the history and re-process all files from scratch:

```
python main.py --clear-history
```

---

## Options

| Flag | Effect |
|---|---|
| `--clear-history` | Deletes `settings/combined_history.json` and exits. The next normal run will process all files in `data/` |

---

## How it works

- Each `.xlsx` file in `data/` is opened individually and closed before moving to the next — memory stays bounded to a single file at a time.
- The **header row** is taken from the first valid file and written to the output exactly once.
- **Data rows** (from `data_start_row` onward) from every matching file are appended in sorted filename order.
- **Trailing rows** (`trim_rows`) are sliced off each file's data before writing; their contents are printed to the terminal and logged.
- Files where the target sheet is **missing** or **unreadable** are skipped with a warning — the rest of the run continues. These files are never recorded in history so they will be retried on the next run.
- Pressing **Ctrl+C** at any time exits cleanly with a short message.

---

## Output & Logs

Every run produces two files in `output/`, both sharing the same timestamp:

| File | Contents |
|---|---|
| `combined_YYYY-MM-DD_HHMMSS.xlsx` | The merged Excel file with a single header and all data rows |
| `run_YYYY-MM-DD_HHMMSS.log` | Timestamped log of the run: settings used, rows written per file, trimmed rows, any warnings, and errors |

---

## Project structure

```
xlsx-sheet-combiner/
├── settings/
│   ├── __init__.py
│   ├── config.py                    # Path constants and directory setup
│   ├── defaults.json                # Saved prompt settings (auto-generated, git-ignored)
│   └── combined_history.json        # Tracks which files have been combined (auto-generated, git-ignored)
├── data/                            # Place your input .xlsx files here
├── output/                          # Combined output and logs are written here
├── main.py                          # Main script
└── requirements.txt                 # Python dependencies
```
