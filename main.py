import os
import sys
import json
import signal
import glob
import logging
import argparse
from datetime import datetime

import openpyxl
from tqdm import tqdm

from settings.config import DATA_DIR, OUTPUT_DIR, DEFAULTS_FILE, HISTORY_FILE

def setup_logger(log_path: str) -> logging.Logger:
    logger = logging.getLogger('xlsx_combiner')
    logger.setLevel(logging.DEBUG)
    fmt = logging.Formatter(
        '%(asctime)s [%(levelname)s] %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S',
    )
    fh = logging.FileHandler(log_path, encoding='utf-8')
    fh.setFormatter(fmt)
    logger.addHandler(fh)
    return logger

def file_fingerprint(filepath: str) -> tuple[float, int]:
    st = os.stat(filepath)
    return (st.st_mtime, st.st_size)

def load_history() -> dict:
    if not os.path.exists(HISTORY_FILE):
        return {}
    try:
        with open(HISTORY_FILE, 'r', encoding='utf-8') as f:
            data = json.load(f)
        if isinstance(data, dict):
            return data
    except (json.JSONDecodeError, OSError):
        pass
    return {}


def save_history(history: dict) -> None:
    with open(HISTORY_FILE, 'w', encoding='utf-8') as f:
        json.dump(history, f, indent=2)


def clear_history() -> None:
    if not os.path.exists(HISTORY_FILE):
        print("No history file found — nothing to clear.")
        return
    os.remove(HISTORY_FILE)
    print("Combined history cleared. All files will be processed on the next run.")


def filter_new_files(files: list[str], history: dict) -> list[str]:
    new_files = []
    skipped = []
    for filepath in files:
        filename = os.path.basename(filepath)
        entry = history.get(filename)
        if entry:
            mtime, size = file_fingerprint(filepath)
            if entry.get('mtime') == mtime and entry.get('size') == size:
                skipped.append(filename)
                continue
        new_files.append(filepath)

    if skipped:
        print(f"Skipping {len(skipped)} already-combined file(s):")
        for name in skipped:
            print(f"  {name}  →  {history[name]['combined_into']}")
        print()

    return new_files

def load_defaults() -> dict:
    if not os.path.exists(DEFAULTS_FILE):
        return {}
    try:
        with open(DEFAULTS_FILE, 'r', encoding='utf-8') as f:
            data = json.load(f)
        if isinstance(data, dict):
            return data
    except (json.JSONDecodeError, OSError):
        pass
    return {}


def save_defaults(sheet_name: str, header_row: int, data_start_row: int, trim_rows: int) -> None:
    payload = {
        'sheet_name': sheet_name,
        'header_row': header_row,
        'data_start_row': data_start_row,
        'trim_rows': trim_rows,
    }
    with open(DEFAULTS_FILE, 'w', encoding='utf-8') as f:
        json.dump(payload, f, indent=2)

def _prompt_str(prompt: str, default: str | None) -> str:
    if default:
        display = f"{prompt} [{default}]: "
    else:
        display = f"{prompt}: "
    while True:
        value = input(display).strip()
        if not value and default:
            return default
        if value:
            return value
        print("  This field is required.")


def _prompt_int(prompt: str, default: int | None, minimum: int = 1) -> int:
    if default is not None:
        display = f"{prompt} [{default}]: "
    else:
        display = f"{prompt}: "
    while True:
        raw = input(display).strip()
        if not raw and default is not None:
            return default
        try:
            value = int(raw)
            if value < minimum:
                print(f"  Must be at least {minimum}.")
                continue
            return value
        except ValueError:
            print("  Please enter a whole number.")

def prompt_settings(defaults: dict) -> tuple[str, int, int, int]:
    print("\n--- Settings ---")
    sheet_name = _prompt_str(
        "Target sheet name",
        defaults.get('sheet_name'),
    )
    header_row = _prompt_int(
        "Header row number (1-based)",
        defaults.get('header_row'),
        minimum=1,
    )
    data_start_row = _prompt_int(
        "Data start row number (1-based)",
        defaults.get('data_start_row'),
        minimum=1,
    )
    trim_rows = _prompt_int(
        "Rows to remove from the end of each file (0 = none)",
        defaults.get('trim_rows', 0),
        minimum=0,
    )
    save_defaults(sheet_name, header_row, data_start_row, trim_rows)
    print()
    return sheet_name, header_row, data_start_row, trim_rows

def get_xlsx_files() -> list[str]:
    files = sorted(glob.glob(os.path.join(DATA_DIR, '*.xlsx')))
    if not files:
        print(f"Error: No .xlsx files found in {DATA_DIR}", file=sys.stderr)
        sys.exit(1)
    return files

def stream_sheet(
    filepath: str,
    sheet_name: str,
    header_row: int,
    data_start_row: int,
    logger: logging.Logger,
):
    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
    except Exception as exc:
        msg = f"Could not open '{os.path.basename(filepath)}': {exc}"
        tqdm.write(f"Warning: {msg}", file=sys.stderr)
        logger.warning(msg)
        return

    if sheet_name not in wb.sheetnames:
        msg = f"Sheet '{sheet_name}' not found in '{os.path.basename(filepath)}' — skipping."
        tqdm.write(f"Warning: {msg}", file=sys.stderr)
        logger.warning(msg)
        wb.close()
        return

    ws = wb[sheet_name]
    try:
        for row_idx, row in enumerate(ws.iter_rows(), start=1):
            values = tuple(cell.value for cell in row)
            if row_idx == header_row:
                yield ('header', values)
            if row_idx >= data_start_row:
                yield ('data', values)
    finally:
        wb.close()

def combine_sheets(
    files: list[str],
    sheet_name: str,
    header_row: int,
    data_start_row: int,
    trim_rows: int,
    output_path: str,
    logger: logging.Logger,
) -> tuple[int, list[str]]:
    out_wb = openpyxl.Workbook()
    out_ws = out_wb.active
    out_ws.title = "Combined"

    header_written = False
    total_rows = 0
    processed_files: list[str] = []
    partial_save = False

    try:
        file_bar = tqdm(files, desc="Files", unit="file", position=0)
        for filepath in file_bar:
            filename = os.path.basename(filepath)
            file_bar.set_postfix(file=filename)

            file_data_rows = 0
            header_for_this_file = None
            pending_data: list = []

            for kind, values in stream_sheet(filepath, sheet_name, header_row, data_start_row, logger):
                if kind == 'header':
                    header_for_this_file = values
                else:
                    pending_data.append(values)

            if header_for_this_file is None and not pending_data:
                # sheet was missing or file unreadable — already warned and logged
                continue

            # Trim trailing rows if requested
            if trim_rows > 0 and pending_data:
                dropped = pending_data[-trim_rows:]
                pending_data = pending_data[:-trim_rows]
                tqdm.write(f"  {filename}: removing {len(dropped)} row(s) from the end:")
                for row_values in dropped:
                    tqdm.write(f"    {list(row_values)}")
                logger.info(f"{filename}: trimmed {len(dropped)} trailing row(s): {[list(r) for r in dropped]}")

            if not header_written and header_for_this_file is not None:
                out_ws.append(list(header_for_this_file))
                header_written = True

            row_bar = tqdm(
                pending_data,
                desc=f"  {filename}",
                unit="row",
                position=1,
                leave=False,
            )
            for row_values in row_bar:
                out_ws.append(list(row_values))
                file_data_rows += 1

            total_rows += file_data_rows
            processed_files.append(filepath)
            tqdm.write(f"  {filename}: {file_data_rows} data rows written.")
            logger.info(f"{filename}: {file_data_rows} data rows written.")

        partial_save = True
        out_wb.save(output_path)
    except Exception as exc:
        if partial_save:
            # Save whatever was collected before the error
            try:
                out_wb.save(output_path)
                tqdm.write(f"\nPartial output saved to: {output_path}")
                logger.error(f"Run aborted mid-way ({exc}). Partial output saved to: {output_path}")
            except Exception as save_exc:
                logger.error(f"Run aborted ({exc}). Could not save partial output: {save_exc}")
        else:
            logger.error(f"Run aborted before any output was saved: {exc}")
        raise
    finally:
        out_wb.close()

    return total_rows, processed_files

def _sigint_handler(sig, frame):
    print("\n\nAborted by user (Ctrl+C). No output was saved.", file=sys.stderr)
    sys.exit(1)

def main():
    parser = argparse.ArgumentParser(description="Combine a named sheet from multiple Excel files.")
    parser.add_argument(
        '--clear-history',
        action='store_true',
        help="Clear the combined-file history and exit. Next run will re-process all files.",
    )
    args = parser.parse_args()

    signal.signal(signal.SIGINT, _sigint_handler)

    if args.clear_history:
        clear_history()
        sys.exit(0)

    try:
        defaults = load_defaults()
        history = load_history()
        sheet_name, header_row, data_start_row, trim_rows = prompt_settings(defaults)
        files = get_xlsx_files()
        files = filter_new_files(files, history)

        if not files:
            print("All files in data/ have already been combined. Nothing to do.")
            sys.exit(0)

        timestamp = datetime.now().strftime('%Y-%m-%d_%H%M%S')
        output_path = os.path.join(OUTPUT_DIR, f'combined_{timestamp}.xlsx')
        log_path = os.path.join(OUTPUT_DIR, f'run_{timestamp}.log')
        logger = setup_logger(log_path)

        logger.info(f"Run started. Sheet: '{sheet_name}', header row: {header_row}, data start row: {data_start_row}, trim rows: {trim_rows}")
        logger.info(f"Processing {len(files)} new file(s) from: {DATA_DIR}")

        print(f"Found {len(files)} new file(s). Combining sheet '{sheet_name}'...\n")
        total, processed_files = combine_sheets(files, sheet_name, header_row, data_start_row, trim_rows, output_path, logger)

        output_basename = os.path.basename(output_path)
        for filepath in processed_files:
            filename = os.path.basename(filepath)
            mtime, size = file_fingerprint(filepath)
            history[filename] = {
                'mtime': mtime,
                'size': size,
                'combined_into': output_basename,
            }
        save_history(history)

        logger.info(f"Run complete. {total} data rows written to: {output_path}")
        print(f"\nDone. {total} data rows written to:\n  {output_path}")
        print(f"Log: {log_path}")

    except SystemExit:
        raise
    except Exception as exc:
        print(f"\nError: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
