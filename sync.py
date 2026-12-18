"""Clean a messy CSV or Excel file and sync it to a CSV file or a Google Sheet.

Rows are matched on one key column, so running it twice never adds duplicates.
Nothing is saved unless you pass --write.
"""

import argparse
import contextlib
import csv
import json
import os
import re
import sys
import zipfile
from datetime import datetime, time
from decimal import Decimal, InvalidOperation
from pathlib import Path

HERE = Path(__file__).resolve().parent


class SyncError(Exception):
    """A problem the person running the script has to fix."""


# --- Cleaning -----------------------------------------------------------------
# Each cleaner returns the clean text, or raises ValueError with the reason.


def clean_text(value, spec):
    if value[0] in "=+-@":
        raise ValueError(f"looks like a spreadsheet formula: {value!r}")
    if re.fullmatch(r"#(N/A|REF!|VALUE!|DIV/0!|NAME\?|NUM!|NULL!)", value):
        raise ValueError(f"is a spreadsheet error: {value!r}")
    return value.upper() if spec.get("case") == "upper" else value


def clean_date(value, spec):
    for date_format in [*spec["formats"], "%Y-%m-%d"]:
        try:
            return datetime.strptime(value, date_format).strftime("%Y-%m-%d")
        except ValueError:
            continue
    raise ValueError(f"is not a valid date: {value!r}")


def clean_email(value, spec):
    if not re.fullmatch(r"[\w.%+-]+@[\w-]+(\.[\w-]+)+", value) or value[0] in "+-":
        raise ValueError(f"is not a valid email: {value!r}")
    return value.lower()


def clean_phone_us(value, spec):
    digits = re.sub(r"[\s().+-]", "", value)
    if len(digits) == 11 and digits.startswith("1"):
        digits = digits[1:]
    if not re.fullmatch(r"[0-9]{10}", digits):
        raise ValueError(f"is not a 10-digit US number: {value!r}")
    return f"{digits[:3]}-{digits[3:6]}-{digits[6:]}"


def clean_money(value, spec):
    amount = re.sub(r"USD|[$\s]", "", value.upper())
    if amount.startswith("(") and amount.endswith(")"):
        amount = "-" + amount[1:-1]
    if not re.fullmatch(r"-?([0-9]+|[0-9]{1,3}(,[0-9]{3})+)(\.[0-9]{1,2})?", amount):
        raise ValueError(f"is not a valid amount: {value!r}")
    return f"{Decimal(amount.replace(',', '')) + 0:.2f}"


def clean_choice(value, spec):
    if value.lower() not in spec["choices"]:
        raise ValueError(f"is not a known value: {value!r}")
    return spec["choices"][value.lower()]


CLEANERS = {
    "text": clean_text,
    "date": clean_date,
    "email": clean_email,
    "phone_us": clean_phone_us,
    "money": clean_money,
    "choice": clean_choice,
}


def clean_value(raw, spec):
    value = " ".join(raw.split())
    if value:
        return CLEANERS[spec["type"]](value, spec)
    if spec.get("required"):
        raise ValueError("is missing")
    return ""


def load_rules(path):
    try:
        rules = json.loads(Path(path).read_text(encoding="utf-8"))
    except FileNotFoundError:
        raise SyncError(f"Rules file not found: {path}")
    except json.JSONDecodeError as error:
        raise SyncError(f"{path} is not valid JSON: {error}")
    for name, spec in rules["columns"].items():
        if spec.get("type") not in CLEANERS:
            raise SyncError(f"Unknown type for column {name} in {path}: {spec.get('type')}")
    if not rules["columns"].get(rules["key"], {}).get("required"):
        raise SyncError(f"The key column {rules['key']} must be listed and required in {path}")
    return rules


# --- Reading --------------------------------------------------------------------
# Each reader returns the header and a list of (line number, cells as text).


def read_source(path, rules):
    kind = Path(path).suffix.lower()
    try:
        if kind in (".xlsx", ".xlsm"):
            return read_excel(path, rules.get("sheet"))
        if kind in (".xls", ".xlsb", ".ods"):
            raise SyncError(f"Can't read {kind} files. Open {path} in Excel and save it as .xlsx.")
        return read_csv(path, rules.get("encoding", "utf-8-sig"))
    except FileNotFoundError:
        raise SyncError(f"Source file not found: {path}")


def read_csv(path, encoding):
    try:
        with open(path, newline="", encoding=encoding) as source:
            reader = csv.reader(source)
            header = [name.strip() for name in next(reader, [])]
            last_line = reader.line_num
            rows = []
            for row in reader:
                rows.append((last_line + 1, row))
                last_line = reader.line_num
            return header, rows
    except UnicodeDecodeError:
        raise SyncError(f'{path} is not {encoding}. Set "encoding" in the rules file, e.g. "cp1252".')


def read_excel(path, sheet_name):
    try:
        import openpyxl
    except ImportError:
        raise SyncError("Excel files need one package: pip install -r requirements.txt")
    try:
        workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except (zipfile.BadZipFile, KeyError):
        raise SyncError(f"Can't read {path}. It may be damaged or protected with a password.")
    try:
        sheets = {sheet.title: sheet for sheet in workbook.worksheets}
        if sheet_name is None and len(sheets) == 1:
            sheet_name = next(iter(sheets))
        if sheet_name not in sheets:
            raise SyncError(f'Set "sheet" in the rules file to one of: {", ".join(sheets)}')
        sheet = sheets[sheet_name]
        sheet.reset_dimensions()  # some exports store the wrong table size
        table = [trim([cell_text(cell) for cell in row]) for row in sheet.iter_rows(values_only=True)]
    finally:
        workbook.close()
    table = trim(table)
    header = [name.strip() for name in table[0]] if table else []
    rows = [row + [""] * (len(header) - len(row)) for row in table[1:]]
    return header, list(enumerate(rows, start=2))


def cell_text(value):
    """Turn an Excel value into the text a CSV export would hold."""
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d" if value.time() == time() else "%Y-%m-%d %H:%M:%S")
    if isinstance(value, float):
        return f"{value:.15g}"  # Excel keeps 15 digits; the rest is rounding noise
    return str(value)


def trim(items):
    """Drop empty items from the end. Excel often keeps formatted but empty cells there."""
    while items and not items[-1]:
        items.pop()
    return items


def clean_file(path, rules):
    """Read the source file and sort every row into clean, duplicate, rejected or blank."""
    columns = rules["columns"]
    header, rows = read_source(path, rules)

    missing = [spec["from"] for spec in columns.values() if spec["from"] not in header]
    if missing:
        raise SyncError(f"Columns missing from {path}: {', '.join(missing)}")
    position = {name: header.index(spec["from"]) for name, spec in columns.items()}

    result = {"header": header, "read": len(rows), "blank": 0, "rejected": [], "duplicates": []}
    kept = {}
    for line, row in rows:
        if not any(cell.strip() for cell in row):
            result["blank"] += 1
            continue
        if len(row) != len(header):
            reason = f"has {len(row)} columns, expected {len(header)}"
            result["rejected"].append((line, reason, row))
            continue

        record, problems = {}, []
        for name, spec in columns.items():
            try:
                record[name] = clean_value(row[position[name]], spec)
            except ValueError as error:
                problems.append(f"{name} {error}")
        if problems:
            result["rejected"].append((line, "; ".join(problems), row))
            continue

        key = record[rules["key"]]
        if key in kept:
            old_line, old = kept[key]
            changed = [name for name in columns if old[name] != record[name]]
            result["duplicates"].append((key, line, old_line, changed))
        kept[key] = (line, record)

    result["clean"] = [record for _, record in kept.values()]
    return result


# --- Targets ------------------------------------------------------------------
# A target reads its whole table (header first) and writes only adds and updates.


class CsvTarget:
    def __init__(self, path):
        self.path = Path(path)
        self.name = str(path)

    def read(self):
        if not self.path.exists():
            return []
        with open(self.path, newline="", encoding="utf-8-sig") as existing:
            return list(csv.reader(existing))

    def write(self, table, columns, adds, updates):
        table = [list(row) for row in table] or [list(columns)]
        for index, values in updates.items():
            table[index][: len(values)] = values
        padding = [""] * (len(table[0]) - len(columns))
        table.extend(values + padding for values in adds)
        save_csv(self.path, table)


class SheetsTarget:
    def __init__(self, worksheet):
        self.worksheet = worksheet
        self.name = f"Google Sheet tab {worksheet.title!r}"

    def read(self):
        table = self.worksheet.get_all_values(value_render_option="UNFORMATTED_VALUE")
        return table if any(cell != "" for row in table for cell in row) else []

    def write(self, table, columns, adds, updates):
        def to_cells(values):
            types = [spec["type"] for spec in columns.values()]
            return [float(v) if v and t == "money" else v for v, t in zip(values, types)]

        last_column = column_letter(len(columns))
        new_rows = [to_cells(values) for values in adds]
        if not table:
            new_rows.insert(0, list(columns))
        data = [
            {"range": f"A{index + 1}:{last_column}{index + 1}", "values": [to_cells(values)]}
            for index, values in updates.items()
        ]
        if new_rows:
            first, last = len(table) + 1, len(table) + len(new_rows)
            if last > self.worksheet.row_count:
                self.worksheet.add_rows(last - self.worksheet.row_count)
            data.append({"range": f"A{first}:{last_column}{last}", "values": new_rows})
        # RAW keeps text as text: no formulas run and no IDs or dates get reformatted.
        self.worksheet.batch_update(data, value_input_option="RAW")


def column_letter(number):
    letters = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def save_csv(path, table):
    """Write to a temporary file first, so a failed run never leaves half a file."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.name + ".tmp")
    try:
        with open(temporary, "w", newline="", encoding="utf-8-sig") as output:
            csv.writer(output).writerows(table)
        os.replace(temporary, path)
    except PermissionError:
        temporary.unlink(missing_ok=True)
        raise SyncError(f"Can't write {path}. If it's open in Excel, close it and run again.")


def open_sheet():
    load_env(HERE / ".env")
    names = ("GOOGLE_APPLICATION_CREDENTIALS", "SHEET_ID", "SHEET_TAB")
    missing = [name for name in names if not os.environ.get(name)]
    if missing:
        raise SyncError(f"Set these in .env first: {', '.join(missing)}")
    credentials, sheet_id, tab = (os.environ[name] for name in names)
    if not Path(credentials).is_file():
        raise SyncError("GOOGLE_APPLICATION_CREDENTIALS does not point to a file.")
    try:
        import gspread
    except ImportError:
        raise SyncError("Google Sheets needs one package: pip install -r requirements.txt")
    try:
        client = gspread.service_account(
            filename=credentials, scopes=["https://www.googleapis.com/auth/spreadsheets"]
        )
    except ValueError:
        raise SyncError("The key file isn't a Google service account key. Download it again as JSON.")
    return client.open_by_key(sheet_id).worksheet(tab)


@contextlib.contextmanager
def google_errors_explained():
    """Turn Google's technical errors into one line that says what to do."""
    try:
        yield
    except SyncError:
        raise
    except Exception as error:
        message = explain_google_error(error)
        if message is None:
            raise
        raise SyncError(message) from error


def explain_google_error(error):
    from google.auth.exceptions import RefreshError, TransportError
    from gspread.exceptions import APIError, SpreadsheetNotFound, WorksheetNotFound
    from requests.exceptions import ConnectionError, Timeout

    if isinstance(error, (ConnectionError, Timeout, TransportError)):
        return "Can't reach Google. Check your connection and run again. Rows are never added twice."
    if isinstance(error, RefreshError):
        return "Google rejected the key file. The key may have been deleted, so create a new one."
    if isinstance(error, SpreadsheetNotFound):
        return "Google can't find that sheet. Check SHEET_ID in .env."
    if isinstance(error, WorksheetNotFound):
        return f"The Google Sheet has no tab named {os.environ['SHEET_TAB']!r}."
    if isinstance(error, PermissionError):
        error = error.__cause__  # gspread hides Google's answer in here
    if not isinstance(error, APIError):
        return None
    if error.code == 403 and "disabled" in error.error["message"]:
        return "Turn on the Google Sheets API in your Google Cloud project, then run again."
    if error.code == 403:
        key_file = Path(os.environ["GOOGLE_APPLICATION_CREDENTIALS"])
        email = json.loads(key_file.read_text(encoding="utf-8"))["client_email"]
        return f"Google refused access. Share the sheet with {email} as Editor, then run again."
    return f"Google answered: {error.error['message']} Wait a minute and run again."


def load_env(path):
    if not path.exists():
        return
    for line in path.read_text(encoding="utf-8").splitlines():
        name, separator, value = line.partition("=")
        if separator and not name.strip().startswith("#"):
            os.environ.setdefault(name.strip(), value.strip().strip("\"'"))


# --- Sync ---------------------------------------------------------------------


def same_value(existing, new, spec):
    if spec["type"] == "money" and existing != "":
        try:
            return Decimal(str(existing)) == Decimal(new or "NaN")
        except InvalidOperation:
            return False
    return str(existing) == new


def plan_changes(table, records, rules):
    """Compare clean records with the target. Rows found only in the target are left alone."""
    columns, width = rules["columns"], len(rules["columns"])
    if table and list(table[0][:width]) != list(columns):
        raise SyncError(
            f"The target's header doesn't match the rules file, so nothing was changed. "
            f"Expected: {', '.join(columns)}"
        )
    key_position = list(columns).index(rules["key"])
    rows_by_key = {}
    for index, row in enumerate(table[1:], start=1):
        key = str(row[key_position]) if len(row) > key_position else ""
        if key and key in rows_by_key:
            raise SyncError(f"The target already has {key} twice. Remove one and run again.")
        if key:
            rows_by_key[key] = index

    adds, updates, unchanged = [], {}, 0
    for record in records:
        values = list(record.values())
        index = rows_by_key.get(record[rules["key"]])
        if index is None:
            adds.append(values)
            continue
        existing = list(table[index][:width]) + [""] * (width - len(table[index]))
        if all(map(same_value, existing, values, columns.values())):
            unchanged += 1
        else:
            updates[index] = values
    return adds, updates, unchanged


def report(source, result, target, adds, updates, unchanged):
    print(f"Source: {source}")
    print(f"  {result['read']:>4} rows read")
    print(f"  {len(result['clean']):>4} clean")
    print(f"  {len(result['duplicates']):>4} duplicates merged")
    print(f"  {len(result['rejected']):>4} rejected")
    print(f"  {result['blank']:>4} blank")
    if result["duplicates"]:
        print("\nDuplicates (the last row wins)")
        for key, line, old_line, changed in result["duplicates"]:
            detail = f"changed {', '.join(changed)}" if changed else "same values"
            print(f"  {key}: line {line} replaces line {old_line}, {detail}")
    if result["rejected"]:
        print("\nRejected (needs a person to look)")
        for line, reason, _ in result["rejected"]:
            print(f"  line {line}: {reason}")
    print(f"\nTarget: {target.name}")
    print(f"  {len(adds)} to add, {len(updates)} to update, {unchanged} unchanged")


def run(source, rules, target, rejected_path, write=False):
    result = clean_file(source, rules)
    table = target.read()
    adds, updates, unchanged = plan_changes(table, result["clean"], rules)
    report(source, result, target, adds, updates, unchanged)
    if not write:
        print("\nDry run: nothing was saved. Add --write to save.")
        return
    if adds or updates:
        target.write(table, rules["columns"], adds, updates)
    rejected = [[line, reason, *row] for line, reason, row in result["rejected"]]
    save_csv(rejected_path, [["line", "reason", *result["header"]], *rejected])
    print(f"\nSaved. Rejected rows are in {rejected_path}")


def main(argv=None):
    parser = argparse.ArgumentParser(description="Clean a CSV or Excel file and sync it without duplicates.")
    parser.add_argument("source", help="the .csv or .xlsx file to clean")
    parser.add_argument("--rules", default=HERE / "rules.json", help="default: rules.json")
    parser.add_argument("--target", choices=["csv", "sheets"], default="csv")
    parser.add_argument("--out", default=Path("output/orders_clean.csv"), type=Path,
                        help="output file for the csv target; rejected.csv is saved beside it")
    parser.add_argument("--write", action="store_true", help="save the changes (default: dry run)")
    args = parser.parse_args(argv)
    sys.stdout.reconfigure(errors="replace")
    try:
        rules = load_rules(args.rules)
        rejected_path = args.out.with_name("rejected.csv")
        if args.target == "sheets":
            with google_errors_explained():
                run(args.source, rules, SheetsTarget(open_sheet()), rejected_path, args.write)
        else:
            run(args.source, rules, CsvTarget(args.out), rejected_path, args.write)
    except SyncError as error:
        print(f"Stopped: {error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
