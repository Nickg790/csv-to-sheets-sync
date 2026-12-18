# CSV to Sheets sync

A Python script that cleans a messy CSV or Excel export and syncs it to a CSV file or a Google Sheet. Run it as often as you like: it updates rows that changed and never adds the same order twice.

This is a demo. All names, emails and orders are made up, and it isn't client work.

## Before and after

| | Before | After |
|---|---|---|
| Dates | `11/03/2026`, `4 Nov 2026`, `11/5/26` | `2026-11-03`, `2026-11-04`, `2026-11-05` |
| Phones | `+1 212 555 0103`, `212.555.0102` | `212-555-0103`, `212-555-0102` |
| Amounts | `"$1,240.00"`, `USD 75`, `($45.00)` | `1240.00`, `75.00`, `-45.00` |
| Status | `shiped`, `in transit`, `complete` | `Shipped`, `Shipped`, `Delivered` |

The sample file has 24 rows. The script keeps 15 clean orders, merges 3 duplicates, skips 1 blank row and sets aside 5 rows it can't fix safely.

## Run it

You need Python 3 (tested on 3.14). There is nothing to install for CSV files.

Preview the changes. This saves nothing:

```
python sync.py fixtures/orders_messy.csv
```

Save them:

```
python sync.py fixtures/orders_messy.csv --write
```

This creates two files in `output/`:

- `orders_clean.csv`: the clean orders.
- `rejected.csv`: every row that needs a person to look, with its line number and the reason.

For an Excel file, install the packages once, then use the same commands with the `.xlsx` file:

```
pip install -r requirements.txt
python sync.py fixtures/orders_messy.xlsx
```

The Excel sample holds the same 24 orders, stored as real Excel dates and numbers, and gives the same result.

Run the tests (the Excel ones are skipped until the packages are installed):

```
python -m unittest discover tests
```

## Use your own file

Edit `rules.json`. Each entry names the output column, the source column it comes from, and how to clean it. `key` is the column that makes a row unique. If an Excel file has several tabs, add `"sheet": "Tab name"` next to `key`.

| Type | What it does |
|---|---|
| `text` | Trims extra spaces; `"case": "upper"` is optional |
| `date` | Tries each format in order and saves `YYYY-MM-DD` |
| `email` | Checks the format and makes it lowercase |
| `phone_us` | Saves 10-digit US numbers as `212-555-0101` |
| `money` | Removes `$`, `USD` and commas; `(45.00)` becomes `-45.00` |
| `choice` | Maps each spelling you list to one standard value |

Add `"required": true` to reject rows where that column is empty.

## Send it to Google Sheets

1. Run `pip install -r requirements.txt`.
2. In your own Google Cloud project, turn on the Google Sheets API, create a service account and download its JSON key.
3. Share your Google Sheet with the service account's email as an editor. Use an empty tab for the first run.
4. Copy `.env.example` to `.env` and fill in the path to the key file, the sheet ID (the long code in its URL) and the tab name.
5. Add `--target sheets` to the commands above.

Keep `.env` and the key file private. Git ignores `.env` and any key file named `service-account*.json`.

## Good to know

- **Duplicates:** if an order appears twice in the source, the last row wins. The report shows what changed.
- **Deleted orders:** rows missing from the source stay in the target. The script never deletes.
- **Manual edits:** changes made by hand in a synced column are replaced on the next run if that order is in the source. Extra columns to the right are left alone.
- **Ambiguous dates:** `03/04/2026` is read as March 4. For day-first dates, change the formats in `rules.json`.
- **Wrong target:** if the target's header doesn't match the rules, the script stops without changing it.
- **Input:** one `.csv`, `.xlsx` or `.xlsm` file at a time, with the column names in the first row. Save older `.xls` files as `.xlsx` first.
- **Excel formulas:** the script reads the last value Excel saved. If another program made the file, open and save it in Excel once so the values are there.
- **Excel leading zeros:** an ID that only looks like `00123` because of cell formatting is read as `123`. Store such IDs as text.
