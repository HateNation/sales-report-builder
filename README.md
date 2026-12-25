# Sales Report Builder

Put your CSV and Excel sales exports in a folder, run one command, and get a clean Excel report with totals and charts.

![Finished Excel report with totals and charts](docs/after.png)

## The problem it solves

Sales files from different places rarely match. One uses commas, another semicolons. Dates, prices and column names all differ.

![Two source files with different formats](docs/before.png)

The script:

- combines every `.csv` and `.xlsx` file in the folder
- recognises different column names, date formats and number formats (`1,234.50` and `1.234,50`)
- removes repeated rows
- builds an Excel report: revenue by month, top products and categories, plus the clean data
- lists every row it could not read, with the file, line and reason

Problem rows are never dropped silently:

![List of rows that need checking](docs/rows-to-check.png)

## Quick start

You need Python 3.11 or newer.

```bash
pip install -r requirements.txt
python -m report_builder sample_data
```

Open `report.xlsx` to see the result. For your own files:

```bash
python -m report_builder path/to/folder -o my_report.xlsx
```

## Settings

Edit `config.toml` in any text editor to change:

- the report title, currency symbol and number of top products
- accepted date formats
- the column names used in your files

## Good to know

- `03/04/2026` is read as 3 April. For US dates, change the format in `config.toml`.
- `1,234` is read as one thousand two hundred thirty-four, and `12,5` as twelve and a half.
- Two rows count as duplicates only if every field matches, including the order number.
- Rows with a zero or negative quantity, such as returns, go to "Rows to check" and are not included in revenue.
- All files should use one currency. The script does not convert between currencies.

## Tests

```bash
pip install pytest
python -m pytest
```

The sample data is invented. You can recreate it with `python scripts/make_sample_data.py`.

## License

MIT
