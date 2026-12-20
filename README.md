# Flask app generators

Two single-file Python scripts. Each one creates a complete, ready-to-run Flask web app, including its tests.

## `create_business_app.py`: small-business manager

```bash
python3 create_business_app.py my-business --install --demo
cd my-business && source .venv/bin/activate && python app.py
```

This creates a Flask and SQLite app for running a small business:

- **Dashboard:** sales, money in and out, amounts owed, stock value, and a 6-month cash chart
- **Stock:** products, a full history of stock movements, stock counts and adjustments, and low-stock alerts
- **Invoices:** draft → issued → paid or void, with PDF output. Issuing an invoice takes the items out of stock.
- **Purchases:** stock arrives when a purchase is recorded, and product costs are updated
- **Customers and suppliers:** contact details and who owes what
- **Ledger:** money in and out with VAT, your own expenses, and CSV export
- **Reports:** profit and loss, VAT payable, sales by product, overdue customer balances, and stock value
- **Import and export:** products and contacts from CSV, Excel or JSON
- **Users:** logins with admin and staff roles, and CSRF protection

Money is stored as whole cents and rounded half-up. `--demo` fills the app with about five months of sample data.

## `create_converter_app.py`: file converter

```bash
python3 create_converter_app.py my-converter --install
cd my-converter && source .venv/bin/activate && python app.py
```

This creates a drag-and-drop file conversion app with a converter registry you can add to:

| From | To |
|------|----|
| docx | pdf, txt, html |
| pdf | txt, csv, docx |
| txt | pdf, docx |
| md | html, pdf |
| csv / xlsx / json | csv, xlsx, json |
| png / jpg / webp / bmp / gif / tiff | any of these, pdf, or docx (reads handwriting) |

Converting a photo or scan to docx reads the handwritten or printed text with Claude's vision and puts it in an editable Word document. This needs Claude API access: run `ant auth login` or set `ANTHROPIC_API_KEY`. The business app's Tools page has the same converter.

It also has a table editor that opens CSV, Excel or JSON files for editing and exports them again. To add a conversion, write one function with the `@converter("src", "dst")` decorator.

## Options

| Flag | Meaning |
|------|---------|
| `name` | The folder to create |
| `--install` | Create a `.venv` and install the requirements |
| `--demo` | Business app only: add sample data |
| `--force` | Write into an existing folder, overwriting template files. Your data is never touched. |

Each generated app comes with its own README and tests (`python tests/test_app.py` or `python tests/test_converters.py`).

Requires Python 3.9 or newer.
