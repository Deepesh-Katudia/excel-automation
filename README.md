# Excel to WhatsApp

Upload spreadsheets, keep only the allowed columns, and send each result to a WhatsApp
number or group as an `.xlsx` file through [WasenderAPI](https://wasenderapi.com).

Based on [deepmehta27/excel-automation](https://github.com/deepmehta27/excel-automation).

## Supported files

| File | Notes |
|---|---|
| `.xls`, `.xlt` | Excel 97-2003, Excel 95 and Excel 4 |
| `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xlsb` | Excel 2007 and later |
| `.ods` | LibreOffice / OpenOffice |
| `.csv`, `.tsv`, `.txt` | Comma, tab, semicolon or pipe separated |
| `.xml`, `.htm`, `.html` | Excel 2003 XML and HTML tables |

The format is detected from the content, so a file with the wrong extension still works.
Only the first sheet is read. Password-protected, damaged and empty files are reported
by name, and the other files are still sent.

## Run locally

Needs Python 3.11 or newer, and AWS credentials that can read and write the DynamoDB table.

```bash
python -m venv .venv
.venv/Scripts/activate          # macOS/Linux: source .venv/bin/activate
pip install -r requirements-dev.txt
cp .env.example .env            # then fill it in
streamlit run app.py
```

The app reads normal environment variables and does not load `.env` itself. In Git Bash,
macOS or Linux, load it with `set -a; source .env; set +a` before starting. Put quotes
around values that contain spaces.

## AWS

- DynamoDB table `allowed_columns` in `eu-west-2`, partition key `type` (string). The app
  keeps one item: `type = "columns"`, with the column names in `values`.
- The app's IAM role needs `dynamodb:GetItem` and `dynamodb:PutItem` on that table.
- Set the variables from `.env.example` in the hosting service. `Procfile` has the start command.

## Tests

```bash
pytest
```

WasenderAPI and DynamoDB are faked, so tests never send messages. Put real files for manual
checks in `test_data/`, which git ignores.

## Code

- `app.py`: page and upload flow
- `excel_reader.py`: format detection and reading
- `text_tables.py`: delimited text, HTML and Excel 2003 XML
- `column_filter.py`: header search and column selection
- `whatsapp.py`: WasenderAPI calls
