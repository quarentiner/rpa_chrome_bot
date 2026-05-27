# Chrome Web RPA Starter Kit

This project automates a browser-only form workflow in Google Chrome using Python + Selenium.

## What is included

- `rpa_bot.py` — executable automation script
- `input_template.xlsx` — Excel template with `Records` and `Mapping` sheets
- `demo_records.csv` — 20 sample records for testing
- `field_mapping.csv` — selector and field-type mapping
- `demo_form.html` — local demo page that accepts the sample records
- `requirements.txt` — Python dependencies

## What the bot supports

- Google Chrome
- Web-only forms
- Mixed field types:
  - text
  - textarea
  - select dropdown
  - checkbox
  - radio
  - date
  - number

## Setup

1. Install Python 3.10+.
2. Install Google Chrome.
3. Install dependencies:

```bash
pip install -r requirements.txt
```

## How the mapping works

Each row in the mapping file defines:

- `source_column` — which column in the input file contains the value
- `selector` — CSS or XPath selector for the target field
- `selector_type` — `css` or `xpath`
- `field_type` — how the script should interact with the field

Example:

| source_column | selector | field_type |
|---|---|---|
| full_name | #full_name | text |
| country | #country | select |
| newsletter | #newsletter | checkbox |
| join_date | #join_date | date |

## Demo run

The included demo page is a local HTML form, so you can validate the bot without a live business application.

Run:

```bash
python rpa_bot.py   --input demo_records.csv   --mapping field_mapping.csv   --url "file:///ABSOLUTE/PATH/TO/demo_form.html"   --output results.csv
```

On macOS/Linux, you can generate the file URL from the project folder like this:

```bash
python - <<'PY'
from pathlib import Path
print(Path("demo_form.html").resolve().as_uri())
PY
```

## Excel input option

Use `input_template.xlsx` when you want a single workbook with both data and mapping. The bot can read:

- `Records` sheet for input rows
- `Mapping` sheet for selector mapping

Example:

```bash
python rpa_bot.py   --input input_template.xlsx   --mapping input_template.xlsx   --url "file:///C:\Users\PCM\Documents\Scripts\rpa_chrome_bot_starter_kit\demo_form.html"   --input-sheet demo_records   --mapping-sheet field_mapping
```

## Tuning for a real application

Replace the selectors in `field_mapping.csv` or the `Mapping` sheet with the actual form fields from your application.

Good places to tweak in `rpa_bot.py`:

- `fill_field()` — add new field behaviors
- `locate()` — change selector strategy
- `submit_record()` — customize the post-submit wait condition
- `--submit-selector` — point at your app's submit button

## Notes on reliability

- Use stable selectors such as `id`, `name`, `data-testid`, or `aria-label`.
- Keep one mapping row per form field.
- For date inputs, the bot writes the value with JavaScript and fires change events.
- For select boxes, the bot first tries visible text, then option value.

## Output

The script writes a `results.csv` file with:

- row_number
- status
- message

This makes it easy to audit failures and re-run only the failed rows.
