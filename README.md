# Policy Document Generator (Backend)

This is a Flask backend implementation for stable DOCX generation and merge.

## Features

- Form input for policy metadata
- Auto-derive:
  - `approved_by`: Level 1 -> `Board`, Level 2 -> `CEO`
  - `code`: extract from category, e.g. `(A) Procedure Control` -> `A`
- Uses fixed template file: `word_template/Policy_Template.docx`
- Replaces placeholders in header, footer, and body
- Merges uploaded policy body DOCX into template
- Moves Revision History table to the end
- Returns downloadable `Policy_Output.docx`

## Project Structure

- `app.py`
- `requirements.txt`
- `templates/index.html`
- `static/style.css`
- `static/script.js`
- `word_template/Policy_Template.docx`

## Setup

```powershell
cd "E:\policy template\policy-template"
"e:/policy template/env/Scripts/python.exe" -m pip install -r requirements.txt
```

## Run

```powershell
cd "E:\policy template\policy-template"
"e:/policy template/env/Scripts/python.exe" app.py
```

Open:

- `http://127.0.0.1:5000`

## Notes

- Template upload is disabled by design.
- The app always reads `word_template/Policy_Template.docx`.
