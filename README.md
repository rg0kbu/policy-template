# Policy Document Generator (Backend)

This is a Flask backend implementation for stable DOCX generation and merge.

## Features

- Form input for policy metadata
- Date picker fields for `effective_date`, `approval_date`, and `review_by_date`
- Free-text `author` input
- Auto-derive:
  - `approved_by`: Level 1 -> `Board`, Level 2 -> `CEO`
  - `code`: extract from category, e.g. `(A) Procedure Control` -> `A`
- Uses fixed template file with priority:
  - `../Policy Template.docx`
  - `word_template/Policy Template.docx`
  - `word_template/Policy_Template.docx`
- Replaces placeholders in header, footer, and body
- Merges uploaded policy body DOCX into template
- Removes the initial page break in merged body
- Inserts a page break immediately before Revision History section
- Moves Revision History table to the end
- Returns downloadable `Policy_Output.docx`

## Project Structure

- `app.py`
- `requirements.txt`
- `templates/index.html`
- `static/style.css`
- `static/script.js`
- `../Policy Template.docx` (preferred)
- `word_template/Policy Template.docx`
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
- The app resolves template path by priority and prefers `../Policy Template.docx`.
