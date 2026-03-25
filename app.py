from __future__ import annotations

import copy
import io
import os
import re
import tempfile
from pathlib import Path

from docx import Document
from docxcompose.composer import Composer
from flask import Flask, render_template, request, send_file

app = Flask(__name__)

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_DOCX_PATH = BASE_DIR / "word_template" / "Policy_Template.docx"
CATEGORY_OPTIONS = [
    "(A) Procedure Control",
    "(F) Finance",
    "(O) Site・Office Management・BCP",
    "(P) Personnel",
    "(I) IT",
    "(R) Middle Office & Compliance",
    "(T) Trading and Energy Market Operations",
    "(S) Client Services",
    "(G) General Admin",
]


def replace_in_paragraphs(paragraphs, placeholders: dict[str, str]) -> None:
    for para in paragraphs:
        full_text = "".join(run.text for run in para.runs) if para.runs else para.text
        # Tolerate accidental Python-style f-string wrappers in template text.
        replaced = re.sub(r"f\"([^\"]*\{[A-Z_]+\}[^\"]*)\"", r"\1", full_text)
        replaced = re.sub(r"f'([^']*\{[A-Z_]+\}[^']*)'", r"\1", replaced)
        for key, val in placeholders.items():
            replaced = replaced.replace(key, val)

        if replaced == full_text:
            continue

        if para.runs:
            para.runs[0].text = replaced
            for run in para.runs[1:]:
                run.text = ""
        else:
            para.text = replaced


def fill_template(template_path: Path, placeholders: dict[str, str]) -> Document:
    doc = Document(str(template_path))

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                replace_in_paragraphs(cell.paragraphs, placeholders)

    for section in doc.sections:
        for part in [section.header, section.footer]:
            for table in part.tables:
                for row in table.rows:
                    for cell in row.cells:
                        replace_in_paragraphs(cell.paragraphs, placeholders)
            replace_in_paragraphs(part.paragraphs, placeholders)

    replace_in_paragraphs(doc.paragraphs, placeholders)
    return doc


def merge_documents(template_doc: Document, upload_stream: io.BytesIO) -> Document:
    uploaded_doc = Document(upload_stream)

    if not template_doc.tables:
        raise ValueError("Revision History table was not found in template body.")

    rev_table = template_doc.tables[-1]
    rev_table_element = rev_table._element

    rev_title_element = None
    for para in template_doc.paragraphs:
        text = para.text.strip().lower()
        if text.startswith("revision history"):
            rev_title_element = para._element

    rev_table_copy = copy.deepcopy(rev_table_element)
    rev_title_copy = copy.deepcopy(rev_title_element) if rev_title_element is not None else None

    if rev_title_element is not None:
        template_doc.element.body.remove(rev_title_element)
    template_doc.element.body.remove(rev_table_element)

    fd, temp_path = tempfile.mkstemp(suffix=".docx")
    os.close(fd)
    try:
        # Close OS-level handle immediately so Windows allows writes by docxcompose.
        # NamedTemporaryFile can keep a lock that causes PermissionError on save.

        composer = Composer(template_doc)
        composer.append(uploaded_doc)

        # docxcompose expects a filesystem path for save.
        composer.save(temp_path)
        merged_doc = Document(temp_path)
    finally:
        try:
            # Remove temporary file after merged document is loaded.
            os.remove(temp_path)
        except OSError:
            pass

    body = merged_doc.element.body
    sect_pr = body.sectPr
    if rev_title_copy is not None:
        if sect_pr is not None:
            body.insert(body.index(sect_pr), rev_title_copy)
        else:
            body.append(rev_title_copy)
    if sect_pr is not None:
        body.insert(body.index(sect_pr), rev_table_copy)
    else:
        body.append(rev_table_copy)

    return merged_doc


@app.get("/")
def index():
    return render_template("index.html", category_options=CATEGORY_OPTIONS)


@app.post("/generate")
def generate():
    if not TEMPLATE_DOCX_PATH.exists():
        return "Template not found: word_template/Policy_Template.docx", 400

    issue_number = request.form.get("issue_number", "").strip()
    effective_date = request.form.get("effective_date", "").strip()
    approval_date = request.form.get("approval_date", "").strip()
    title = request.form.get("title", "").strip()
    category = request.form.get("category", "").strip()
    level = request.form.get("level", "").strip()
    code_input = request.form.get("code", "").strip()

    policy_file = request.files.get("policy_body")
    if not policy_file or not policy_file.filename.lower().endswith(".docx"):
        return "Upload Policy Body (.docx) is required.", 400

    if level not in {"1", "2"}:
        return "Level must be 1 or 2.", 400

    approved_by = "Board" if level == "1" else "CEO"
    code = code_input or (category.split(")")[0].replace("(", "").strip() if category else "")

    placeholders = {
        "{ISSUE_NUMBER}": issue_number,
        "{EFFECTIVE_DATE}": effective_date,
        "{APPROVAL_DATE}": approval_date,
        "{TITLE}": title,
        "{CATEGORY}": category,
        "{APPROVED_BY}": approved_by,
        "{LEVEL}": level,
        "{CODE}": code,
    }

    filled_template = fill_template(TEMPLATE_DOCX_PATH, placeholders)

    upload_stream = io.BytesIO(policy_file.read())
    final_doc = merge_documents(filled_template, upload_stream)

    output = io.BytesIO()
    final_doc.save(output)
    output.seek(0)

    safe_title = re.sub(r'[\\/:*?"<>|]+', "_", title).strip()
    download_name = f"{safe_title or 'Policy_Output'}.docx"

    return send_file(
        output,
        as_attachment=True,
        download_name=download_name,
        mimetype=(
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        ),
    )


if __name__ == "__main__":
    app.run(debug=True)
