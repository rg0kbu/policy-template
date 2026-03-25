from __future__ import annotations

import copy
import io
import os
import re
import tempfile
from pathlib import Path
from typing import Any

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docxcompose.composer import Composer
from flask import Flask, render_template, request, send_file

app = Flask(__name__)

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_CANDIDATE_PATHS = [
    BASE_DIR.parent / "Policy Template.docx",
    BASE_DIR / "word_template" / "Policy Template.docx",
    BASE_DIR / "word_template" / "Policy_Template.docx",
]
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
LEVEL_TO_APPROVER = {
    "1": "Board",
    "2": "CEO",
}


def resolve_template_path() -> Path | None:
    for path in TEMPLATE_CANDIDATE_PATHS:
        if path.exists():
            return path
    return None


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


def _paragraph_has_content(paragraph_element: Any) -> bool:
    has_text = bool("".join(paragraph_element.itertext()).strip())
    has_drawing = paragraph_element.find(".//" + qn("w:drawing")) is not None
    return has_text or has_drawing


def _paragraph_has_page_break(paragraph_element) -> bool:
    ppr = paragraph_element.find(qn("w:pPr"))
    if ppr is not None and ppr.find(qn("w:pageBreakBefore")) is not None:
        return True

    for run in paragraph_element.findall(qn("w:r")):
        for br in run.findall(qn("w:br")):
            br_type = br.get(qn("w:type"))
            if br_type == "page":
                return True

    return False


def _remove_page_breaks_from_paragraph(paragraph_element) -> None:
    ppr = paragraph_element.find(qn("w:pPr"))
    if ppr is not None:
        page_break_before = ppr.find(qn("w:pageBreakBefore"))
        if page_break_before is not None:
            ppr.remove(page_break_before)

    for run in paragraph_element.findall(qn("w:r")):
        breaks = list(run.findall(qn("w:br")))
        for br in breaks:
            br_type = br.get(qn("w:type"))
            if br_type == "page":
                run.remove(br)


def _remove_initial_page_break(body_element) -> None:
    for child in body_element:
        if child.tag != qn("w:p"):
            # Stop once non-paragraph content is reached.
            return

        if _paragraph_has_page_break(child):
            _remove_page_breaks_from_paragraph(child)
            # Clean up empty paragraph created by stripping the page break.
            if not _paragraph_has_content(child):
                body_element.remove(child)
            return

        # Ignore leading blank paragraphs; stop at first real content.
        if _paragraph_has_content(child):
            return


def _build_page_break_paragraph():
    paragraph = OxmlElement("w:p")
    run = OxmlElement("w:r")
    page_break = OxmlElement("w:br")
    page_break.set(qn("w:type"), "page")
    run.append(page_break)
    paragraph.append(run)
    return paragraph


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
    _remove_initial_page_break(body)

    page_break_para = _build_page_break_paragraph()
    sect_pr = body.sectPr

    if sect_pr is not None:
        body.insert(body.index(sect_pr), page_break_para)
        if rev_title_copy is not None:
            body.insert(body.index(sect_pr), rev_title_copy)
        body.insert(body.index(sect_pr), rev_table_copy)
    else:
        body.append(page_break_para)
        if rev_title_copy is not None:
            body.append(rev_title_copy)
        body.append(rev_table_copy)

    return merged_doc


def _build_placeholders(form_values: dict[str, str], approved_by: str, code: str) -> dict[str, str]:
    return {
        "{ISSUE_NUMBER}": form_values["issue_number"],
        "{EFFECTIVE_DATE}": form_values["effective_date"],
        "{APPROVAL_DATE}": form_values["approval_date"],
        "{REV_BY_DATE}": form_values["review_by_date"],
        # Keep legacy key for backward compatibility with old templates.
        "{REVIEW_BY_DATE}": form_values["review_by_date"],
        "{TITLE}": form_values["title"],
        "{AUTHOR}": form_values["author"],
        "{CATEGORY}": form_values["category"],
        "{APPROVED_BY}": approved_by,
        "{LEVEL}": form_values["level"],
        "{CODE}": code,
    }


@app.get("/")
def index():
    return render_template("index.html", category_options=CATEGORY_OPTIONS)


@app.post("/generate")
def generate():
    template_docx_path = resolve_template_path()
    if template_docx_path is None:
        searched_paths = "\n".join(str(path) for path in TEMPLATE_CANDIDATE_PATHS)
        return f"Template not found. Checked:\n{searched_paths}", 400

    form_values = {
        "issue_number": request.form.get("issue_number", "").strip(),
        "effective_date": request.form.get("effective_date", "").strip(),
        "approval_date": request.form.get("approval_date", "").strip(),
        "review_by_date": request.form.get("review_by_date", "").strip(),
        "title": request.form.get("title", "").strip(),
        "author": request.form.get("author", "").strip(),
        "category": request.form.get("category", "").strip(),
        "level": request.form.get("level", "").strip(),
    }
    code_input = request.form.get("code", "").strip()

    policy_file = request.files.get("policy_body")
    if not policy_file or not policy_file.filename.lower().endswith(".docx"):
        return "Upload Policy Body (.docx) is required.", 400

    if form_values["level"] not in LEVEL_TO_APPROVER:
        return "Level must be 1 or 2.", 400

    approved_by = LEVEL_TO_APPROVER[form_values["level"]]
    category = form_values["category"]
    code = code_input or (category.split(")")[0].replace("(", "").strip() if category else "")
    placeholders = _build_placeholders(form_values, approved_by, code)

    filled_template = fill_template(template_docx_path, placeholders)

    upload_stream = io.BytesIO(policy_file.read())
    final_doc = merge_documents(filled_template, upload_stream)

    output = io.BytesIO()
    final_doc.save(output)
    output.seek(0)

    safe_title = re.sub(r'[\\/:*?"<>|]+', "_", form_values["title"]).strip()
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
