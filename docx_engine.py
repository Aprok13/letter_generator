"""Генерация DOCX из шаблона с заменой плейсхолдеров."""

from __future__ import annotations

import re
import shutil
from pathlib import Path

from attachments import Attachment, attachment_heading, format_attachments_list
from docx import Document
from docx.document import Document as DocumentObject
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.text.paragraph import Paragraph

PLACEHOLDER_PATTERN = re.compile(r"\{[A-Z0-9_]+\}")


def replace_in_paragraph(paragraph: Paragraph, replacements: dict[str, str]) -> None:
    """Заменяет плейсхолдеры в абзаце, сохраняя базовое форматирование первого run."""
    text = paragraph.text
    new_text = text
    for placeholder, value in replacements.items():
        new_text = new_text.replace(placeholder, value)

    if new_text == text:
        return

    if paragraph.runs:
        paragraph.runs[0].text = new_text
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(new_text)


def replace_in_document_part(document_part, replacements: dict[str, str]) -> None:
    for paragraph in document_part.paragraphs:
        replace_in_paragraph(paragraph, replacements)

    for table in document_part.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_in_paragraph(paragraph, replacements)


def replace_in_headers_footers(doc: DocumentObject, replacements: dict[str, str]) -> None:
    for section in doc.sections:
        for header_footer in (
            section.header,
            section.footer,
            section.first_page_header,
            section.first_page_footer,
            section.even_page_header,
            section.even_page_footer,
        ):
            if header_footer is None:
                continue
            try:
                replace_in_document_part(header_footer, replacements)
            except (AttributeError, ValueError):
                continue


def find_placeholders(doc: DocumentObject) -> set[str]:
    """Возвращает все плейсхолдеры, найденные в документе."""
    found: set[str] = set()

    def collect(text: str) -> None:
        found.update(PLACEHOLDER_PATTERN.findall(text))

    for paragraph in doc.paragraphs:
        collect(paragraph.text)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                collect(cell.text)

    for section in doc.sections:
        for header_footer in (
            section.header,
            section.footer,
            section.first_page_header,
            section.first_page_footer,
            section.even_page_header,
            section.even_page_footer,
        ):
            if header_footer is None:
                continue
            try:
                for paragraph in header_footer.paragraphs:
                    collect(paragraph.text)
            except (AttributeError, ValueError):
                continue

    return found


def append_attachment_sections(doc: DocumentObject, attachments: list[Attachment]) -> None:
    """Добавляет в конец документа страницы приложений."""
    if not attachments:
        return

    total = len(attachments)
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    for index, attachment in enumerate(attachments, start=1):
        heading = doc.add_paragraph(attachment_heading(index, total))
        heading.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        title = doc.add_paragraph(attachment.title.strip())
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        body_lines = attachment.text.replace("\r\n", "\n").split("\n")
        if not body_lines or (len(body_lines) == 1 and not body_lines[0].strip()):
            doc.add_paragraph()
        else:
            for line in body_lines:
                doc.add_paragraph(line)

        if index < total:
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def generate_letter(
    template_path: Path,
    output_path: Path,
    replacements: dict[str, str],
    attachments: list[Attachment] | None = None,
) -> set[str]:
    """
    Копирует шаблон, подставляет значения и сохраняет новый файл.
    Возвращает множество плейсхолдеров, оставшихся незаменёнными.
    """
    attachments = attachments or []
    replacements = dict(replacements)
    replacements["{ATTACHMENTS_LIST}"] = format_attachments_list(attachments)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template_path, output_path)

    doc = Document(str(output_path))
    replace_in_document_part(doc, replacements)
    replace_in_headers_footers(doc, replacements)
    append_attachment_sections(doc, attachments)
    doc.save(str(output_path))

    return find_placeholders(Document(str(output_path)))
