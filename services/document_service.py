from __future__ import annotations

import re
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from openpyxl import Workbook
from openpyxl.styles import Alignment as ExcelAlignment
from openpyxl.styles import Font as ExcelFont
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string
from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas


WORD_MIME = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
)
EXCEL_MIME = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)
PDF_MIME = "application/pdf"

ALIGNMENT_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}

PDF_FALLBACKS = {
    "Arial": {
        "normal": "Helvetica",
        "bold": "Helvetica-Bold",
        "italic": "Helvetica-Oblique",
        "bold_italic": "Helvetica-BoldOblique",
    },
    "Calibri": {
        "normal": "Helvetica",
        "bold": "Helvetica-Bold",
        "italic": "Helvetica-Oblique",
        "bold_italic": "Helvetica-BoldOblique",
    },
    "Times New Roman": {
        "normal": "Times-Roman",
        "bold": "Times-Bold",
        "italic": "Times-Italic",
        "bold_italic": "Times-BoldItalic",
    },
    "Courier New": {
        "normal": "Courier",
        "bold": "Courier-Bold",
        "italic": "Courier-Oblique",
        "bold_italic": "Courier-BoldOblique",
    },
}

WINDOWS_FONT_VARIANTS = {
    "Arial": {
        "normal": "arial.ttf",
        "bold": "arialbd.ttf",
        "italic": "ariali.ttf",
        "bold_italic": "arialbi.ttf",
    },
    "Calibri": {
        "normal": "calibri.ttf",
        "bold": "calibrib.ttf",
        "italic": "calibrii.ttf",
        "bold_italic": "calibriz.ttf",
    },
    "Times New Roman": {
        "normal": "times.ttf",
        "bold": "timesbd.ttf",
        "italic": "timesi.ttf",
        "bold_italic": "timesbi.ttf",
    },
    "Courier New": {
        "normal": "cour.ttf",
        "bold": "courbd.ttf",
        "italic": "couri.ttf",
        "bold_italic": "courbi.ttf",
    },
}

WINDOWS_FONT_DIR = Path("C:/Windows/Fonts")
REGISTERED_PDF_FONTS: dict[str, str] = {}


@dataclass
class GeneratedDocument:
    content: bytes
    filename: str
    mimetype: str


class ValidationError(ValueError):
    """Raised when the user payload is incomplete or invalid."""


def build_document(payload: dict[str, Any]) -> GeneratedDocument:
    format_key = str(payload.get("format", "docx")).lower()
    style = _normalize_style(payload.get("style", {}))
    filename = _sanitize_filename(payload.get("filename")) or "generated-document"

    if format_key == "docx":
        text = str(payload.get("text", "")).strip()
        if not text:
            raise ValidationError("Enter some text before downloading a document.")
        placement = _normalize_word_placement(payload.get("placement", {}))
        content = _build_word_document(text, placement, style)
        return GeneratedDocument(content, f"{filename}.docx", WORD_MIME)

    if format_key == "xlsx":
        placement = _normalize_excel_placement(
            payload.get("placement", {}),
            payload.get("text", ""),
        )
        content = _build_excel_document(placement, style)
        return GeneratedDocument(content, f"{filename}.xlsx", EXCEL_MIME)

    if format_key == "pdf":
        text = str(payload.get("text", "")).strip()
        if not text:
            raise ValidationError("Enter some text before downloading a document.")
        placement = _normalize_pdf_placement(payload.get("placement", {}))
        content = _build_pdf_document(text, placement, style)
        return GeneratedDocument(content, f"{filename}.pdf", PDF_MIME)

    raise ValidationError("Unsupported document format selected.")


def _normalize_style(raw_style: dict[str, Any]) -> dict[str, Any]:
    font_family = str(raw_style.get("fontFamily", "Calibri")).strip() or "Calibri"
    if font_family not in PDF_FALLBACKS:
        font_family = "Calibri"

    font_size = _coerce_int(raw_style.get("fontSize", 14), "Font size", minimum=8, maximum=48)
    color = _normalize_color(raw_style.get("color", "#1f3b73"))
    alignment = str(raw_style.get("alignment", "left")).lower()
    if alignment not in ALIGNMENT_MAP:
        alignment = "left"

    return {
        "font_family": font_family,
        "font_size": font_size,
        "color": color,
        "bold": bool(raw_style.get("bold", False)),
        "italic": bool(raw_style.get("italic", False)),
        "alignment": alignment,
    }


def _normalize_word_placement(raw_placement: dict[str, Any]) -> dict[str, Any]:
    location = str(raw_placement.get("location", "body")).lower()
    valid_locations = {"header", "footer", "body", "specific_page", "table_cell"}
    if location not in valid_locations:
        location = "body"

    placement = {"location": location}

    if location == "specific_page":
        placement["page_number"] = _coerce_int(
            raw_placement.get("pageNumber", 1),
            "Word page number",
            minimum=1,
            maximum=50,
        )

    if location == "table_cell":
        rows = _coerce_int(raw_placement.get("tableRows", 3), "Table rows", minimum=1, maximum=12)
        cols = _coerce_int(raw_placement.get("tableCols", 3), "Table columns", minimum=1, maximum=12)
        row = _coerce_int(raw_placement.get("tableRow", 1), "Table row", minimum=1, maximum=rows)
        col = _coerce_int(raw_placement.get("tableCol", 1), "Table column", minimum=1, maximum=cols)
        placement.update(
            {
                "table_rows": rows,
                "table_cols": cols,
                "table_row": row,
                "table_col": col,
            }
        )

    return placement


def _normalize_excel_placement(raw_placement: dict[str, Any], current_text: Any) -> dict[str, Any]:
    entries_raw = raw_placement.get("entries", [])
    entries: list[dict[str, Any]] = []

    if isinstance(entries_raw, list) and entries_raw:
        for raw_entry in entries_raw:
            entries.append(_normalize_excel_entry(raw_entry))
    else:
        text = str(current_text or "").strip()
        if not text:
            raise ValidationError(
                "Enter some text or save at least one Excel cell before downloading."
            )

        entries.append(
            _normalize_excel_entry(
                {
                    "sheetName": raw_placement.get("sheetName", "Sheet1"),
                    "row": raw_placement.get("row", 2),
                    "column": raw_placement.get("column", 2),
                    "cell": raw_placement.get("cell", ""),
                    "text": text,
                }
            )
        )

    return {"entries": entries}


def _normalize_excel_entry(raw_entry: Any) -> dict[str, Any]:
    if not isinstance(raw_entry, dict):
        raise ValidationError("Each saved Excel entry must include a sheet and cell.")

    text = str(raw_entry.get("text", "")).strip()
    if not text:
        raise ValidationError("Each saved Excel entry needs text before downloading.")

    sheet_name = str(raw_entry.get("sheetName", "Sheet1")).strip() or "Sheet1"
    sheet_name = re.sub(r"[\\/*?:\[\]]", "-", sheet_name)[:31]

    row = _coerce_int(raw_entry.get("row", 2), "Excel row", minimum=1, maximum=1048576)
    column = _coerce_int(raw_entry.get("column", 2), "Excel column", minimum=1, maximum=16384)
    cell_ref = str(raw_entry.get("cell", "")).strip().upper()

    if cell_ref:
        try:
            column_letters, parsed_row = coordinate_from_string(cell_ref)
            column = column_index_from_string(column_letters)
            row = parsed_row
        except ValueError as exc:
            raise ValidationError("Enter a valid Excel cell reference such as A1.") from exc
    else:
        cell_ref = f"{get_column_letter(column)}{row}"

    return {
        "sheet_name": sheet_name,
        "row": row,
        "column": column,
        "cell_ref": cell_ref,
        "text": text,
    }


def _normalize_pdf_placement(raw_placement: dict[str, Any]) -> dict[str, Any]:
    return {
        "page_number": _coerce_int(raw_placement.get("pageNumber", 1), "PDF page number", minimum=1, maximum=50),
        "x_mm": _coerce_float(raw_placement.get("x", 24), "PDF X position", minimum=5, maximum=170),
        "y_mm": _coerce_float(raw_placement.get("y", 30), "PDF Y position", minimum=5, maximum=250),
        "box_width_mm": _coerce_float(
            raw_placement.get("boxWidth", 150),
            "PDF box width",
            minimum=20,
            maximum=180,
        ),
    }


def _build_word_document(text: str, placement: dict[str, Any], style: dict[str, Any]) -> bytes:
    document = Document()
    location = placement["location"]

    if location == "header":
        _write_story(document.sections[0].header, text, style)
    elif location == "footer":
        _write_story(document.sections[0].footer, text, style)
    elif location == "body":
        _write_story(document, text, style, first_paragraph=document.add_paragraph())
    elif location == "specific_page":
        if placement["page_number"] == 1:
            _write_story(document, text, style, first_paragraph=document.add_paragraph())
        else:
            first_break = document.add_paragraph()
            first_break.add_run().add_break(WD_BREAK.PAGE)

            for _ in range(placement["page_number"] - 2):
                breaker = document.add_paragraph()
                breaker.add_run().add_break(WD_BREAK.PAGE)

            _write_story(document, text, style, first_paragraph=document.add_paragraph())
    elif location == "table_cell":
        table = document.add_table(
            rows=placement["table_rows"],
            cols=placement["table_cols"],
        )
        table.style = "Table Grid"
        cell = table.cell(placement["table_row"] - 1, placement["table_col"] - 1)
        _write_story(cell, text, style)
    else:
        raise ValidationError("Unsupported Word placement option.")

    buffer = BytesIO()
    document.save(buffer)
    return buffer.getvalue()


def _build_excel_document(placement: dict[str, Any], style: dict[str, Any]) -> bytes:
    workbook = Workbook()
    worksheets: dict[str, Any] = {}

    first_entry = placement["entries"][0]
    worksheet = workbook.active
    worksheet.title = first_entry["sheet_name"]
    worksheets[first_entry["sheet_name"]] = worksheet

    for entry in placement["entries"]:
        worksheet = worksheets.get(entry["sheet_name"])
        if worksheet is None:
            worksheet = workbook.create_sheet(title=entry["sheet_name"])
            worksheets[entry["sheet_name"]] = worksheet

        _write_excel_entry(worksheet, entry, style)

    buffer = BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def _write_excel_entry(worksheet: Any, entry: dict[str, Any], style: dict[str, Any]) -> None:
    cell = worksheet[entry["cell_ref"]]
    cell.value = entry["text"]
    cell.font = ExcelFont(
        name=style["font_family"],
        size=style["font_size"],
        bold=style["bold"],
        italic=style["italic"],
        color=style["color"].replace("#", ""),
    )
    cell.alignment = ExcelAlignment(
        horizontal="justify" if style["alignment"] == "justify" else style["alignment"],
        vertical="top",
        wrap_text=True,
    )

    lines = _normalized_lines(entry["text"])
    widest_line = max((len(line) for line in lines), default=12)
    line_count = max(len(lines), 1)
    column_letter = get_column_letter(entry["column"])

    worksheet.column_dimensions[column_letter].width = min(
        max(worksheet.column_dimensions[column_letter].width or 0, 14, widest_line * 1.2),
        60,
    )
    worksheet.row_dimensions[entry["row"]].height = max(
        worksheet.row_dimensions[entry["row"]].height or 0,
        22,
        line_count * style["font_size"] * 1.35,
    )


def _build_pdf_document(text: str, placement: dict[str, Any], style: dict[str, Any]) -> bytes:
    buffer = BytesIO()
    pdf = canvas.Canvas(buffer, pagesize=A4)
    pdf.setTitle("Generated Document")

    page_width, page_height = A4
    font_name = _resolve_pdf_font(style["font_family"], style["bold"], style["italic"])
    font_size = style["font_size"]
    line_height = font_size * 1.35

    for _ in range(placement["page_number"] - 1):
        pdf.showPage()

    pdf.setFont(font_name, font_size)
    pdf.setFillColor(HexColor(style["color"]))

    x = placement["x_mm"] * mm
    top_y = page_height - (placement["y_mm"] * mm)
    box_width = min(placement["box_width_mm"] * mm, page_width - x - (10 * mm))
    bottom_margin = 18 * mm

    current_y = top_y
    wrapped_lines = _wrap_pdf_text(text, font_name, font_size, box_width)

    for line in wrapped_lines:
        if current_y <= bottom_margin:
            pdf.showPage()
            pdf.setFont(font_name, font_size)
            pdf.setFillColor(HexColor(style["color"]))
            current_y = page_height - (18 * mm)

        if style["alignment"] == "center":
            pdf.drawCentredString(x + (box_width / 2), current_y, line)
        elif style["alignment"] == "right":
            pdf.drawRightString(x + box_width, current_y, line)
        else:
            pdf.drawString(x, current_y, line)

        current_y -= line_height

    pdf.save()
    return buffer.getvalue()


def _write_story(container: Any, text: str, style: dict[str, Any], first_paragraph: Any | None = None) -> None:
    paragraphs = _split_paragraphs(text)
    paragraph = first_paragraph
    if paragraph is None:
        paragraph = container.paragraphs[0] if container.paragraphs else container.add_paragraph()
    paragraph.clear()
    _populate_paragraph(paragraph, paragraphs[0], style)

    for paragraph_text in paragraphs[1:]:
        extra = container.add_paragraph()
        _populate_paragraph(extra, paragraph_text, style)


def _populate_paragraph(paragraph: Any, text: str, style: dict[str, Any]) -> None:
    paragraph.alignment = ALIGNMENT_MAP[style["alignment"]]
    run = paragraph.add_run()
    _apply_word_run_style(run, style)

    lines = text.split("\n")
    run.text = lines[0]
    for line in lines[1:]:
        run.add_break()
        run.add_text(line)


def _apply_word_run_style(run: Any, style: dict[str, Any]) -> None:
    run.font.name = style["font_family"]
    run.font.size = Pt(style["font_size"])
    run.font.bold = style["bold"]
    run.font.italic = style["italic"]
    run.font.color.rgb = RGBColor.from_string(style["color"].replace("#", ""))

    if run._element.rPr is not None:
        run._element.rPr.rFonts.set(qn("w:eastAsia"), style["font_family"])


def _resolve_pdf_font(font_family: str, bold: bool, italic: bool) -> str:
    variant = "bold_italic" if bold and italic else "bold" if bold else "italic" if italic else "normal"
    cache_key = f"{font_family}:{variant}"
    if cache_key in REGISTERED_PDF_FONTS:
        return REGISTERED_PDF_FONTS[cache_key]

    font_file = WINDOWS_FONT_VARIANTS.get(font_family, {}).get(variant)
    if font_file:
        font_path = WINDOWS_FONT_DIR / font_file
        if font_path.exists():
            registered_name = f"{font_family.replace(' ', '')}-{variant}"
            try:
                pdfmetrics.registerFont(TTFont(registered_name, str(font_path)))
                REGISTERED_PDF_FONTS[cache_key] = registered_name
                return registered_name
            except Exception:
                pass

    fallback = PDF_FALLBACKS.get(font_family, PDF_FALLBACKS["Calibri"])[variant]
    REGISTERED_PDF_FONTS[cache_key] = fallback
    return fallback


def _wrap_pdf_text(text: str, font_name: str, font_size: int, box_width: float) -> list[str]:
    paragraphs = _split_paragraphs(text)
    wrapped_lines: list[str] = []

    for index, paragraph in enumerate(paragraphs):
        raw_lines = paragraph.split("\n") or [""]
        for raw_line in raw_lines:
            words = raw_line.split()
            if not words:
                wrapped_lines.append("")
                continue

            current = words[0]
            for word in words[1:]:
                trial = f"{current} {word}"
                if pdfmetrics.stringWidth(trial, font_name, font_size) <= box_width:
                    current = trial
                else:
                    wrapped_lines.append(current)
                    current = word

            while pdfmetrics.stringWidth(current, font_name, font_size) > box_width and len(current) > 1:
                split_at = max(1, len(current) // 2)
                wrapped_lines.append(current[:split_at])
                current = current[split_at:]

            wrapped_lines.append(current)

        if index < len(paragraphs) - 1:
            wrapped_lines.append("")

    return wrapped_lines or [""]


def _split_paragraphs(text: str) -> list[str]:
    normalized = text.replace("\r\n", "\n").replace("\r", "\n").strip()
    paragraphs = [part for part in re.split(r"\n\s*\n", normalized) if part.strip()]
    return paragraphs or [normalized]


def _normalized_lines(text: str) -> list[str]:
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    return lines or [text]


def _normalize_color(value: Any) -> str:
    color = str(value).strip() or "#1f3b73"
    if not re.fullmatch(r"#?[0-9a-fA-F]{6}", color):
        raise ValidationError("Choose a valid 6-digit color value.")
    return color if color.startswith("#") else f"#{color}"


def _sanitize_filename(value: Any) -> str:
    filename = str(value or "").strip()
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "-", filename).strip("-.")
    return cleaned[:60]


def _coerce_int(value: Any, label: str, minimum: int, maximum: int) -> int:
    try:
        number = int(value)
    except (TypeError, ValueError) as exc:
        raise ValidationError(f"{label} must be a whole number.") from exc

    if not minimum <= number <= maximum:
        raise ValidationError(f"{label} must be between {minimum} and {maximum}.")
    return number


def _coerce_float(value: Any, label: str, minimum: float, maximum: float) -> float:
    try:
        number = float(value)
    except (TypeError, ValueError) as exc:
        raise ValidationError(f"{label} must be a number.") from exc

    if not minimum <= number <= maximum:
        raise ValidationError(f"{label} must be between {minimum} and {maximum}.")
    return number
