"""Workbook export/import. No network, no disk, no streamlit."""

from __future__ import annotations

import itertools
import re
import zipfile
from dataclasses import dataclass, field
from html import unescape
from io import BytesIO

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from PIL import Image as PILImage

from services import schema


class SchemaError(Exception):
    """Uploaded file is not one of our workbooks."""


@dataclass
class EvidenceImage:
    data: bytes
    ext: str
    source_row: int
    source_col: int

    @property
    def size(self) -> int:
        return len(self.data)


@dataclass
class ExportRow:
    execution_id: int
    case_id: int
    summary: str
    steps_text: str
    current_status: str
    reference_png: bytes | None = None


@dataclass
class ParsedRow:
    row: int
    execution_id: int | None
    case_id: int | None
    summary: str
    client_status: str | None
    notes: str
    evidence: list[EvidenceImage] = field(default_factory=list)
    flags: list[str] = field(default_factory=list)

    @property
    def blocking_flags(self) -> list[str]:
        return [f for f in self.flags if f in BLOCKING_FLAGS]

    @property
    def include(self) -> bool:
        return not self.blocking_flags


@dataclass
class ParseResult:
    rows: list[ParsedRow]
    orphans: list[EvidenceImage]
    warnings: list[str]


BLOCKING_FLAGS = ("unknown execution", "overlapping", "invalid status")


def strip_html(value: str) -> str:
    text = re.sub(r"(?i)<br\s*/?>", "\n", value or "")
    text = re.sub(r"(?i)</(p|div|li|tr|h[1-6])>", "\n", text)
    text = re.sub(r"<[^>]+>", "", text)
    text = unescape(text)
    text = re.sub(r"[ \t]+\n", "\n", text)
    return re.sub(r"\n{3,}", "\n\n", text).strip()


def _fit_png(data: bytes, max_px: int = schema.REF_IMAGE_MAX_PX) -> bytes:
    image = PILImage.open(BytesIO(data))
    image = image.convert("RGB")
    image.thumbnail((max_px, max_px))
    out = BytesIO()
    image.save(out, format="PNG", optimize=True)
    return out.getvalue()


def image_ext(data: bytes) -> str:
    fmt = (PILImage.open(BytesIO(data)).format or "PNG").lower()
    return {"jpeg": "jpg", "mpo": "jpg"}.get(fmt, fmt)


def build_workbook(rows: list[ExportRow]) -> bytes:
    book = Workbook()
    sheet = book.active
    sheet.title = schema.SHEET_TITLE
    sheet.freeze_panes = f"A{schema.FIRST_DATA_ROW}"

    header_font = Font(bold=True)
    header_fill = PatternFill("solid", fgColor="DDEBF7")
    for col, name in enumerate(schema.HEADERS, start=1):
        cell = sheet.cell(row=schema.HEADER_ROW, column=col, value=name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[schema.HEADER_ROW].height = schema.HEADER_HEIGHT_PT

    for col, width in schema.COLUMN_WIDTHS.items():
        sheet.column_dimensions[sheet.cell(row=1, column=col).column_letter].width = width
    sheet.column_dimensions["A"].hidden = True
    sheet.column_dimensions["B"].hidden = True

    for offset, row in enumerate(rows):
        excel_row = schema.FIRST_DATA_ROW + offset
        sheet.cell(row=excel_row, column=schema.COL_EXEC_ID, value=row.execution_id)
        sheet.cell(row=excel_row, column=schema.COL_CASE_ID, value=row.case_id)
        text = row.summary
        if row.steps_text:
            text = f"{text}\n\n{row.steps_text}"
        case_cell = sheet.cell(row=excel_row, column=schema.COL_CASE_TEXT, value=text)
        case_cell.alignment = Alignment(vertical="top", wrap_text=True)
        notes_cell = sheet.cell(row=excel_row, column=schema.COL_NOTES)
        notes_cell.alignment = Alignment(vertical="top", wrap_text=True)
        sheet.row_dimensions[excel_row].height = schema.ROW_HEIGHT_PT

        if row.reference_png:
            try:
                image = XLImage(BytesIO(_fit_png(row.reference_png)))
                image.anchor = f"D{excel_row}"
                sheet.add_image(image)
            except Exception:  # noqa: S110 - row keeps an empty reference cell
                pass

    last_row = max(schema.FIRST_DATA_ROW, schema.FIRST_DATA_ROW + len(rows) - 1)
    validation = DataValidation(
        type="list",
        formula1='"' + ",".join(schema.STATUSES) + '"',
        allow_blank=True,
        showErrorMessage=True,
        errorTitle="Invalid status",
        error="Choose PASSED, FAILED, BLOCKED or leave blank.",
    )
    sheet.add_data_validation(validation)
    validation.add(f"E{schema.FIRST_DATA_ROW}:E{last_row}")

    sheet.protection.sheet = True
    sheet.protection.password = schema.PROTECTION_PASSWORD
    for excel_row in range(schema.FIRST_DATA_ROW, last_row + 1):
        for col in (schema.COL_STATUS, schema.COL_NOTES, schema.COL_EVIDENCE):
            sheet.cell(row=excel_row, column=col).protection = Protection(locked=False)
    sheet.protection.formatCells = False

    buffer = BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def _as_int(value) -> int | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, str) and value.strip().isdigit():
        return int(value.strip())
    return None


def _row_span(anchor) -> tuple[int, int]:
    start = anchor._from.row
    end = getattr(getattr(anchor, "to", None), "row", start)
    return start, end


def _image_bytes(image) -> bytes:
    try:
        return image._data()
    except Exception:  # fall back to the PIL handle
        buffer = BytesIO()
        image.ref.save(buffer, format="PNG")
        return buffer.getvalue()


def parse_workbook(data: bytes, valid_execution_ids: set[int]) -> ParseResult:
    try:
        book = load_workbook(BytesIO(data), data_only=True)
    except Exception as exc:
        raise SchemaError("This file cannot be opened as an .xlsx workbook.") from exc

    sheet = book.active
    header = tuple(
        sheet.cell(row=schema.HEADER_ROW, column=col).value for col in range(1, 8)
    )
    if header != schema.HEADERS:
        raise SchemaError(
            "Header row does not match the QA workbook contract. "
            "Use the file generated by this app, unmodified."
        )

    rows: dict[int, ParsedRow] = {}
    excel_row = schema.FIRST_DATA_ROW
    while True:
        raw_id = sheet.cell(row=excel_row, column=schema.COL_EXEC_ID).value
        raw_case = sheet.cell(row=excel_row, column=schema.COL_CASE_ID).value
        if raw_id is None and raw_case is None:
            break
        execution_id = _as_int(raw_id)
        case_id = _as_int(raw_case)
        summary = str(sheet.cell(row=excel_row, column=schema.COL_CASE_TEXT).value or "")
        summary = summary.split("\n", 1)[0]
        status = sheet.cell(row=excel_row, column=schema.COL_STATUS).value
        status = str(status).strip().upper() if status is not None else ""
        notes = str(sheet.cell(row=excel_row, column=schema.COL_NOTES).value or "").strip()

        flags: list[str] = []
        if execution_id is None or execution_id not in valid_execution_ids:
            flags.append("unknown execution")
        if status and status not in schema.STATUSES:
            flags.append("invalid status")
        if status == "FAILED" and not notes:
            flags.append("FAILED without notes")

        rows[excel_row] = ParsedRow(
            row=excel_row,
            execution_id=execution_id,
            case_id=case_id,
            summary=summary,
            client_status=status or None,
            notes=notes,
            flags=flags,
        )
        excel_row += 1

    orphans: list[EvidenceImage] = []
    spans: dict[int, tuple[int, int]] = {}
    anchored_images = 0
    for image in sheet._images:
        anchored_images += 1
        start_row, end_row = _row_span(image.anchor)
        col = image.anchor._from.col
        try:
            blob = _image_bytes(image)
            ext = image_ext(blob)
        except Exception:  # noqa: S112 - skip unreadable image blobs
            continue

        if col == schema.REF_ANCHOR_COL:
            continue  # our own reference image
        evidence = EvidenceImage(
            data=blob, ext=ext, source_row=start_row + 1, source_col=col + 1
        )
        target = rows.get(start_row + 1)
        if col != schema.EVIDENCE_ANCHOR_COL or target is None:
            orphans.append(evidence)
            continue
        target.evidence.append(evidence)
        spans.setdefault(start_row, (start_row, end_row))
        if end_row > start_row:
            spans[start_row] = (start_row, max(end_row, spans[start_row][1]))

    for row in rows.values():
        for image in row.evidence:
            if image.size > schema.MAX_EVIDENCE_BYTES:
                row.flags.append("evidence > 5 MB")

    ordered_spans = sorted(spans.values())
    for (a_start, a_end), (b_start, _b_end) in itertools.pairwise(ordered_spans):
        if b_start <= a_end:
            for row in rows.values():
                in_span = any(
                    a_start <= image.source_row - 1 <= a_end for image in row.evidence
                )
                if in_span and "overlapping" not in row.flags:
                    row.flags.append("overlapping")

    warnings: list[str] = []
    try:
        with zipfile.ZipFile(BytesIO(data)) as archive:
            media = [n for n in archive.namelist() if n.startswith("xl/media/")]
        if len(media) > anchored_images:
            warnings.append(
                f"{len(media) - anchored_images} image(s) are not floating on the sheet. "
                "Ask the client to paste with Ctrl+V instead of 'Place in Cell'."
            )
    except Exception:  # noqa: S110 - media count is best effort
        pass

    parsed = sorted(rows.values(), key=lambda r: r.row)
    return ParseResult(rows=parsed, orphans=orphans, warnings=warnings)
