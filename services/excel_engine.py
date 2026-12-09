"""Workbook export/import. No network, no disk, no streamlit."""

from __future__ import annotations

import math
import re
import zipfile
from dataclasses import dataclass, field
from html import unescape
from io import BytesIO

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink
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
    references: list[tuple[str, bytes]] = field(default_factory=list)

    @property
    def reference_png(self) -> bytes | None:
        """First reference image, for the side-by-side preview in the UI."""
        return self.references[0][1] if self.references else None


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
    # Kiwi stores pasted HTML escaped (&lt;a ...&gt;), so unescape before stripping tags.
    text = unescape(value or "")
    text = re.sub(
        r'(?is)<img[^>]*src="[^"]*?([^"/]+)"[^>]*>', r"[screenshot: \1]", text
    )
    text = re.sub(r"(?i)<br\s*/?>", "\n", text)
    text = re.sub(r"(?i)</(p|div|li|tr|h[1-6])>", "\n", text)
    text = re.sub(r"<[^>]+>", "", text)
    text = re.sub(r"[ \t]+\n", "\n", text)
    return re.sub(r"\n{3,}", "\n\n", text).strip()


def strip_markdown(value: str) -> str:
    """Kiwi case text is Markdown; a spreadsheet cell is not. Keep the words, drop the syntax."""
    text = re.sub(r"\*\*(.+?)\*\*", r"\1", value or "")
    text = re.sub(r"`([^`\n]+)`", r"\1", text)
    text = re.sub(r"(?m)^\s{0,3}#{1,6}\s*", "", text)
    return re.sub(r"(?m)^\s*[-*]\s+", "• ", text).strip()


def _fit_gallery(data: bytes) -> bytes:
    """Screenshots are photos of screens; JPEG keeps the workbook emailable."""
    image = PILImage.open(BytesIO(data))
    image = image.convert("RGB")
    image.thumbnail((schema.REF_GALLERY_MAX_PX, schema.REF_GALLERY_MAX_PX))
    out = BytesIO()
    image.save(out, format="JPEG", quality=schema.REF_GALLERY_QUALITY, optimize=True)
    return out.getvalue()


def _line_height(text: str, width_chars: int = 78) -> float:
    wrapped = sum(max(1, math.ceil(len(part) / width_chars)) for part in str(text).split("\n"))
    return max(20.0, min(schema.MAX_ROW_HEIGHT_PT, schema.LINE_HEIGHT_PT * wrapped + 4))


def image_ext(data: bytes) -> str:
    fmt = (PILImage.open(BytesIO(data)).format or "PNG").lower()
    return {"jpeg": "jpg", "mpo": "jpg"}.get(fmt, fmt)


def _style_header(sheet, headers: tuple[str, ...], widths: dict[int, int]) -> None:
    font = Font(bold=True)
    fill = PatternFill("solid", fgColor="DDEBF7")
    for col, name in enumerate(headers, start=1):
        cell = sheet.cell(row=schema.HEADER_ROW, column=col, value=name)
        cell.font = font
        cell.fill = fill
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[schema.HEADER_ROW].height = schema.HEADER_HEIGHT_PT
    for col, width in widths.items():
        sheet.column_dimensions[sheet.cell(row=1, column=col).column_letter].width = width


def _steps_lines(steps_text: str) -> list[str]:
    lines = [line.strip() for line in strip_markdown(steps_text).splitlines() if line.strip()]
    kept: list[str] = []
    for line in lines:
        match = re.fullmatch(r"\[screenshot: (.+?)\]", line)
        if match and kept and match.group(1) in kept[-1]:
            continue  # the step text already names that screenshot
        kept.append(line)
    return kept


def build_workbook(rows: list[ExportRow]) -> bytes:
    """One row per step; each execution is a shaded block, images go to References."""
    book = Workbook()
    sheet = book.active
    sheet.title = schema.SHEET_TITLE
    sheet.freeze_panes = f"A{schema.FIRST_DATA_ROW}"
    _style_header(sheet, schema.HEADERS, schema.COLUMN_WIDTHS)
    sheet.column_dimensions["A"].hidden = True
    sheet.column_dimensions["B"].hidden = True

    validation = DataValidation(
        type="list",
        formula1='"' + ",".join(schema.STATUSES) + '"',
        allow_blank=True,
        showErrorMessage=True,
        errorTitle="Invalid status",
        error="Choose PASSED, FAILED, BLOCKED or leave blank.",
        showInputMessage=True,
        promptTitle="Status",
        prompt="Pick PASSED, FAILED or BLOCKED.",
    )
    sheet.add_data_validation(validation)

    has_references = any(row.references for row in rows)
    gallery = book.create_sheet(schema.SHEET_REFERENCES) if has_references else None
    if gallery is not None:
        _style_header(gallery, ("Case", "Reference screenshot"), {1: 48, 2: 70})
    gallery_row = schema.FIRST_DATA_ROW
    blocked_band = PatternFill("solid", fgColor=schema.BAND_COLOR)

    excel_row = schema.FIRST_DATA_ROW
    for index, row in enumerate(rows):
        lines = _steps_lines(row.steps_text)
        first = excel_row
        last = first + len(lines)
        texts = [strip_markdown(row.summary) or f"Case {row.case_id}", *lines]

        for offset, text in enumerate(texts):
            current = first + offset
            if index % 2:
                for col in range(1, len(schema.HEADERS) + 1):
                    sheet.cell(row=current, column=col).fill = blocked_band
            cell = sheet.cell(row=current, column=schema.COL_CASE_TEXT, value=text)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if offset == 0:
                cell.font = Font(bold=True)
            sheet.row_dimensions[current].height = _line_height(text)

        sheet.cell(row=first, column=schema.COL_EXEC_ID, value=row.execution_id)
        sheet.cell(row=first, column=schema.COL_CASE_ID, value=row.case_id)

        link = sheet.cell(row=first, column=schema.COL_REF_IMAGE)
        link.alignment = Alignment(vertical="top", wrap_text=True)
        link.protection = Protection(locked=False)
        if gallery is not None and row.references:
            link.value = f"Open references ({len(row.references)})"
            link.font = Font(color="0563C1", underline="single")
            link.hyperlink = Hyperlink(
                ref=link.coordinate,
                location=f"{schema.SHEET_REFERENCES}!A{gallery_row}",
                display=link.value,
            )
            gallery_row = _write_gallery(gallery, row, gallery_row)
        else:
            link.value = "No reference image"

        validation.add(f"E{first}:E{last}")
        for current in range(first, last + 1):
            for col in (schema.COL_STATUS, schema.COL_NOTES, schema.COL_EVIDENCE):
                sheet.cell(row=current, column=col).protection = Protection(locked=False)
        excel_row = last + 1

    sheet.protection.sheet = True
    sheet.protection.password = schema.PROTECTION_PASSWORD
    sheet.protection.formatCells = False

    buffer = BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def _write_gallery(sheet, row: ExportRow, start: int) -> int:
    title = sheet.cell(
        row=start,
        column=1,
        value=f"Execution {row.execution_id} · Case {row.case_id} — {strip_markdown(row.summary)}",
    )
    title.font = Font(bold=True)
    current = start + 1
    for filename, data in row.references:
        name = sheet.cell(row=current, column=1, value=filename)
        name.alignment = Alignment(vertical="top", wrap_text=True)
        try:
            image = XLImage(BytesIO(_fit_gallery(data)))
            scale = min(
                schema.REF_GALLERY_WIDTH_PX / image.width,
                schema.REF_GALLERY_MAX_HEIGHT_PX / image.height,
            )
            image.width = int(image.width * scale)
            image.height = int(image.height * scale)
            image.anchor = f"B{current}"
            sheet.add_image(image)
            sheet.row_dimensions[current].height = min(
                schema.MAX_ROW_HEIGHT_PT, image.height * 0.75 + 4
            )
        except Exception:  # an unreadable file keeps its name only
            name.value = f"{filename} (unreadable)"
        current += 2  # one blank row between screenshots
    return current + 1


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

    blocks: list[dict] = []
    excel_row = schema.FIRST_DATA_ROW
    while True:
        raw_id = sheet.cell(row=excel_row, column=schema.COL_EXEC_ID).value
        raw_case = sheet.cell(row=excel_row, column=schema.COL_CASE_ID).value
        raw_text = sheet.cell(row=excel_row, column=schema.COL_CASE_TEXT).value
        has_text = bool(str(raw_text or "").strip())
        if raw_id is None and raw_case is None and not has_text:
            break
        if raw_id is not None or raw_case is not None:
            blocks.append(
                {
                    "row": excel_row,
                    "execution_id": _as_int(raw_id),
                    "case_id": _as_int(raw_case),
                    "summary": str(raw_text or "").split("\n", 1)[0].strip(),
                    "last": excel_row,
                    "status": None,
                    "notes": "",
                }
            )
        elif not blocks:
            excel_row += 1
            continue
        else:
            blocks[-1]["last"] = excel_row

        block = blocks[-1]
        status = _status_at(sheet, excel_row)
        if status and block["status"] is None:
            block["status"] = status
        notes = _notes_at(sheet, excel_row)
        if notes and not block["notes"]:
            block["notes"] = notes
        excel_row += 1

    rows: dict[int, ParsedRow] = {}
    for block in blocks:
        execution_id = block["execution_id"]
        status = block["status"]
        flags: list[str] = []
        if execution_id is None or execution_id not in valid_execution_ids:
            flags.append("unknown execution")
        if status and status not in schema.STATUSES:
            flags.append("invalid status")
        if status == "FAILED" and not block["notes"]:
            flags.append("FAILED without notes")
        rows[block["row"]] = ParsedRow(
            row=block["row"],
            execution_id=execution_id,
            case_id=block["case_id"],
            summary=block["summary"],
            client_status=status,
            notes=block["notes"],
            flags=flags,
        )

    orphans: list[EvidenceImage] = []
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
        owners = [
            block for block in blocks if block["row"] <= start_row + 1 <= block["last"]
        ]
        if col != schema.EVIDENCE_ANCHOR_COL or not owners:
            orphans.append(evidence)
            continue
        rows[owners[0]["row"]].evidence.append(evidence)
        if end_row > start_row:
            touched = [
                block
                for block in blocks
                if not (block["last"] < start_row + 1 or block["row"] > end_row + 1)
            ]
            if len(touched) > 1:
                for block in touched:
                    if "overlapping" not in rows[block["row"]].flags:
                        rows[block["row"]].flags.append("overlapping")

    for row in rows.values():
        for image in row.evidence:
            if image.size > schema.MAX_EVIDENCE_BYTES:
                row.flags.append("evidence > 5 MB")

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


def _status_at(sheet, row: int) -> str | None:
    value = sheet.cell(row=row, column=schema.COL_STATUS).value
    text = str(value).strip().upper() if value is not None else ""
    return text or None


def _notes_at(sheet, row: int) -> str:
    value = sheet.cell(row=row, column=schema.COL_NOTES).value
    return str(value).strip() if value is not None else ""
