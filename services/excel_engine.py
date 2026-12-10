"""Workbook export/import. No network, no disk, no streamlit."""

from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field
from html import unescape
from io import BytesIO

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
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
class Step:
    number: str = ""
    who: str = ""
    username: str = ""
    action: str = ""
    expected: str = ""
    reference: str = ""


@dataclass
class CaseSheet:
    kind: str = ""  # Group ("Filing") or the legacy "Failure — refused at filing"
    goal: str = ""  # "Goal:" or the legacy "Before you start:"
    source: str = ""  # "Source:" feature file or the legacy "Automated twin:"
    who: str = ""
    steps: list[Step] = field(default_factory=list)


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

# One row per step, like the client's own manual: a step starts at "Step N — who"
# and carries "Do this", "Expected result" and the reference screenshot name.
STEP_HEADING = re.compile(r"(?i)^step\s+(\d+)\s*[-\u2013\u2014]\s*(.*)$")
LABEL_ACTION = re.compile(r"(?i)^do this\s*:?\s*$")
LABEL_EXPECTED = re.compile(r"(?i)^expected result\s*:?\s*$")
LABEL_REFERENCE = re.compile(r"(?i)^reference screenshot\s*:?\s*(.*)$")
SCREENSHOT_LINE = re.compile(r"(?i)^\[screenshot:\s*(.+?)\]\s*$")
SIGN_IN = re.compile(r"(?i)^sign-in\s*:\s*(.+)$")
EMAIL = re.compile(r"[\w.+'-]+@[\w.-]+\.\w+")

# Current Kiwi cases are BDD scripts: Goal / Who / Status, then Gherkin bullets.
GHERKIN = re.compile(r"(?i)^[•*\-]\s*(given|when|then|and|but)\b\s*(.*)")
LABEL = re.compile(
    r"(?i)^(goal|who|status|group|before you start|automated twin|recording the result)"
    r"\s*:\s*(.*)"
)
SOURCE_SPLIT = re.compile(r"(?is)\bsource\s*:\s*")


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
    text = re.sub(r"(?m)^[ \t]{0,3}#{1,6}[ \t]*", "", text)  # never \s: it eats blank lines
    text = re.sub(r"(?m)^[ \t]*[-*][ \t]+", "• ", text)
    text = re.sub(r"\*([^*\n]+)\*", r"\1", text)  # italic, after bullets so "* item" survives
    return text.strip()


def _paragraphs(steps_text: str) -> list[str]:
    return [
        part.strip()
        for part in re.split(r"\n\s*\n", strip_markdown(steps_text))
        if part.strip()
    ]


def _make_step(number: str, who: str, lines: list[str]) -> Step:
    step = Step(number=number, who=who)
    action: list[str] = []
    expected: list[str] = []
    bucket = action
    seen_action = False
    for raw in lines:
        line = raw.strip()
        if not line:
            continue
        shot = SCREENSHOT_LINE.match(line)
        if shot:
            step.reference = step.reference or shot.group(1).strip()
            continue
        sign_in = SIGN_IN.match(line)
        if sign_in and not seen_action:
            step.username = sign_in.group(1).strip()
            continue
        if LABEL_ACTION.match(line):
            seen_action = True
            bucket = action
            continue
        if LABEL_EXPECTED.match(line):
            bucket = expected
            continue
        reference = LABEL_REFERENCE.match(line)
        if reference:
            if reference.group(1).strip():
                step.reference = reference.group(1).strip().strip("`")
            continue
        bucket.append(line)
    step.action = "\n".join(action).strip()
    step.expected = "\n".join(expected).strip()
    if not step.username:
        emails = EMAIL.findall("\n".join(lines))
        step.username = next(
            (mail for mail in emails if mail.startswith("bu2+")),
            emails[0] if emails else "",
        )
    return step


def _label_value(paragraph: str) -> str:
    """`Goal: text\\nmore` -> `text\\nmore`; the label becomes a column header."""
    first, _, rest = paragraph.partition("\n")
    _, _, tail = first.partition(":")
    return "\n".join(part for part in (tail.strip(), rest.strip()) if part).strip()


def _group_and_source(paragraph: str) -> tuple[str, str]:
    """`Group: Filing. Source: `x.feature`.` -> ('Filing', 'x.feature')."""
    parts = SOURCE_SPLIT.split(paragraph, maxsplit=1)
    group = re.sub(r"(?i)^group\s*:\s*", "", parts[0]).strip(" .")
    source = parts[1].strip().strip("`").rstrip(".") if len(parts) > 1 else ""
    return group, source


def _gherkin_steps(paragraph: str) -> list[Step]:
    """Given/When become 'Do this'; Then and the And lines under it become the result."""
    steps: list[Step] = []
    branch = ""
    for line in paragraph.splitlines():
        match = GHERKIN.match(line.strip())
        if not match:
            continue
        word = match.group(1).capitalize()
        if word.lower() in ("given", "when", "then"):
            branch = word.lower()
        text = f"{word} {match.group(2).strip()}".strip()
        step = Step(number=str(len(steps) + 1))
        if branch == "then":
            step.expected = text
        else:
            step.action = text
        steps.append(step)
    return steps


def parse_case(steps_text: str) -> CaseSheet:
    """Kiwi case text -> the manual sheet's columns. Unlabelled text stays in 'Do this'."""
    case = CaseSheet()
    preamble: list[str] = []
    blocks: list[tuple[str, str, list[str]]] = []
    for paragraph in _paragraphs(steps_text):
        first_line, _, rest = paragraph.partition("\n")
        heading = STEP_HEADING.match(first_line)
        if heading:
            blocks.append(
                (heading.group(1), heading.group(2).strip(), [rest] if rest.strip() else [])
            )
        elif blocks:
            blocks[-1][2].append(paragraph)  # still inside the current step
        else:
            preamble.append(paragraph)

    case.steps = [
        _make_step(number, who, "\n".join(parts).splitlines())
        for number, who, parts in blocks
    ]

    for paragraph in preamble:
        if any(GHERKIN.match(line.strip()) for line in paragraph.splitlines()):
            case.steps.extend(_gherkin_steps(paragraph))  # BDD: one row per line
            continue
        label = LABEL.match(paragraph.partition("\n")[0])
        if label:
            name = label.group(1).lower()
            if name == "group":
                case.kind, case.source = _group_and_source(paragraph)
            elif name == "automated twin":
                case.source = _label_value(paragraph)
            elif name == "who":
                case.who = _label_value(paragraph)
            elif name in ("goal", "before you start"):
                case.goal = _label_value(paragraph)
            continue  # "Status:" and "Recording the result:" are not columns
        if not case.kind:
            case.kind = paragraph
        else:
            case.goal = "\n\n".join(part for part in (case.goal, paragraph) if part)
    for step in case.steps:
        step.who = step.who or case.who
    return case


def _fit_gallery(data: bytes) -> bytes:
    """Screenshots are photos of screens; JPEG keeps the workbook emailable."""
    image = PILImage.open(BytesIO(data))
    image = image.convert("RGB")
    image.thumbnail((schema.REF_GALLERY_MAX_PX, schema.REF_GALLERY_MAX_PX))
    out = BytesIO()
    image.save(out, format="JPEG", quality=schema.REF_GALLERY_QUALITY, optimize=True)
    return out.getvalue()


def image_ext(data: bytes) -> str:
    fmt = (PILImage.open(BytesIO(data)).format or "PNG").lower()
    return {"jpeg": "jpg", "mpo": "jpg"}.get(fmt, fmt)


def _style_header(
    sheet, headers: tuple[str, ...], widths: dict[int, int], row: int | None = None
) -> None:
    row = row or schema.HEADER_ROW
    font = Font(bold=True, size=10, color=schema.HEADER_FONT_COLOR)
    fill = PatternFill("solid", fgColor=schema.HEADER_FILL)
    rule = Side(style="thin", color=schema.RULE_COLOR)
    border = Border(left=rule, right=rule, top=rule, bottom=rule)
    for col, name in enumerate(headers, start=1):
        cell = sheet.cell(row=row, column=col, value=name)
        cell.font = font
        cell.fill = fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    sheet.row_dimensions[row].height = schema.HEADER_HEIGHT_PT
    for col, width in widths.items():
        sheet.column_dimensions[sheet.cell(row=1, column=col).column_letter].width = width


def _style_banner(sheet) -> None:
    title = sheet.cell(
        row=schema.TITLE_ROW, column=schema.COL_MANUAL_ID, value=schema.TITLE_TEXT
    )
    title.font = Font(bold=True, size=14)
    sheet.row_dimensions[schema.TITLE_ROW].height = schema.TITLE_HEIGHT_PT

    sheet.merge_cells(
        start_row=schema.BLURB_ROW,
        start_column=1,
        end_row=schema.BLURB_ROW,
        end_column=len(schema.HEADERS),
    )
    blurb = sheet.cell(row=schema.BLURB_ROW, column=1, value=schema.BLURB_TEXT)
    blurb.font = Font(size=10)
    blurb.alignment = Alignment(vertical="top", wrap_text=True)
    sheet.row_dimensions[schema.BLURB_ROW].height = schema.BLURB_HEIGHT_PT


def _put(sheet, row: int, column: int, value, bold: bool = False) -> None:
    cell = sheet.cell(row=row, column=column)
    cell.value = value or None
    cell.font = Font(size=10, bold=bold)
    cell.alignment = Alignment(vertical="top", wrap_text=True)


def _manual_id(summary: str, case_id: int) -> str:
    title = strip_markdown(summary)
    return title.split(" · ")[0].strip() if " · " in title else f"CASE {case_id}"


def _rule_row(sheet, row: int) -> None:
    rule = Side(style="thin", color=schema.RULE_COLOR)
    border = Border(left=rule, right=rule, top=rule, bottom=rule)
    for col in range(schema.COL_MANUAL_ID, schema.COL_EVIDENCE + 1):
        sheet.cell(row=row, column=col).border = border


def _result_colours(sheet, first: int, last: int) -> None:
    for value, colour in schema.RESULT_FILLS.items():
        sheet.conditional_formatting.add(
            f"N{first}:N{last}",
            CellIsRule(
                operator="equal",
                formula=[f'"{value}"'],
                fill=PatternFill("solid", fgColor=colour),
            ),
        )


def build_workbook(rows: list[ExportRow]) -> bytes:
    """One row per step, shaped like the client's own test-script manual."""
    book = Workbook()
    sheet = book.active
    sheet.title = schema.SHEET_TITLE
    sheet.sheet_view.zoomScale = 90
    sheet.freeze_panes = "F5"
    _style_banner(sheet)
    _style_header(sheet, schema.HEADERS, schema.COLUMN_WIDTHS)
    sheet.column_dimensions["A"].hidden = True
    sheet.column_dimensions["B"].hidden = True

    validation = DataValidation(
        type="list",
        formula1='"' + ",".join(schema.RESULT_VALUES) + '"',
        allow_blank=True,
        showErrorMessage=True,
        errorTitle="Choose a result",
        error="Pass, Fail, Blocked or Not applicable.",
        showInputMessage=True,
        promptTitle="Result",
        prompt="Pass, Fail, Blocked or Not applicable.",
    )
    sheet.add_data_validation(validation)

    has_references = any(row.references for row in rows)
    gallery = book.create_sheet(schema.SHEET_REFERENCES) if has_references else None
    gallery_row = 1
    if gallery is not None:
        _style_header(
            gallery, ("Case", "Reference screenshot"), {1: 48, 2: 70}, row=1
        )
        gallery_row = 2

    input_fill = PatternFill("solid", fgColor=schema.INPUT_FILL)
    band_fill = PatternFill("solid", fgColor=schema.BAND_COLOR)
    excel_row = schema.FIRST_DATA_ROW
    for index, row in enumerate(rows):
        case = parse_case(row.steps_text)
        steps = case.steps or [Step(action=strip_markdown(row.steps_text))]
        first = excel_row
        last = first + len(steps) - 1
        gallery_start = None
        if gallery is not None and row.references:
            gallery_start = gallery_row
            gallery_row = _write_gallery(gallery, row, gallery_row)

        manual_id = _manual_id(row.summary, row.case_id)
        title = strip_markdown(row.summary)
        test_text = title.split(" · ", 1)[1] if " · " in title else title
        kind = case.kind
        while True:  # "Failure — refused at filing — <title>": keep the short label
            head, separator, tail = kind.rpartition(" — ")
            if not separator or tail[:30] not in title:
                break
            kind = head
        for offset, step in enumerate(steps):
            current = first + offset
            if index % 2:  # every other test reads as a grey block
                for col in range(schema.COL_MANUAL_ID, schema.COL_REFERENCE + 1):
                    sheet.cell(row=current, column=col).fill = band_fill
            if offset == 0:
                sheet.cell(row=current, column=schema.COL_EXEC_ID, value=row.execution_id)
                sheet.cell(row=current, column=schema.COL_CASE_ID, value=row.case_id)
                _put(sheet, current, schema.COL_KIND, kind, bold=True)
                _put(
                    sheet,
                    current,
                    schema.COL_TEST,
                    test_text or f"Case {row.case_id}",
                    bold=True,
                )
                _put(sheet, current, schema.COL_AUTOMATED, case.source)
                _put(sheet, current, schema.COL_BEFORE, case.goal)
            _put(sheet, current, schema.COL_MANUAL_ID, manual_id, bold=offset == 0)
            _put(sheet, current, schema.COL_STEP, step.number)
            _put(sheet, current, schema.COL_WHO, step.who)
            _put(sheet, current, schema.COL_USERNAME, step.username)
            _put(sheet, current, schema.COL_ACTION, step.action)
            _put(sheet, current, schema.COL_EXPECTED, step.expected)

            link = sheet.cell(row=current, column=schema.COL_REFERENCE)
            link.alignment = Alignment(vertical="top", wrap_text=True)
            if step.reference:
                link.value = step.reference
            elif offset == 0 and gallery_start is not None:
                link.value = f"Open references ({len(row.references)})"
            if link.value:
                link.font = Font(size=10, color=schema.LINK_COLOR, underline="single")
                if gallery_start is not None:
                    link.hyperlink = Hyperlink(
                        ref=link.coordinate,
                        location=f"{schema.SHEET_REFERENCES}!A{gallery_start}",
                        display=link.value,
                    )

            for col in (schema.COL_RESULT, schema.COL_NOTES, schema.COL_EVIDENCE):
                cell = sheet.cell(row=current, column=col)
                cell.fill = input_fill
                cell.protection = Protection(locked=False)
            _rule_row(sheet, current)

        validation.add(f"N{first}:N{last}")
        _result_colours(sheet, first, last)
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
        sheet.cell(row=schema.HEADER_ROW, column=col).value
        for col in range(1, len(schema.HEADERS) + 1)
    )
    if header != schema.HEADERS:
        raise SchemaError(
            "Header row does not match the QA workbook contract. "
            "Use the file generated by this app, unmodified."
        )

    blocks: list[dict] = []
    excel_row = schema.FIRST_DATA_ROW
    while excel_row <= sheet.max_row:
        raw_id = sheet.cell(row=excel_row, column=schema.COL_EXEC_ID).value
        raw_case = sheet.cell(row=excel_row, column=schema.COL_CASE_ID).value
        raw_manual = sheet.cell(row=excel_row, column=schema.COL_MANUAL_ID).value
        if raw_id is None and raw_case is None and not str(raw_manual or "").strip():
            if blocks:
                break  # first empty row after the data ends
            excel_row += 1
            continue
        if raw_id is not None or raw_case is not None:
            blocks.append(
                {
                    "row": excel_row,
                    "execution_id": _as_int(raw_id),
                    "case_id": _as_int(raw_case),
                    "summary": str(
                        sheet.cell(row=excel_row, column=schema.COL_TEST).value or ""
                    )
                    .split("\n", 1)[0]
                    .strip(),
                    "last": excel_row,
                    "results": [],
                    "notes": [],
                }
            )
        elif not blocks:
            excel_row += 1
            continue
        block = blocks[-1]
        block["last"] = excel_row
        step = str(sheet.cell(row=excel_row, column=schema.COL_STEP).value or "").strip()
        block["results"].append(
            (step, sheet.cell(row=excel_row, column=schema.COL_RESULT).value)
        )
        note = sheet.cell(row=excel_row, column=schema.COL_NOTES).value
        if note is not None and str(note).strip():
            block["notes"].append((step, str(note).strip()))
        excel_row += 1

    rows: dict[int, ParsedRow] = {}
    for block in blocks:
        statuses: list[str] = []
        invalid = False
        failed_without_note = False
        for step, raw_result in block["results"]:
            text = str(raw_result).strip() if raw_result is not None else ""
            if not text:
                continue
            mapped = schema.RESULT_TO_STATUS.get(text.lower())
            if mapped is None:
                invalid = True
                continue
            statuses.append(mapped)
            if mapped == "FAILED" and not any(s == step for s, _ in block["notes"]):
                failed_without_note = True
        status = next(
            (name for name in ("FAILED", "BLOCKED", "PASSED", "WAIVED") if name in statuses),
            None,
        )
        notes = "\n".join(
            f"Step {step}: {note}" if step else note for step, note in block["notes"]
        )
        flags: list[str] = []
        if block["execution_id"] is None or block["execution_id"] not in valid_execution_ids:
            flags.append("unknown execution")
        if invalid:
            flags.append("invalid status")
        if failed_without_note:
            flags.append("FAILED without notes")
        rows[block["row"]] = ParsedRow(
            row=block["row"],
            execution_id=block["execution_id"],
            case_id=block["case_id"],
            summary=block["summary"],
            client_status=status,
            notes=notes,
            flags=flags,
        )

    orphans: list[EvidenceImage] = []
    # Count anchors on every sheet: the References gallery legitimately holds
    # images that never appear on the main sheet.
    anchored_images = sum(len(ws._images) for ws in book.worksheets if ws is not sheet)
    for image in sheet._images:
        anchored_images += 1
        start_row, end_row = _row_span(image.anchor)
        col = image.anchor._from.col
        try:
            blob = _image_bytes(image)
            ext = image_ext(blob)
        except Exception:  # noqa: S112 - skip unreadable image blobs
            continue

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
