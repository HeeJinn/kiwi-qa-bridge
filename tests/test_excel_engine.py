import re
import zipfile
from io import BytesIO

import pytest
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from PIL import Image as PILImage

from services import schema
from services.excel_engine import (
    ExportRow,
    SchemaError,
    build_workbook,
    parse_workbook,
    strip_html,
)

STEPS = (
    "**Before you start:** read this\n\n"
    "#### Step 1 — sign in\n**Do this**\nOpen the page.\n\n"
    "#### Step 2 — open the form\nPress the button."
)


def png(color=(200, 30, 30), size=(24, 24)) -> bytes:
    buffer = BytesIO()
    PILImage.new("RGB", size, color).save(buffer, format="PNG")
    return buffer.getvalue()


def sample_rows(count: int = 2) -> list[ExportRow]:
    return [
        ExportRow(
            execution_id=101 + index,
            case_id=201 + index,
            summary=f"Case {index}",
            steps_text=STEPS,
            current_status="IDLE",
            references=[("shot-1.png", png())] if index == 0 else [],
        )
        for index in range(count)
    ]


def test_headers_protection_and_dropdown():
    workbook = load_workbook(BytesIO(build_workbook(sample_rows())))
    sheet = workbook[schema.SHEET_TITLE]

    assert tuple(cell.value for cell in sheet[1][:7]) == schema.HEADERS
    assert sheet.protection.sheet is True
    assert sheet.column_dimensions["A"].hidden is True
    assert sheet.column_dimensions["B"].hidden is True
    assert sheet["E2"].protection.locked is False
    assert sheet["F2"].protection.locked is False
    assert sheet["G2"].protection.locked is False
    assert sheet["C2"].protection.locked is True

    validations = sheet.data_validations.dataValidation
    assert len(validations) == 1
    assert "PASSED" in validations[0].formula1
    assert "E2:E5" in validations[0].sqref


def test_each_step_is_one_cell_and_blocks_alternate_color():
    sheet = load_workbook(BytesIO(build_workbook(sample_rows())))[schema.SHEET_TITLE]

    assert sheet["C2"].value == "Case 0"
    assert sheet["C3"].value == "Before you start: read this"
    assert sheet["C4"].value == "Step 1 — sign in\nDo this\nOpen the page."
    assert sheet["C5"].value == "Step 2 — open the form\nPress the button."
    assert sheet["C6"].value == "Case 1"
    assert sheet["A2"].value == 101
    assert sheet["A6"].value == 102
    assert sheet["A3"].value is None  # continuation rows carry no ids

    assert sheet["C2"].fill.fgColor.rgb in (None, "00000000")  # first block unshaded
    assert sheet["C6"].fill.fgColor.rgb == "00" + schema.BAND_COLOR

    assert sheet["C2"].border.top.style == schema.BLOCK_BORDER_STYLE
    assert sheet["C5"].border.bottom.style == schema.BLOCK_BORDER_STYLE
    assert sheet["G3"].border.right.style == schema.BLOCK_BORDER_STYLE
    assert sheet["C5"].border.top.style is None  # only the perimeter is drawn


def test_status_and_notes_merge_over_the_whole_block():
    sheet = load_workbook(BytesIO(build_workbook(sample_rows())))[schema.SHEET_TITLE]
    merged = {str(cells) for cells in sheet.merged_cells.ranges}
    assert "E2:E5" in merged
    assert "F2:F5" in merged
    assert "G2:G5" not in merged  # evidence is pasted per row


def test_markdown_markers_are_stripped():
    sheet = load_workbook(BytesIO(build_workbook(sample_rows(1))))[schema.SHEET_TITLE]
    text = " ".join(str(sheet.cell(row=row, column=3).value) for row in range(2, 6))
    assert "**" not in text
    assert "Before you start: read this" in text


def test_reference_link_points_at_the_gallery_sheet():
    workbook = load_workbook(BytesIO(build_workbook(sample_rows())))
    sheet = workbook[schema.SHEET_TITLE]
    gallery = workbook[schema.SHEET_REFERENCES]

    assert sheet["D2"].value == "Open references (1)"
    assert sheet["D2"].hyperlink.location.startswith(f"{schema.SHEET_REFERENCES}!A")
    assert "Execution 101" in gallery["A2"].value
    assert gallery["A3"].value == "shot-1.png"
    assert len(gallery._images) == 1
    assert gallery._images[0].anchor._from.col == 1  # column B
    assert sheet["D6"].value == "No reference image"


def test_gallery_sheet_does_not_trigger_the_paste_warning():
    parsed = parse_workbook(build_workbook(sample_rows()), {101, 102})
    assert parsed.warnings == []


def test_gallery_images_are_never_parsed_as_evidence():
    data = build_workbook(sample_rows())
    parsed = parse_workbook(data, {101, 102})
    assert all(not row.evidence for row in parsed.rows)
    assert parsed.orphans == []


def test_roundtrip_status_and_notes():
    data = build_workbook(sample_rows())
    workbook = load_workbook(BytesIO(data))
    sheet = workbook[schema.SHEET_TITLE]
    sheet["E2"] = "FAILED"
    sheet["F2"] = "button stays grey"
    buffer = BytesIO()
    workbook.save(buffer)

    parsed = parse_workbook(buffer.getvalue(), {101, 102})
    first = parsed.rows[0]
    assert first.execution_id == 101
    assert first.client_status == "FAILED"
    assert first.notes == "button stays grey"
    assert "FAILED without notes" not in first.flags
    assert first.include is True


def test_a_status_written_below_the_merged_anchor_is_still_read():
    data = build_workbook(sample_rows())
    workbook = load_workbook(BytesIO(data))
    sheet = workbook[schema.SHEET_TITLE]
    sheet.unmerge_cells("E2:E5")  # a client who unprotects and unmerges
    sheet["E4"] = "FAILED"
    sheet["F2"] = "typed on a step row"
    buffer = BytesIO()
    workbook.save(buffer)

    first = parse_workbook(buffer.getvalue(), {101, 102}).rows[0]
    assert first.client_status == "FAILED"
    assert first.notes == "typed on a step row"


def test_failed_without_notes_is_flagged():
    data = build_workbook(sample_rows())
    workbook = load_workbook(BytesIO(data))
    workbook[schema.SHEET_TITLE]["E2"] = "FAILED"
    buffer = BytesIO()
    workbook.save(buffer)

    parsed = parse_workbook(buffer.getvalue(), {101, 102})
    assert "FAILED without notes" in parsed.rows[0].flags
    assert parsed.rows[0].include is True  # non-blocking: QA decides


def test_evidence_only_from_column_g_and_orphans_elsewhere():
    data = build_workbook(sample_rows())
    workbook = load_workbook(BytesIO(data))
    sheet = workbook[schema.SHEET_TITLE]

    good = XLImage(BytesIO(png((0, 120, 0))))
    good.anchor = "G3"  # a step row inside the first block
    sheet.add_image(good)

    misplaced = XLImage(BytesIO(png((0, 0, 200))))
    misplaced.anchor = "C2"
    sheet.add_image(misplaced)

    buffer = BytesIO()
    workbook.save(buffer)
    parsed = parse_workbook(buffer.getvalue(), {101, 102})

    assert [row.execution_id for row in parsed.rows if row.evidence] == [101]
    assert len(parsed.orphans) == 1
    assert parsed.orphans[0].source_col == schema.COL_CASE_TEXT


def test_evidence_spanning_two_blocks_flags_both():
    data = build_workbook(sample_rows(3))
    workbook = load_workbook(BytesIO(data))
    sheet = workbook[schema.SHEET_TITLE]

    wide = XLImage(BytesIO(png()))
    wide.anchor = TwoCellAnchor(
        _from=AnchorMarker(col=6, row=1), to=AnchorMarker(col=7, row=9)
    )
    sheet.add_image(wide)

    buffer = BytesIO()
    workbook.save(buffer)
    parsed = parse_workbook(buffer.getvalue(), {101, 102, 103})

    assert [row.execution_id for row in parsed.rows if "overlapping" in row.flags] == [
        101,
        102,
        103,
    ]


def test_tall_reference_fits_the_row_cap():
    tall = ExportRow(
        execution_id=301,
        case_id=401,
        summary="Tall",
        steps_text="one step",
        current_status="IDLE",
        references=[("tall.png", png(size=(200, 3000)))],
    )
    data = build_workbook([tall])
    with zipfile.ZipFile(BytesIO(data)) as archive:
        drawing = archive.read("xl/drawings/drawing1.xml").decode()
    heights = [int(cy) / 9525 for cy in re.findall(r'<ext cx="\d+" cy="(\d+)"', drawing)]
    widths = [int(cx) / 9525 for cx in re.findall(r'<ext cx="(\d+)" cy="\d+"', drawing)]
    assert heights and max(heights) <= schema.REF_GALLERY_MAX_HEIGHT_PX
    assert max(widths) <= schema.REF_GALLERY_WIDTH_PX


def test_escaped_html_and_image_anchors_become_readable_text():
    raw = (
        "Step 1 — select validity<br>"
        '&lt;a href="/uploads/attachments/testcases_testcase/56/03-validity.jpg"&gt;'
        '&lt;img src="/uploads/attachments/testcases_testcase/56/03-validity.jpg"&gt;'
        "&lt;/a&gt;"
    )
    text = strip_html(raw)
    assert text.startswith("Step 1 — select validity")
    assert "<a" not in text and "&lt;" not in text
    assert "[screenshot: 03-validity.jpg]" in text


def test_duplicate_screenshot_line_is_dropped():
    rows = [
        ExportRow(1, 2, "Case", "Reference screenshot: a.jpg\n[screenshot: a.jpg]", "IDLE")
    ]
    sheet = load_workbook(BytesIO(build_workbook(rows)))[schema.SHEET_TITLE]
    assert sheet["C3"].value == "Reference screenshot: a.jpg"
    assert sheet["C4"].value is None


def test_wrong_header_rejected():
    data = build_workbook(sample_rows())
    workbook = load_workbook(BytesIO(data))
    workbook[schema.SHEET_TITLE]["A1"] = "ID"
    buffer = BytesIO()
    workbook.save(buffer)

    with pytest.raises(SchemaError):
        parse_workbook(buffer.getvalue(), {101})


def test_unknown_execution_blocks_row():
    data = build_workbook(sample_rows())
    parsed = parse_workbook(data, {101})
    unknown = parsed.rows[1]
    assert "unknown execution" in unknown.flags
    assert unknown.include is False
