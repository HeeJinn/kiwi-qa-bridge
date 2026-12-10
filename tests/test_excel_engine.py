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
    "**Failure — refused at filing** — Disposal\n\n"
    "**Before you start:** start on the QA copy\n\n"
    "**Automated twin:** e2e disposal.spec.ts\n\n"
    "**Recording the result:** mark it Passed only if every step matched\n\n"
    "#### Step 1 — Ana Cruz (Finance Manager)\n\n"
    "**Do this**\n\nSign in as Ana.\n\n"
    "**Expected result**\n\nMy LOAs opens.\n\n"
    "**Reference screenshot:** `01-sign-in.jpg`\n\n"
    "[screenshot: 01-sign-in.jpg]\n\n"
    "#### Step 2 — UAT · Cashier\n\n"
    "Sign-in: on a QA copy `cashier@qa.test` · on the sandbox "
    "`bu2+cashier@example.com`\n\n"
    "**Do this**\n\nPress the bell.\n\n"
    "**Expected result**\n\nThe notice opens.\n\n"
    "**Reference screenshot:** `02-bell.jpg`"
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


def saved(rows: list[ExportRow]) -> bytes:
    return build_workbook(rows)


def edited(data: bytes, **cells: str) -> bytes:
    workbook = load_workbook(BytesIO(data))
    sheet = workbook[schema.SHEET_TITLE]
    for coordinate, value in cells.items():
        sheet[coordinate] = value
    buffer = BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def test_headers_protection_and_dropdown():
    sheet = load_workbook(BytesIO(saved(sample_rows())))[schema.SHEET_TITLE]

    header = tuple(
        sheet.cell(row=schema.HEADER_ROW, column=col).value
        for col in range(1, len(schema.HEADERS) + 1)
    )
    assert header == schema.HEADERS
    assert sheet.protection.sheet is True
    assert sheet.column_dimensions["A"].hidden is True
    assert sheet.column_dimensions["B"].hidden is True
    assert sheet["N5"].protection.locked is False
    assert sheet["O5"].protection.locked is False
    assert sheet["P5"].protection.locked is False
    assert sheet["K5"].protection.locked is True

    validations = sheet.data_validations.dataValidation
    assert len(validations) == 1
    assert "Pass" in validations[0].formula1
    assert "N5:N6" in validations[0].sqref


def test_banner_matches_the_client_manual():
    sheet = load_workbook(BytesIO(saved(sample_rows())))[schema.SHEET_TITLE]
    assert sheet["C1"].value == schema.TITLE_TEXT
    assert sheet["A2"].value == schema.BLURB_TEXT
    assert f"A{schema.BLURB_ROW}:P{schema.BLURB_ROW}" in {
        str(cells) for cells in sheet.merged_cells.ranges
    }


def test_one_row_per_step_in_readable_columns():
    sheet = load_workbook(BytesIO(saved(sample_rows())))[schema.SHEET_TITLE]

    assert sheet["C5"].value == "CASE 201"
    assert sheet["D5"].value == "Failure — refused at filing — Disposal"
    assert sheet["E5"].value == "Case 0"
    assert sheet["F5"].value == "e2e disposal.spec.ts"
    assert sheet["G5"].value == "start on the QA copy"
    assert sheet["H5"].value == "1"
    assert sheet["I5"].value == "Ana Cruz (Finance Manager)"
    assert sheet["K5"].value == "Sign in as Ana."
    assert sheet["L5"].value == "My LOAs opens."
    assert sheet["M5"].value == "01-sign-in.jpg"

    assert sheet["H6"].value == "2"
    assert sheet["I6"].value == "UAT · Cashier"
    assert sheet["J6"].value.startswith("on a QA copy cashier@qa.test")
    assert sheet["K6"].value == "Press the bell."

    assert sheet["A5"].value == 101
    assert sheet["A6"].value is None  # continuation rows carry no ids
    assert sheet["B5"].value == 201
    assert sheet["A7"].value == 102
    assert sheet["C6"].value == "CASE 201"  # manual id repeats on every step
    assert sheet["D6"].value is None  # case context only on the first row


def test_cells_are_ruled_and_client_columns_are_yellow():
    sheet = load_workbook(BytesIO(saved(sample_rows())))[schema.SHEET_TITLE]
    assert sheet["K5"].border.left.style == "thin"
    assert sheet["P5"].border.right.style == "thin"
    assert sheet["K6"].border.top.style == "thin"
    assert sheet["C5"].fill.fgColor.rgb in (None, "00000000")  # first test unshaded
    assert sheet["C7"].fill.fgColor.rgb == "00" + schema.BAND_COLOR
    assert sheet["M8"].fill.fgColor.rgb == "00" + schema.BAND_COLOR
    assert sheet["N7"].fill.fgColor.rgb == "00" + schema.INPUT_FILL  # yellow wins
    assert sheet["N5"].fill.fgColor.rgb == "00" + schema.INPUT_FILL
    assert sheet["P6"].fill.fgColor.rgb == "00" + schema.INPUT_FILL
    header = sheet.cell(row=schema.HEADER_ROW, column=schema.COL_ACTION)
    assert header.fill.fgColor.rgb == "00" + schema.HEADER_FILL
    assert header.font.color.rgb == "00" + schema.HEADER_FONT_COLOR


def test_markdown_markers_are_stripped():
    sheet = load_workbook(BytesIO(saved(sample_rows(1))))[schema.SHEET_TITLE]
    text = " ".join(
        str(sheet.cell(row=row, column=col).value)
        for row in range(schema.FIRST_DATA_ROW, 7)
        for col in (schema.COL_KIND, schema.COL_TEST, schema.COL_BEFORE, schema.COL_ACTION)
    )
    assert "**" not in text and "`" not in text
    assert "Failure — refused at filing — Disposal" in text
    assert "Recording the result" not in text  # generic advice lives in the banner


def test_reference_link_points_at_the_gallery_sheet():
    workbook = load_workbook(BytesIO(saved(sample_rows())))
    sheet = workbook[schema.SHEET_TITLE]
    gallery = workbook[schema.SHEET_REFERENCES]

    assert sheet["M5"].value == "01-sign-in.jpg"
    assert sheet["M5"].hyperlink.location.startswith(f"{schema.SHEET_REFERENCES}!A")
    assert "Execution 101" in gallery["A2"].value
    assert gallery["A3"].value == "shot-1.png"
    assert len(gallery._images) == 1
    assert gallery._images[0].anchor._from.col == 1  # column B
    assert sheet["M7"].value == "01-sign-in.jpg"  # named in the text
    assert sheet["M7"].hyperlink is None  # but the second case has no reference images


def test_gallery_sheet_does_not_trigger_the_paste_warning():
    parsed = parse_workbook(saved(sample_rows()), {101, 102})
    assert parsed.warnings == []


def test_gallery_images_are_never_parsed_as_evidence():
    parsed = parse_workbook(saved(sample_rows()), {101, 102})
    assert all(not row.evidence for row in parsed.rows)
    assert parsed.orphans == []


def test_per_step_results_roll_up_to_one_case_status():
    data = edited(saved(sample_rows()), N5="Pass", N6="Fail", O6="button stays grey")
    first = parse_workbook(data, {101, 102}).rows[0]

    assert first.execution_id == 101
    assert first.client_status == "FAILED"
    assert first.notes == "Step 2: button stays grey"
    assert "FAILED without notes" not in first.flags
    assert first.include is True


def test_all_pass_is_passed_and_not_applicable_is_waived():
    data = edited(saved(sample_rows()), N5="Pass", N6="Not applicable")
    parsed = parse_workbook(data, {101, 102})
    assert parsed.rows[0].client_status == "PASSED"

    data = edited(saved(sample_rows()), N5="Not applicable", N6="Not applicable")
    parsed = parse_workbook(data, {101, 102})
    assert parsed.rows[0].client_status == "WAIVED"


def test_blocked_is_weaker_than_failed():
    data = edited(saved(sample_rows()), N5="Blocked", N6="Fail", O6="no data")
    first = parse_workbook(data, {101, 102}).rows[0]
    assert first.client_status == "FAILED"


def test_failed_without_notes_is_flagged():
    data = edited(saved(sample_rows()), N6="Fail")
    parsed = parse_workbook(data, {101, 102})
    assert "FAILED without notes" in parsed.rows[0].flags
    assert parsed.rows[0].include is True  # non-blocking: QA decides


def test_a_result_outside_the_dropdown_is_flagged():
    data = edited(saved(sample_rows()), N5="yes")
    parsed = parse_workbook(data, {101, 102})
    assert "invalid status" in parsed.rows[0].flags
    assert parsed.rows[0].include is False


def test_evidence_only_from_column_p_and_orphans_elsewhere():
    data = saved(sample_rows())
    workbook = load_workbook(BytesIO(data))
    sheet = workbook[schema.SHEET_TITLE]

    good = XLImage(BytesIO(png((0, 120, 0))))
    good.anchor = "P6"  # a step row inside the first block
    sheet.add_image(good)

    misplaced = XLImage(BytesIO(png((0, 0, 200))))
    misplaced.anchor = "K6"
    sheet.add_image(misplaced)

    buffer = BytesIO()
    workbook.save(buffer)
    parsed = parse_workbook(buffer.getvalue(), {101, 102})

    assert [row.execution_id for row in parsed.rows if row.evidence] == [101]
    assert len(parsed.orphans) == 1
    assert parsed.orphans[0].source_col == schema.COL_ACTION


def test_evidence_spanning_two_blocks_flags_both():
    data = saved(sample_rows(3))
    workbook = load_workbook(BytesIO(data))
    sheet = workbook[schema.SHEET_TITLE]

    wide = XLImage(BytesIO(png()))
    wide.anchor = TwoCellAnchor(
        _from=AnchorMarker(col=schema.EVIDENCE_ANCHOR_COL, row=4),
        to=AnchorMarker(col=schema.EVIDENCE_ANCHOR_COL + 1, row=9),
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
    data = saved([tall])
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


def test_reference_named_in_the_text_is_not_repeated():
    sheet = load_workbook(BytesIO(saved(sample_rows(1))))[schema.SHEET_TITLE]
    assert sheet["M5"].value == "01-sign-in.jpg"
    values = [str(cell.value) for row in sheet.iter_rows() for cell in row if cell.value]
    assert not any("[screenshot:" in value for value in values)


BDD = (
    "**Goal:** An export enterprise selling locally for the first time can file.\n\n"
    "**Who:** Enterprise user (RBE-A), CEZ\n\n"
    "**Status:** Ready · **Critical case**\n\n"
    "- **Given** RBE-A is signed in and has never held a Local Sales LOA\n"
    "- **When** it chooses Apply, then Local Sales, then New\n"
    "- **And** it fills in the form and attaches every document\n"
    '- **Then** eLOA names the variant "Without prior local sales"\n'
    "- **And** the application status reads \"Received\"\n\n"
    "**Recording the result:** Passed if every Then and And line matches.\n\n"
    "Group: Filing. Source: `docs/bdd/features/01-local-sales.feature`."
)


def bdd_row() -> ExportRow:
    return ExportRow(
        execution_id=125,
        case_id=1,
        summary="UAT-LS-01 · New application, export enterprise without prior local sales",
        steps_text=BDD,
        current_status="IDLE",
    )


def test_bdd_script_becomes_one_row_per_gherkin_line():
    sheet = load_workbook(BytesIO(saved([bdd_row()])))[schema.SHEET_TITLE]

    assert sheet["C5"].value == "UAT-LS-01"
    assert sheet["D5"].value == "Filing"
    assert sheet["E5"].value == "New application, export enterprise without prior local sales"
    assert sheet["F5"].value == "docs/bdd/features/01-local-sales.feature"
    assert sheet["G5"].value == "An export enterprise selling locally for the first time can file."

    assert [sheet.cell(row=row, column=schema.COL_STEP).value for row in range(5, 10)] == [
        "1",
        "2",
        "3",
        "4",
        "5",
    ]
    assert sheet["I5"].value == "Enterprise user (RBE-A), CEZ"  # Who repeats on every row
    assert sheet["K5"].value == "Given RBE-A is signed in and has never held a Local Sales LOA"
    assert sheet["K7"].value == "And it fills in the form and attaches every document"
    assert sheet["L5"].value is None  # a Given line is not a result
    assert sheet["L8"].value == 'Then eLOA names the variant "Without prior local sales"'
    assert sheet["L9"].value == 'And the application status reads "Received"'

    values = " ".join(str(cell.value) for row in sheet.iter_rows() for cell in row if cell.value)
    assert "Recording the result" not in values
    assert "Status:" not in values


def test_bdd_verdict_uses_every_row():
    data = saved([bdd_row()])
    workbook = load_workbook(BytesIO(data))
    sheet = workbook[schema.SHEET_TITLE]
    sheet["N8"] = "Pass"
    sheet["N9"] = "Fail"
    sheet["O9"] = "status still reads Draft"
    buffer = BytesIO()
    workbook.save(buffer)

    first = parse_workbook(buffer.getvalue(), {125}).rows[0]
    assert first.client_status == "FAILED"
    assert first.notes == "Step 5: status still reads Draft"


def test_kind_drops_a_repeated_title():
    rows = [
        ExportRow(
            1, 2, "DSP-E02 · Disposal: a re-export", "**Failure** — Disposal: a re-export", "IDLE"
        )
    ]
    sheet = load_workbook(BytesIO(saved(rows)))[schema.SHEET_TITLE]
    assert sheet["D5"].value == "Failure"

    rows = [
        ExportRow(
            1,
            2,
            "DSP-M12 · F5 · Disposal — the evaluator asks",
            "Variation — answered — F5 · Disposal — the evaluator asks",
            "IDLE",
        )
    ]
    sheet = load_workbook(BytesIO(saved(rows)))[schema.SHEET_TITLE]
    assert sheet["D5"].value == "Variation — answered"


def test_a_case_without_step_headings_still_exports():
    rows = [ExportRow(1, 2, "Case", "Just some text\nwith no steps.", "IDLE")]
    sheet = load_workbook(BytesIO(saved(rows)))[schema.SHEET_TITLE]
    assert sheet["K5"].value == "Just some text\nwith no steps."
    assert sheet["H5"].value is None


def test_wrong_header_rejected():
    data = saved(sample_rows())
    workbook = load_workbook(BytesIO(data))
    workbook[schema.SHEET_TITLE].cell(
        row=schema.HEADER_ROW, column=1
    ).value = "ID"
    buffer = BytesIO()
    workbook.save(buffer)

    with pytest.raises(SchemaError):
        parse_workbook(buffer.getvalue(), {101})


def test_unknown_execution_blocks_row():
    parsed = parse_workbook(saved(sample_rows()), {101})
    unknown = parsed.rows[1]
    assert "unknown execution" in unknown.flags
    assert unknown.include is False
