from io import BytesIO

import pytest
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from PIL import Image as PILImage

from services import schema
from services.excel_engine import ExportRow, SchemaError, build_workbook, parse_workbook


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
            steps_text="1. open the page\n2. press the button",
            current_status="IDLE",
            reference_png=png() if index == 0 else None,
        )
        for index in range(count)
    ]


def test_headers_protection_and_dropdown():
    workbook = load_workbook(BytesIO(build_workbook(sample_rows())))
    sheet = workbook.active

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


def test_reference_image_is_anchored_in_column_d_and_never_evidence():
    data = build_workbook(sample_rows())
    sheet = load_workbook(BytesIO(data)).active
    assert len(sheet._images) == 1
    assert sheet._images[0].anchor._from.col == schema.REF_ANCHOR_COL

    parsed = parse_workbook(data, {101, 102})
    assert all(not row.evidence for row in parsed.rows)
    assert parsed.orphans == []


def test_roundtrip_status_and_notes():
    data = build_workbook(sample_rows())
    workbook = load_workbook(BytesIO(data))
    sheet = workbook.active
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


def test_failed_without_notes_is_flagged():
    data = build_workbook(sample_rows())
    workbook = load_workbook(BytesIO(data))
    workbook.active["E2"] = "FAILED"
    buffer = BytesIO()
    workbook.save(buffer)

    parsed = parse_workbook(buffer.getvalue(), {101, 102})
    assert "FAILED without notes" in parsed.rows[0].flags
    assert parsed.rows[0].include is True  # non-blocking: QA decides


def test_evidence_only_from_column_g_and_orphans_elsewhere():
    data = build_workbook(sample_rows())
    workbook = load_workbook(BytesIO(data))
    sheet = workbook.active

    good = XLImage(BytesIO(png((0, 120, 0))))
    good.anchor = "G3"
    sheet.add_image(good)

    misplaced = XLImage(BytesIO(png((0, 0, 200))))
    misplaced.anchor = "C2"
    sheet.add_image(misplaced)

    buffer = BytesIO()
    workbook.save(buffer)
    parsed = parse_workbook(buffer.getvalue(), {101, 102})

    assert [row.execution_id for row in parsed.rows if row.evidence] == [102]
    assert len(parsed.orphans) == 1
    assert parsed.orphans[0].source_col == schema.COL_CASE_TEXT


def test_overlapping_evidence_is_flagged():
    data = build_workbook(sample_rows(3))
    workbook = load_workbook(BytesIO(data))
    sheet = workbook.active

    wide = XLImage(BytesIO(png()))
    wide.anchor = TwoCellAnchor(
        _from=AnchorMarker(col=6, row=1), to=AnchorMarker(col=7, row=3)
    )
    sheet.add_image(wide)
    extra = XLImage(BytesIO(png()))
    extra.anchor = "G4"
    sheet.add_image(extra)

    buffer = BytesIO()
    workbook.save(buffer)
    parsed = parse_workbook(buffer.getvalue(), {101, 102, 103})

    flagged = [row.execution_id for row in parsed.rows if "overlapping" in row.flags]
    assert flagged == [101, 103]


def test_wrong_header_rejected():
    data = build_workbook(sample_rows())
    workbook = load_workbook(BytesIO(data))
    workbook.active["A1"] = "ID"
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
