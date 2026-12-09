"""The one Excel column contract. Exporter, importer and UI all read this."""

SHEET_TITLE = "Test Run"
SHEET_REFERENCES = "References"
HEADER_ROW = 1
FIRST_DATA_ROW = 2

# 1-based Excel columns
COL_EXEC_ID = 1
COL_CASE_ID = 2
COL_CASE_TEXT = 3
COL_REF_IMAGE = 4
COL_STATUS = 5
COL_NOTES = 6
COL_EVIDENCE = 7

HEADERS = (
    "Execution_ID",
    "Case_ID",
    "Test Case & Steps",
    "Reference Image",
    "Status",
    "Client Notes / Issue",
    "Evidence Screenshot",
)

# openpyxl image anchors are 0-based
REF_ANCHOR_COL = COL_REF_IMAGE - 1
EVIDENCE_ANCHOR_COL = COL_EVIDENCE - 1

STATUSES = ("PASSED", "FAILED", "BLOCKED")

COLUMN_WIDTHS = {
    COL_EXEC_ID: 12,
    COL_CASE_ID: 12,
    COL_CASE_TEXT: 70,
    COL_REF_IMAGE: 26,
    COL_STATUS: 14,
    COL_NOTES: 45,
    COL_EVIDENCE: 26,
}

ROW_HEIGHT_PT = 120
HEADER_HEIGHT_PT = 30
REF_GALLERY_MAX_PX = 900  # stored image size on the References sheet
REF_GALLERY_WIDTH_PX = 400  # display width on screen
REF_GALLERY_MAX_HEIGHT_PX = 520  # 390 pt, under Excel's 409 pt row cap
REF_GALLERY_QUALITY = 82  # JPEG quality; PNG made the file 21 MB
LINE_HEIGHT_PT = 15
MAX_ROW_HEIGHT_PT = 409  # Excel's hard limit
BAND_COLOR = "F2F2F2"  # every other case block
BLOCK_BORDER_STYLE = "medium"
BLOCK_BORDER_COLOR = "9E9E9E"  # the block outline a non-technical reader follows
PROTECTION_PASSWORD = "qa-export"  # deterrence only, not a secret

MAX_EVIDENCE_BYTES = 5 * 1024 * 1024
IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".tif", ".tiff")
