"""The one Excel column contract. Exporter, importer and UI all read this."""

SHEET_TITLE = "Test Run"
SHEET_REFERENCES = "References"

TITLE_ROW = 1
BLURB_ROW = 2
HEADER_ROW = 4  # rows 1-2 are the banner, row 3 is a spacer (as in the client manual)
FIRST_DATA_ROW = 5

# 1-based Excel columns
COL_EXEC_ID = 1  # hidden
COL_CASE_ID = 2  # hidden
COL_MANUAL_ID = 3
COL_KIND = 4
COL_TEST = 5
COL_AUTOMATED = 6
COL_BEFORE = 7
COL_STEP = 8
COL_WHO = 9
COL_USERNAME = 10
COL_ACTION = 11
COL_EXPECTED = 12
COL_REFERENCE = 13
COL_RESULT = 14  # client input
COL_NOTES = 15  # client input
COL_EVIDENCE = 16  # client input

HEADERS = (
    "Execution_ID",
    "Case_ID",
    "Manual ID",
    "Group",
    "Test",
    "Source",
    "Goal",
    "Step",
    "Who",
    "Username (sign-in e-mail)",
    "Do this",
    "Expected result",
    "Reference screenshot",
    "Result",
    "What happened (if not Pass)",
    "Your screenshot",
)

# openpyxl image anchors are 0-based
EVIDENCE_ANCHOR_COL = COL_EVIDENCE - 1

# What the client picks in Result, and the Kiwi status each one syncs as.
RESULT_VALUES = ("Pass", "Fail", "Blocked", "Not applicable")
RESULT_TO_STATUS = {
    "pass": "PASSED",
    "fail": "FAILED",
    "blocked": "BLOCKED",
    "not applicable": "WAIVED",
}
STATUSES = ("PASSED", "FAILED", "BLOCKED", "WAIVED")

COLUMN_WIDTHS = {
    COL_EXEC_ID: 12,
    COL_CASE_ID: 12,
    COL_MANUAL_ID: 10,
    COL_KIND: 16,
    COL_TEST: 34,
    COL_AUTOMATED: 34,
    COL_BEFORE: 36,
    COL_STEP: 6,
    COL_WHO: 26,
    COL_USERNAME: 34,
    COL_ACTION: 62,
    COL_EXPECTED: 52,
    COL_REFERENCE: 22,
    COL_RESULT: 13,
    COL_NOTES: 30,
    COL_EVIDENCE: 18,
}

TITLE_TEXT = "Test scripts — one row per line, in the order the test case lists them"
BLURB_TEXT = (
    "Work down the rows: do what 'Do this' says, compare the screen with "
    "'Expected result', and pick a Result. Passed only if every row matches. Failed "
    "if any row does not: say what you expected and what you saw, with the "
    "application number and a screenshot. Blocked if an earlier problem stopped you. "
    "The yellow cells are yours; everything else is locked. Paste your screenshot "
    "into 'Your screenshot' on the row it proves."
)

HEADER_HEIGHT_PT = 32
TITLE_HEIGHT_PT = 32
BLURB_HEIGHT_PT = 58
HEADER_FILL = "1F3864"  # navy, as in the client's manual
HEADER_FONT_COLOR = "FFFFFF"
INPUT_FILL = "FFF9C4"  # yellow: the client fills these
LINK_COLOR = "0563C1"
RULE_COLOR = "BFBFBF"
BAND_COLOR = "F2F2F2"  # every other test block, columns C:M only
RESULT_FILLS = {
    "Pass": "C6EFCE",
    "Fail": "FFC7CE",
    "Blocked": "FFE699",
    "Not applicable": "E7E6E6",
}

REF_GALLERY_MAX_PX = 900  # stored image size on the References sheet
REF_GALLERY_WIDTH_PX = 400  # display width on screen
REF_GALLERY_MAX_HEIGHT_PX = 520  # 390 pt, under Excel's 409 pt row cap
REF_GALLERY_QUALITY = 82  # JPEG quality; PNG made the file 21 MB
MAX_ROW_HEIGHT_PT = 409  # Excel's hard limit
PROTECTION_PASSWORD = "qa-export"  # deterrence only, not a secret

MAX_EVIDENCE_BYTES = 5 * 1024 * 1024
IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".tif", ".tiff")
