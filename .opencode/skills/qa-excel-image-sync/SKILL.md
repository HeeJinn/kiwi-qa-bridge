---
name: qa-excel-image-sync
description: Locked Excel workbook contract for the Kiwi⇄Excel bridge — columns, protection, dropdowns, Pillow resizing, openpyxl anchor-to-row mapping, evidence-only filtering, and the mandatory QA staging gate. Load for any change to services/excel_engine.py, services/schema.py, export, import, or the Staging screen.
---

# QA Excel image sync

The workbook is a contract with a non-technical client. Its shape mirrors the
client's own test-script manual (`LS Manual` / `DSP Manual` in the eVA workbook):
one row per step, navy header, yellow client columns. Change it only with the
user, and only by updating `services/schema.py` first, then `docs/PLAN.md §4`.

## Columns (locked)

| Col | Field | Access |
|---|---|---|
| A | Execution_ID | hidden, locked; first row of each block only |
| B | Case_ID | hidden, locked; first row of each block only |
| C | Manual ID | locked; repeated on every step row |
| D | Group | locked; first row of the block only |
| E | Test | locked; first row only, bold |
| F | Source | locked; first row only |
| G | Goal | locked; first row only |
| H | Step | locked; number on every row |
| I | Who (desk) | locked; every row |
| J | Username (sign-in e-mail) | locked; every row |
| K | Do this | locked; every row |
| L | Expected result | locked; every row |
| M | Reference screenshot | locked; filename + internal link to the gallery |
| N | Result | editable dropdown `Pass,Fail,Blocked,Not applicable` |
| O | What happened (if not Pass) | editable |
| P | Your screenshot | editable; client pastes here |

- Banner: row 1 title, row 2 instruction blurb merged `A2:P2`, row 3 spacer,
  header row 4 (navy `1F3864`, white bold 10), data from row 5. Frozen `F5`,
  zoom 90. Sheet `Test Run`.
- One execution = one block of **one row per step**. Case context (C–G) on the
  first row; C repeats on every row.
- Current Kiwi cases are BDD scripts: `Goal:`, `Who:`, `Status:` and
  `Group: … Source: x.feature` become G, I, (dropped) and D/F; every
  `Given/When/Then/And` bullet is its own row (Given/When → K, Then → L).
- Legacy manuals parse too: a step starts at `Step N — who`; `Do this`,
  `Expected result` and `Reference screenshot:` fill K/L/M. A `Sign-in:` line
  fills J and leaves K. Unlabelled text stays in K.
- Every cell C:P has a thin rule, and alternate tests are filled `F2F2F2` on
  C:M (never on the yellow N:P), so each block reads as one band. No merges.
- Row heights are unset; Excel auto-fits wrapped text and caps at 409 pt.
- Reference screenshots are **not** on the main sheet: they live on the
  `References` sheet (JPEG ≤ 900 px stored, 400×520 px displayed) and M links to
  the block.
- Editable = N, O, P only. Result blank means "no change", never `PASSED`.
- Per-case status synced to Kiwi = worst step result:
  `FAILED` > `BLOCKED` > `PASSED` > `WAIVED` (`Not applicable`).

## openpyxl specifics that silently break files

- **Dropdown flag is inverted.** OOXML `showDropDown=True` *hides* the arrow.
  Leave it `False`/unset.
- **Anchors are 0-based.** Column P is `col == 15`, row 5 is `row == 4`. Convert
  once in `schema.py`; never re-derive elsewhere.
- **Never save a workbook opened with `data_only=True`.** It drops anchors,
  validations and style. Parse only.
- **Loaded images:** get bytes with `img._data()`, sniff format with Pillow.
  `img.ref` is a PIL image only for images we created in this process.
- **Anchors:** `img.anchor` after load is `OneCellAnchor` or `TwoCellAnchor`;
  both expose `_from.row` / `_from.col`. A string anchor (`"P5"`) exists only
  before save.
- **Protection is deterrence, not security.** Password `qa-export` is documented
  and not a secret. Clients can unprotect; parsing must tolerate that.
- **Pillow is required**: gallery images are re-encoded as JPEG (quality 82,
  ≤ 900 px) because PNG at readable size made a 21 MB workbook.
- **"Place in Cell" images (Excel 365)** have no floating anchor. Compare
  `xl/media/*` count with the anchors found on all sheets; warn, don't invent a
  mapping.

## Export invariants

1. One block per execution, ascending `Execution_ID`, ids always visible to code
   (columns A/B, first row of the block) and hidden from the client.
2. Column M holds the step's screenshot name plus an internal link to the case's
   gallery block; images are never anchored on the main sheet.
3. Column P is written **empty** — a clean paste target.
4. No reference image attached → M keeps the name from the case text, or is
   blank on the first row when the text names none; never a placeholder image.
5. Header row, columns, result list and colours come from `schema.py`, not from
   literals.
6. The workbook is produced in memory; the exporter returns `bytes`.
7. Export never calls a write RPC.

## Import invariants

1. Reject the file if row 4 (A:P) isn't exactly the header tuple.
2. A row with an execution id opens a block; the rows below it belong to that
   block until the next id row. A row with no id and no Manual ID ends the data.
3. Evidence = images whose anchor column is **15** (P) and whose start row falls
   inside a block. Result/notes are read per step row.
4. Anything else (other columns, header row, below the last row) → orphan, shown
   for manual reassignment. Never guess.
5. An image whose span crosses a block boundary → `overlapping` flag on each
   block it touches.
6. A `Fail` row with a blank `What happened` → flag, unchecked by default (QA
   decides).
7. Unknown execution id, orphan or overlapping = blocking: not syncable until QA
   reassigns/unchecks.
8. Notes joined as `Step N: <text>` so the Kiwi comment names the step.
9. Parsing performs zero network writes. This is tested, not trusted.
10. No file is written to disk and no parse result outlives the session.

## QA staging gate (non-negotiable)

- Upload shows a diff (`st.data_editor`), never a sync.
- Every syncable row must be explicitly checked after review.
- Status and notes are QA-editable; evidence is reassignable within the run.
- Image preview is side-by-side reference vs. evidence per row (`st.dialog`).
- The sync report states per row what was written and in which attachment mode.

## Manual check before shipping a schema change

1. Generate a workbook with a run that has 3+ cases, at least one reference
   image and one case without.
2. Open in the company Excel version: no repair prompt, dropdown works,
   C–M can't be edited, N/O/P can, the M link opens the right gallery block, and
   each screenshot is fully visible (not clipped by the 409 pt row cap).
3. Paste 2 screenshots into one P cell and 1 into another; re-import; confirm the
   counts and that no gallery image appears as evidence.
4. Paste one screenshot into K by accident; confirm the orphan flag in staging.
