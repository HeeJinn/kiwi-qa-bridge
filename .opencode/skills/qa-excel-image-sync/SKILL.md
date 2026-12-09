---
name: qa-excel-image-sync
description: Locked Excel workbook contract for the Kiwi⇄Excel bridge — columns, protection, dropdowns, Pillow resizing, openpyxl anchor-to-row mapping, evidence-only filtering, and the mandatory QA staging gate. Load for any change to services/excel_engine.py, services/schema.py, export, import, or the Staging screen.
---

# QA Excel image sync

The workbook is a contract with a non-technical client. Change it only with the
user, and only by updating `services/schema.py` first, then `docs/PLAN.md §4`.

## Columns (locked)

| Col | Field | Access |
|---|---|---|
| A | Execution_ID | hidden, locked; first row of each block only |
| B | Case_ID | hidden, locked; first row of each block only |
| C | Test Case & Steps | locked, wrap, top-aligned, one cell per step |
| D | Reference Image | locked; `Open references (n)` internal link |
| E | Status | editable, merged down the block, dropdown PASSED/FAILED/BLOCKED |
| F | Client Notes / Issue | editable, merged down the block |
| G | Evidence Screenshot | editable, client pastes here |

- Header row 1, data from row 2, sheet `Test Run`. One execution = one block of
  rows; blocks alternate fill `F2F2F2` and are outlined (`medium`, `9E9E9E`).
- A block's first row is the case title; every following row is one **step** and
  its whole text lives in that single cell (heading, Do this, expected result,
  screenshot name). Steps start at a `Step N` paragraph.
- E and F are merged down the block so the client sees one Status and one Notes
  box per case. Evidence in G is never merged: one image per step row.
- Row height is computed from the wrapped line count (15 pt/line, min 20,
  max 409). Excel silently caps at 409 pt, so no cell can ever show a huge case.
- Reference screenshots are **not** on the main sheet: they live on the
  `References` sheet (JPEG ≤ 900 px stored, 400×520 px displayed) and D links to
  the block. D anchor scanning stays in the parser purely to ignore stray images.
- Editable = E, F, G only. (Kickoff prose said D–F; the table is authoritative.)
- Status blank means "no change", never "PASSED".

## openpyxl specifics that silently break files

- **Dropdown flag is inverted.** OOXML `showDropDown=True` *hides* the arrow.
  Leave it `False`/unset.
- **Anchors are 0-based.** Column G is `col == 6`, row 2 is `row == 1`. Convert
  once in `schema.py`; never re-derive elsewhere.
- **Never save a workbook opened with `data_only=True`.** It drops anchors,
  validations and style. Parse only.
- **Loaded images:** get bytes with `img._data()`, sniff format with Pillow.
  `img.ref` is a PIL image only for images we created in this process.
- **Anchors:** `img.anchor` after load is `OneCellAnchor` or `TwoCellAnchor`;
  both expose `_from.row` / `_from.col`. A string anchor (`"D2"`) exists only
  before save.
- **Protection is deterrence, not security.** Password `qa-export` is documented
  and not a secret. Clients can unprotect; parsing must tolerate that.
- **Pillow is required**: gallery images are re-encoded as JPEG (quality 82,
  ≤ 900 px) because PNG at readable size made a 21 MB workbook. Excel/`openpyxl`
  writes PNG/JPEG reliably, nothing else.
- **"Place in Cell" images (Excel 365)** have no floating anchor. Compare
  `xl/media/*` count with the anchors found; warn, don't invent a mapping.

## Export invariants

1. One block per execution, ascending `Execution_ID`, ids always visible to code
   (columns A/B, first row of the block) and hidden from the client.
2. Column D holds only the internal link to the case's gallery block; images are
   never anchored on the main sheet.
3. Column G is written **empty** — a clean paste target.
4. Reference image missing → "No reference image" text in D, never a placeholder
   that could be mistaken for evidence.
5. Header row and the status list come from `schema.py`, not from literals.
6. The workbook is produced in memory; the exporter returns `bytes`.
7. Export never calls a write RPC.

## Import invariants

1. Reject the file if `A1:G1` isn't exactly the header tuple.
2. A row with an execution id opens a block; the rows below it belong to that
   block until the next id row.
3. Evidence = images whose anchor column is **6** (G) and whose start row falls
   inside a block. Status/notes are read from the first row of the block that
   carries a value (E/F are merged, so normally the anchor row).
4. Column 3 (D) images are ours: ignore, never upload.
5. Anything else (columns C/F, header row, below the last row) → orphan, shown
   for manual reassignment. Never guess.
6. An image whose span crosses a block boundary → `overlapping` flag on each
   block it touches.
7. `FAILED` with blank notes → flag, unchecked by default (QA decides).
8. Unknown execution id, orphan or overlapping = blocking: not syncable until QA
   reassigns/unchecks.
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
2. Open in the company Excel version: no repair prompt, dropdown works, C/D can't
   be edited, E/F/G can, the D link opens the right gallery block, and each
   screenshot is fully visible (not clipped by the 409 pt row cap).
3. Paste 2 screenshots into one G cell and 1 into another; re-import; confirm the
   counts and that no D image appears as evidence.
4. Paste one screenshot into C by accident; confirm the orphan flag in staging.
