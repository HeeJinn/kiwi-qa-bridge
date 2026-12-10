"""Streamlit UI only. All Kiwi/Excel logic lives in services/."""

from __future__ import annotations

import contextlib
import re

import pandas as pd
import streamlit as st

from services import schema
from services.excel_engine import (
    ParseResult,
    SchemaError,
    build_workbook,
    parse_case,
    parse_workbook,
    strip_html,
)
from services.kiwi_client import KiwiError, KiwiSession

st.set_page_config(page_title="Kiwi ⇄ Excel QA bridge", page_icon="🧪", layout="wide")

# System type + component styling: the Apple feel the theme tokens can't reach.
st.markdown(
    """
    <style>
    :root {
      --ui-font: -apple-system, BlinkMacSystemFont, "SF Pro Text",
                 "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
      --ink: #1d1d1f;
      --muted: #6e6e73;
      --line: #e5e5ea;
      --field-line: #d2d2d7;
      --accent: #0071e3;
    }
    html, body, .stApp { font-family: var(--ui-font); -webkit-font-smoothing: antialiased; }
    .stApp p, .stApp button, .stApp input, .stApp textarea, .stApp label,
    .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5, .stApp h6,
    .stApp li, .stApp td, .stApp th { font-family: var(--ui-font); }
    .stApp h1, .stApp h2, .stApp h3 { letter-spacing: -0.022em; }

    /* A centered, readable column with room for the wide data screens. */
    [data-testid="stMainBlockContainer"] {
      max-width: 1120px;
      margin: 0 auto;
      padding: 2.75rem 2rem 4rem;
    }

    /* Sidebar as a quiet utility surface. */
    [data-testid="stSidebar"] { border-right: 1px solid var(--line); }
    [data-testid="stSidebar"] h1 { font-size: 1.2rem; margin-bottom: 0.15rem; }
    [data-testid="stCaptionContainer"],
    [data-testid="stCaptionContainer"] * { color: #5f5f66; }
    [data-testid="stCaptionContainer"] { opacity: 1; }

    /* Login form: drop Streamlit's box; the fields carry the card. */
    [data-testid="stForm"] { border: none; padding: 0; background: transparent; }

    /* Inputs */
    [data-testid="stTextInputRootElement"] {
      background: #fff;
      border: 1px solid var(--field-line);
      border-radius: 10px;
      transition: border-color .15s ease, box-shadow .15s ease;
    }
    [data-testid="stTextInputRootElement"]:focus-within {
      border-color: var(--accent);
      box-shadow: 0 0 0 3px rgba(0, 113, 227, .15);
    }
    [data-testid="stTextInputField"] { padding: 9px 12px; font-size: 15px; }
    [data-testid="stTextInputField"]::placeholder { color: #6e6e73; opacity: 1; }
    [data-testid="stWidgetLabel"] { font-size: 13px; font-weight: 500; color: var(--muted); }
    [data-testid="InputInstructions"] { display: none; }  /* overlapped the placeholder */

    /* Buttons */
    [data-testid="stBaseButton-primary"],
    [data-testid="stBaseButton-primaryFormSubmit"] {
      min-height: 42px;
      border-radius: 10px;
      font-weight: 500;
      box-shadow: 0 1px 2px rgba(0, 0, 0, .06);
    }
    [data-testid="stBaseButton-secondary"] {
      min-height: 40px;
      border-radius: 10px;
      border: 1px solid var(--field-line);
      background: #fff;
      font-weight: 500;
    }
    [data-testid^="stBaseButton-"]:active { transform: scale(.99); }

    /* Info callouts read as quiet cards, not blue slabs. */
    [data-testid="stAlertContainer"] { border-radius: 12px; padding: 12px 14px; }
    [data-testid="stAlertContainer"]:has([data-testid="stAlertContentInfo"]) {
      background: #fff;
      border: 1px solid var(--line);
    }

    /* Tabs, tables and panels */
    [data-baseweb="tab-list"] { gap: 0.25rem; border-bottom: 1px solid var(--line); }
    [data-baseweb="tab"] { font-weight: 500; }
    [data-testid="stDataFrame"] {
      border: 1px solid var(--line);
      border-radius: 12px;
      overflow: hidden;
    }
    [data-testid="stExpander"] {
      border: 1px solid var(--line);
      border-radius: 12px;
      overflow: hidden;
    }
    hr { border-color: var(--line); }
    </style>
    """,
    unsafe_allow_html=True,
)

DEFAULTS: dict = {
    "kiwi": None,
    "version": None,
    "run_id": None,
    "run": None,
    "executions": [],
    "export_rows": [],
    "export_bytes": None,
    "export_name": "run.xlsx",
    "export_warnings": [],
    "parse": None,
    "upload_id": None,
    "evidence": {},
    "orphans": [],
    "synced": set(),
    "report": [],
    "staging_edits": None,
}


def state(key):
    if key not in st.session_state:
        st.session_state[key] = DEFAULTS[key]
    return st.session_state[key]


def reset_workflow(keep_run: bool = False) -> None:
    for key in ("parse", "upload_id", "evidence", "orphans", "synced", "report", "staging_edits"):
        st.session_state[key] = DEFAULTS[key]
    if not keep_run:
        for key in (
            "run_id", "run", "executions", "export_rows", "export_bytes", "export_warnings",
        ):
            st.session_state[key] = DEFAULTS[key]


def slug(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9]+", "-", text).strip("-")[:40] or "run"


def refs_by_execution() -> dict[int, bytes]:
    rows = state("export_rows")
    return {row.execution_id: row.reference_png for row in rows if row.reference_png}


def current_status_by_execution() -> dict[int, str]:
    return {row["id"]: row.get("status__name", "") for row in state("executions")}


def case_preview(rows) -> pd.DataFrame:
    """What the client will get: one line per test, with its row and image counts."""
    preview = []
    for row in rows:
        case = parse_case(row.steps_text)
        manual_id, _, test = strip_html(row.summary).partition(" · ")
        preview.append(
            {
                "Execution": row.execution_id,
                "Manual ID": manual_id if test else f"CASE {row.case_id}",
                "Test": test or manual_id,
                "Group": case.kind,
                "Rows": max(1, len(case.steps)),
                "References": len(row.references),
            }
        )
    return pd.DataFrame(preview)


@st.dialog("Evidence check", width="large")
def preview_dialog(execution_id: int, reference: bytes | None, evidence: list) -> None:
    st.caption(f"Execution {execution_id} · Kiwi reference vs. client evidence")
    columns = st.columns(max(1, 1 + len(evidence)))
    with columns[0]:
        if reference:
            st.image(reference, caption="Kiwi reference image", use_container_width=True)
        else:
            st.info("No reference image in Kiwi for this case.")
    for column, image in zip(columns[1:], evidence):
        with column:
            st.image(
                image.data,
                caption=f"Client evidence · {image.size // 1024} KB",
                use_container_width=True,
            )


# ---------------------------------------------------------------- sidebar


with st.sidebar:
    st.title("Kiwi ⇄ Excel")
    st.caption("QA-controlled bridge. Kiwi stays the source of truth.")

    if state("kiwi") is None:
        with st.form("login"):
            url = st.text_input("Kiwi URL", placeholder="https://kiwi.company.internal")
            username = st.text_input("Username")
            password = st.text_input("Password", type="password")
            submitted = st.form_submit_button("Connect", type="primary", use_container_width=True)
        if submitted:
            if not (url and username and password):
                st.error("URL, username and password are required.")
            else:
                try:
                    kiwi = KiwiSession(url, username, password)
                    st.session_state["version"] = kiwi.version()
                    kiwi.pick_attachment_mode()
                    st.session_state["kiwi"] = kiwi
                    reset_workflow()
                    st.rerun()
                except KiwiError as exc:
                    st.error(str(exc))
    else:
        st.success(f"Connected · Kiwi {state('version')}")
        run = state("run")
        if run:
            st.markdown(f"**Run {state('run_id')}** — {run.get('summary', '')}")
            st.caption(f"{len(state('executions'))} executions")
        if st.button("Disconnect", use_container_width=True):
            reset_workflow()
            st.session_state["version"] = None
            st.session_state["kiwi"] = None
            st.rerun()

if state("kiwi") is None:
    # Landing reads best as one centered column, not a wide empty page.
    st.markdown(
        "<style>"
        "[data-testid='stMainBlockContainer']{max-width:700px;padding-top:4.5rem;}"
        "[data-testid='stMainBlockContainer'] h1{margin-bottom:.3rem;}"
        "[data-testid='stMainBlockContainer'] h2"
        "{font-size:1.05rem;letter-spacing:-0.01em;margin:.3rem 0 .55rem;}"
        "[data-testid='stMainBlockContainer'] [data-testid='stCaptionContainer']"
        "{font-size:1.05rem;line-height:1.5;}"
        "[data-testid='stMainBlockContainer'] [data-testid='stMarkdown'] p"
        "{line-height:1.75;}"
        "[data-testid='stMainBlockContainer'] [data-testid='stAlert']{margin-top:.6rem;}"
        "</style>",
        unsafe_allow_html=True,
    )
    st.title("Kiwi TCMS ⇄ Excel QA bridge")
    st.caption(
        "Send a test run to the client, then sync back only what you approve."
    )
    st.markdown("## How it works")
    st.markdown(
        "**Connect.** Sign in with your own Kiwi account in the sidebar.  \n"
        "**Export.** Build a workbook the client can fill in offline.  \n"
        "**Review.** Upload the returned file and check every row.  \n"
        "**Sync.** Write back only what you approve."
    )
    st.info("Uploading never writes to Kiwi. Nothing syncs until you approve it.")
    st.stop()

kiwi: KiwiSession = state("kiwi")
kiwi.pick_attachment_mode()

st.title("Kiwi TCMS ⇄ Excel QA bridge")

export_tab, staging_tab, sync_tab = st.tabs(
    ["Export", "QA staging", f"Sync ({len(state('synced'))})"]
)

# ---------------------------------------------------------------- export


with export_tab:
    st.markdown("### 1 · Load a test run")
    left, right = st.columns([2, 3])
    with left:
        run_input = st.number_input(
            "Test Run ID", min_value=1, step=1, value=int(state("run_id") or 1)
        )
        if st.button("Load run", type="primary", use_container_width=True):
            try:
                run = kiwi.run_info(int(run_input))
                executions = kiwi.executions(int(run_input))
            except KiwiError as exc:
                st.error(str(exc))
            else:
                reset_workflow()
                st.session_state.update(
                    run_id=int(run_input), run=run, executions=executions
                )
                st.rerun()

        if state("run"):
            run = state("run")
            st.caption(f"Test run {state('run_id')}")
            st.markdown(f"**{run.get('summary') or 'Untitled run'}**")

    with right:
        if state("executions"):
            frame = pd.DataFrame(
                [
                    {
                        "Execution": row["id"],
                        "Case": row["case"],
                        "Summary": strip_html(row.get("case__summary", "")),
                        "Current status": row.get("status__name", ""),
                    }
                    for row in state("executions")
                ]
            )
            st.dataframe(
                frame,
                hide_index=True,
                use_container_width=True,
                height=min(320, 40 + 35 * max(3, len(frame))),
            )
        else:
            st.info("Load a run to see its executions.")

    if state("run"):
        st.markdown("### 2 · Build and send the workbook")
        build_col, action_col = st.columns([2, 3])
        with build_col:
            build_type = "secondary" if state("export_bytes") else "primary"
            if st.button(
                "Rebuild workbook" if state("export_bytes") else "Build workbook",
                type=build_type,
                use_container_width=True,
            ):
                with st.spinner("Fetching cases and reference images…"):
                    try:
                        rows, warnings = kiwi.export_rows(int(state("run_id")))
                        st.session_state["export_rows"] = rows
                        st.session_state["export_bytes"] = build_workbook(rows)
                        st.session_state["export_name"] = (
                            f"Run{state('run_id')}_"
                            f"{slug(state('run').get('summary', ''))}_export.xlsx"
                        )
                        st.session_state["export_warnings"] = warnings
                    except KiwiError as exc:
                        st.error(str(exc))
                    except Exception as exc:
                        st.error(f"Could not build the workbook: {exc}")
                    else:
                        st.rerun()

        with action_col:
            if not state("export_bytes"):
                st.caption(
                    "Build the workbook, then send it to the client. Nothing is "
                    "written to Kiwi until QA approves the returned rows."
                )
            else:
                st.download_button(
                    "Download workbook",
                    data=state("export_bytes"),
                    file_name=state("export_name"),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                )
                for warning in state("export_warnings"):
                    st.warning(warning)

        if state("export_bytes"):
            preview = case_preview(state("export_rows"))
            metrics = st.columns(4)
            metrics[0].metric("Cases", len(preview))
            metrics[1].metric("Rows", int(preview["Rows"].sum()))
            metrics[2].metric("Reference images", int(preview["References"].sum()))
            metrics[3].metric("File size", f"{len(state('export_bytes')) // 1024} KB")

            with st.expander("What the client will see", expanded=True):
                st.dataframe(
                    preview,
                    hide_index=True,
                    use_container_width=True,
                    height=min(420, 40 + 35 * len(preview)),
                )
                st.caption(
                    "One row per step in the workbook. The client fills Result (N) and "
                    "What happened (O) and pastes screenshots into Your screenshot (P); "
                    "everything else is locked."
                )

# ---------------------------------------------------------------- staging


with staging_tab:
    if not state("executions"):
        st.info("Load a run and build the workbook first — staging needs the run's execution ids.")
        st.stop()

    uploaded = st.file_uploader("Returned client workbook", type=["xlsx"])
    if uploaded is not None:
        upload_id = f"{uploaded.name}:{uploaded.size}"
        if upload_id != state("upload_id"):
            try:
                parsed: ParseResult = parse_workbook(
                    uploaded.getvalue(), {row["id"] for row in state("executions")}
                )
            except SchemaError as exc:
                st.error(str(exc))
            else:
                evidence = {
                    row.execution_id: list(row.evidence)
                    for row in parsed.rows
                    if row.execution_id is not None
                }
                st.session_state.update(
                    parse=parsed,
                    upload_id=upload_id,
                    evidence=evidence,
                    orphans=list(parsed.orphans),
                    synced=set(),
                    report=[],
                    staging_edits=None,
                )
                st.rerun()

    parsed = state("parse")
    if parsed is None:
        st.info("Upload the workbook the client sent back. Parsing never writes to Kiwi.")
        st.stop()

    evidence = state("evidence")
    orphans = state("orphans")
    statuses = current_status_by_execution()

    flagged = sum(1 for row in parsed.rows if row.flags)
    metrics = st.columns(3)
    metrics[0].metric("Rows", len(parsed.rows))
    metrics[1].metric("Flagged", flagged)
    metrics[2].metric("Evidence images", sum(len(v) for v in evidence.values()))

    for warning in parsed.warnings:
        st.warning(warning)

    frame = pd.DataFrame(
        [
            {
                "Include": row.include,
                "Execution_ID": row.execution_id,
                "Case": row.case_id,
                "Current": statuses.get(row.execution_id, ""),
                "Status": row.client_status or "",
                "Client notes": row.notes,
                "Evidence": len(evidence.get(row.execution_id, [])),
                "Flags": "; ".join(row.flags),
            }
            for row in parsed.rows
        ]
    )
    edited = st.data_editor(
        frame,
        key="staging_editor",
        hide_index=True,
        use_container_width=True,
        height=min(560, 40 + 38 * max(3, len(frame))),
        disabled=["Execution_ID", "Case", "Current", "Evidence", "Flags"],
        column_config={
            "Include": st.column_config.CheckboxColumn("Include", width="small"),
            "Status": st.column_config.SelectboxColumn(
                "Status", options=["", *schema.STATUSES], width="small"
            ),
            "Client notes": st.column_config.TextColumn("Client notes", width="large"),
            "Flags": st.column_config.TextColumn("Flags", width="medium"),
        },
    )
    st.session_state["staging_edits"] = edited

    with st.expander(f"Move evidence images ({len(orphans)} unmatched)", expanded=bool(orphans)):
        if not orphans:
            st.caption("Every evidence image is mapped to a row.")
        valid_ids = list(statuses)
        for index, image in enumerate(list(orphans)):
            columns = st.columns([3, 3, 1])
            columns[0].caption(
                f"Row {image.source_row}, column {image.source_col} · {image.size // 1024} KB"
            )
            target = columns[1].selectbox(
                "Assign to execution",
                valid_ids,
                key=f"orphan_{index}_{image.source_row}_{image.source_col}",
                label_visibility="collapsed",
            )
            if columns[2].button("Move", key=f"move_{index}"):
                evidence.setdefault(int(target), []).append(image)
                st.session_state["orphans"] = [
                    other for other in orphans if other is not image
                ]
                st.rerun()

    with st.expander("Inspect evidence against the Kiwi reference"):
        candidates = [eid for eid, images in evidence.items() if images]
        if not candidates:
            st.caption("No mapped evidence images yet.")
        else:
            choice = st.selectbox(
                "Execution",
                candidates,
                format_func=lambda eid: f"Execution {eid} · {len(evidence[eid])} image(s)",
            )
            if st.button("Open preview"):
                preview_dialog(
                    int(choice),
                    refs_by_execution().get(int(choice)),
                    evidence[int(choice)],
                )

# ---------------------------------------------------------------- sync


with sync_tab:
    parsed = state("parse")
    if parsed is None:
        st.info("Upload and review a workbook before syncing.")
        st.stop()

    edits: pd.DataFrame | None = state("staging_edits")
    if edits is None:
        st.info("Open the QA staging tab once to load the review table.")
        st.stop()

    evidence = state("evidence")
    statuses = current_status_by_execution()
    selected = edits[edits["Include"].eq(True)]
    already = {int(eid) for eid in selected["Execution_ID"].dropna()} & state("synced")

    st.markdown(
        f"**{len(selected)} row(s) selected** · "
        f"{len(state('synced'))} already synced in this session"
    )
    if already:
        st.warning(
            f"{len(already)} selected row(s) were already synced. "
            "Re-syncing duplicates comments and attachments."
        )
        rearm = st.checkbox("I understand, allow these rows to be synced again")
    else:
        rearm = False

    plan_rows = []
    for _, row in selected.iterrows():
        execution_id = row["Execution_ID"]
        if pd.isna(execution_id):
            continue
        raw_status = str(row["Status"]).strip().upper() if pd.notna(row["Status"]) else ""
        status = raw_status if raw_status in schema.STATUSES else None
        notes = str(row["Client notes"]).strip() if pd.notna(row["Client notes"]) else ""
        images = evidence.get(int(execution_id), [])
        if not status and not notes and not images:
            continue
        plan_rows.append(
            {
                "Execution": int(execution_id),
                "Case": int(row["Case"]) if pd.notna(row["Case"]) else None,
                "_status": status,
                "_notes": notes,
                "From": statuses.get(int(execution_id), ""),
                "To": status or "(no change)",
                "Notes": "yes" if notes else "—",
                "Evidence": len(images),
            }
        )

    if plan_rows:
        display = pd.DataFrame(plan_rows).drop(columns=["_status", "_notes"])
        st.dataframe(display, hide_index=True, use_container_width=True)
    else:
        st.caption("Nothing to sync in the current selection.")

    blocked = bool(already) and not rearm
    sync_label = (
        f"Sync {len(plan_rows)} approved row(s)" if plan_rows else "Sync approved rows"
    )
    if st.button(sync_label, type="primary", disabled=not plan_rows or blocked):
        results = []
        progress = st.progress(0.0, text="Syncing…")
        for position, row in enumerate(plan_rows, start=1):
            execution_id = row["Execution"]
            result = kiwi.sync_row(
                run_id=int(state("run_id")),
                execution_id=execution_id,
                case_id=row["Case"],
                status=row["_status"],
                notes=row["_notes"],
                evidence=evidence.get(execution_id, []),
            )
            results.append(result)
            progress.progress(
                position / len(plan_rows), text=f"Synced {position}/{len(plan_rows)}"
            )
        progress.empty()
        with contextlib.suppress(KiwiError):  # the report still shows what was written
            st.session_state["executions"] = kiwi.executions(int(state("run_id")))
        st.session_state["report"] = results
        st.session_state["synced"] = state("synced") | {
            result.execution_id for result in results if not result.error
        }
        st.rerun()

    if state("report"):
        st.subheader("Sync report")
        report = pd.DataFrame(
            [
                {
                    "Execution": result.execution_id,
                    "Status": "written" if result.status_written else "—",
                    "Comment": "written" if result.comment_written else "—",
                    "Attachments": result.attachments_written,
                    "Mode": result.attachment_mode,
                    "Result": "OK" if not result.error else result.error,
                }
                for result in state("report")
            ]
        )
        st.dataframe(report, hide_index=True, use_container_width=True)
        ok = sum(1 for result in state("report") if not result.error)
        if ok == len(state("report")):
            st.success(f"{ok} row(s) synced.")
        else:
            st.warning(f"{ok}/{len(state('report'))} rows fully synced. See the report.")
