"""Interactive executive dashboard for DataGuard-Reconciler (Streamlit + Plotly).

Supports two execution modes for local runs and Streamlit Community Cloud:
1. Built-in Demo Dataset (``data/raw/master_v1.xlsx`` + regional ``*_v2.xlsx``).
2. Custom Excel File Uploads (user-supplied baseline v1 and multiple v2 files).
"""

from __future__ import annotations

import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.data_generator import generate_all_datasets
from src.excel_parser import ParseResult, SmartExcelParser
from src.qa_validator import DataQualityValidator, QAResult
from src.reconciler import (
    DataReconciler,
    ReconciliationResult,
    STATUS_MISSING_PROTECTED,
    STATUS_MODIFIED,
    STATUS_NEW,
    STATUS_UNCHANGED,
)
from src.report_builder import ExecutiveReportBuilder

# High-contrast corporate color palette
NAVY = "#1B365D"
SLATE = "#4A5568"
TEXT_PRIMARY = "#0F172A"
TEXT_SECONDARY = "#1E293B"
GREEN = "#2E7D32"
AMBER = "#ED6C02"
RED = "#C62828"
PLOT_BG = "#FFFFFF"
GRID_COLOR = "#E2E8F0"
BORDER_COLOR = "#CBD5E1"

STATUS_COLOR_MAP: dict[str, str] = {
    STATUS_UNCHANGED: SLATE,
    STATUS_NEW: GREEN,
    STATUS_MODIFIED: AMBER,
    STATUS_MISSING_PROTECTED: RED,
}

STATUS_ORDER: list[str] = [
    STATUS_UNCHANGED,
    STATUS_MODIFIED,
    STATUS_NEW,
    STATUS_MISSING_PROTECTED,
]


@dataclass
class PipelineBundle:
    """Consolidated artifacts produced by a full end-to-end pipeline run."""

    v1_parse: ParseResult
    v2_parses: list[ParseResult]
    qa_result: QAResult
    reconciliation_result: ReconciliationResult
    excel_report_bytes: bytes


def _ensure_demo_files(raw_dir: Path) -> tuple[Path, list[Path]]:
    """Return paths to demo files, generating them deterministically if missing."""
    master_v1 = raw_dir / "master_v1.xlsx"
    v2_files = sorted(raw_dir.glob("*_v2.xlsx"))
    if not master_v1.exists() or not v2_files:
        generate_all_datasets(output_dir=raw_dir)
        v2_files = sorted(raw_dir.glob("*_v2.xlsx"))
    return master_v1, v2_files


def _execute_pipeline(
    master_v1_path: Path,
    v2_paths: list[Path],
) -> PipelineBundle:
    """Execute ingestion, QA/QC validation, reconciliation, and report build."""
    parser = SmartExcelParser()
    v1_parse = parser.parse_file(master_v1_path)
    v2_consolidated, v2_parses = parser.parse_files(v2_paths)

    qa_result = DataQualityValidator().validate(v2_consolidated)
    reconciliation_result = DataReconciler().reconcile(
        v1_df=v1_parse.df,
        v2_clean_df=qa_result.clean_df,
        v2_quarantine_df=qa_result.quarantine_df,
    )
    excel_bytes = ExecutiveReportBuilder().build_bytes(
        qa_result=qa_result,
        reconciliation_result=reconciliation_result,
    ).getvalue()

    return PipelineBundle(
        v1_parse=v1_parse,
        v2_parses=v2_parses,
        qa_result=qa_result,
        reconciliation_result=reconciliation_result,
        excel_report_bytes=excel_bytes,
    )


@st.cache_data(show_spinner="Running DataGuard-Reconciler demo pipeline...")
def run_demo_pipeline(raw_dir_str: str) -> PipelineBundle:
    """Cached execution of the built-in synthetic demo dataset."""
    master_v1, v2_files = _ensure_demo_files(Path(raw_dir_str))
    return _execute_pipeline(master_v1, v2_files)


@st.cache_data(show_spinner="Parsing and reconciling uploaded workbooks...")
def run_uploaded_pipeline(
    v1_payload: tuple[str, bytes],
    v2_payloads: tuple[tuple[str, bytes], ...],
) -> PipelineBundle:
    """Execute full pipeline over user-uploaded Excel files via temp storage."""
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp_path = Path(tmpdir)
        v1_name, v1_bytes = v1_payload
        v1_file = tmp_path / f"v1_{Path(v1_name).name}"
        v1_file.write_bytes(v1_bytes)

        v2_files: list[Path] = []
        v2_dir = tmp_path / "v2"
        v2_dir.mkdir(parents=True, exist_ok=True)
        for idx, (name, data) in enumerate(v2_payloads):
            safe_name = Path(name).name
            target = v2_dir / safe_name
            if target.exists():
                target = v2_dir / f"{idx}_{safe_name}"
            target.write_bytes(data)
            v2_files.append(target)

        return _execute_pipeline(v1_file, v2_files)


def _apply_plotly_corporate_layout(
    fig: go.Figure,
    title: str,
    height: int = 410,
    margin: dict[str, int] | None = None,
) -> go.Figure:
    """Apply consistent high-contrast light corporate styling to any Plotly chart."""
    fig.update_layout(
        template="plotly_white",
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor=PLOT_BG,
        font={"color": TEXT_PRIMARY, "family": "sans-serif", "size": 12},
        title={
            "text": title,
            "font": {"size": 15, "color": NAVY},
        },
        hoverlabel={
            "bgcolor": PLOT_BG,
            "bordercolor": BORDER_COLOR,
            "font": {"color": TEXT_PRIMARY},
        },
        height=height,
        margin=margin or {"l": 20, "r": 20, "t": 55, "b": 30},
    )
    fig.update_xaxes(
        tickfont={"color": TEXT_SECONDARY},
        title_font={"color": TEXT_PRIMARY},
        linecolor=BORDER_COLOR,
        gridcolor=GRID_COLOR,
    )
    fig.update_yaxes(
        tickfont={"color": TEXT_SECONDARY},
        title_font={"color": TEXT_PRIMARY},
        linecolor=BORDER_COLOR,
        gridcolor=GRID_COLOR,
    )
    return fig


def _render_banner() -> None:
    """Render the high-contrast corporate Navy page banner."""
    st.html(
        f"""
        <div style="
            background-color: {NAVY};
            color: #FFFFFF;
            padding: 1.15rem 1.5rem;
            border-radius: 8px;
            border-left: 6px solid {AMBER};
            margin-bottom: 0.75rem;
        ">
            <h1 style="
                margin: 0;
                font-size: 1.6rem;
                font-weight: 700;
                color: #FFFFFF;
                line-height: 1.25;
            ">DataGuard-Reconciler — Executive QA/QC &amp; Historical Reconciliation</h1>
            <p style="
                margin: 0.3rem 0 0 0;
                font-size: 0.92rem;
                color: #E2E8F0;
            ">Heuristic Excel ingestion, Pandera data quality governance, SHA-256 hash diffing &amp; anti-deletion protection</p>
        </div>
        """
    )


def _build_waterfall_chart(rec_metrics: dict[str, Any]) -> go.Figure:
    """Build Plotly financial waterfall chart from v1 baseline to reconciled master."""
    v1_total = rec_metrics["v1_total_usd"]
    new_delta = rec_metrics["new_contracts_delta_usd"]
    mod_delta = rec_metrics["modified_contracts_delta_usd"]
    rec_total = rec_metrics["reconciled_total_usd"]

    fig = go.Figure(
        go.Waterfall(
            name="Financial Bridge",
            orientation="v",
            measure=["absolute", "relative", "relative", "total"],
            x=[
                "v1 Baseline",
                "+ New Contracts",
                "+/- Modified Contracts",
                "Reconciled Master",
            ],
            y=[v1_total, new_delta, mod_delta, rec_total],
            text=[
                f"${v1_total:,.0f}",
                f"${new_delta:+,.0f}",
                f"${mod_delta:+,.0f}",
                f"${rec_total:,.0f}",
            ],
            textposition="outside",
            textfont={"color": TEXT_PRIMARY, "size": 12},
            connector={"line": {"color": BORDER_COLOR, "width": 1.5}},
            increasing={"marker": {"color": GREEN}},
            decreasing={"marker": {"color": RED}},
            totals={"marker": {"color": NAVY}},
            hovertemplate="<b>%{x}</b><br>USD: $%{y:,.2f}<extra></extra>",
        )
    )
    max_val = max(v1_total, rec_total) * 1.18 if max(v1_total, rec_total) > 0 else 1000
    _apply_plotly_corporate_layout(
        fig,
        title="Monthly Portfolio Bridge: v1 Baseline to Reconciled Master (USD)",
        height=410,
    )
    fig.update_layout(
        yaxis_title="Monthly Amount (USD)",
        yaxis={"tickprefix": "$", "tickformat": ",.0f", "range": [0, max_val]},
        showlegend=False,
    )
    return fig


def _build_region_status_chart(filtered_master_df: pd.DataFrame) -> go.Figure:
    """Build stacked bar chart of monthly USD by region and reconciliation status."""
    if filtered_master_df.empty:
        fig = go.Figure()
        return _apply_plotly_corporate_layout(
            fig,
            title="Monthly Portfolio Amount by Region & Status (No Data)",
            height=410,
        )

    grouped = (
        filtered_master_df.groupby(["region", "_reconciliation_status"], as_index=False)
        .agg(
            monthly_amount_usd=("monthly_amount_usd", "sum"),
            contracts=("contract_id", "count"),
        )
    )
    fig = px.bar(
        grouped,
        x="region",
        y="monthly_amount_usd",
        color="_reconciliation_status",
        color_discrete_map=STATUS_COLOR_MAP,
        category_orders={"_reconciliation_status": STATUS_ORDER},
        barmode="stack",
        custom_data=["contracts"],
        labels={
            "region": "Region",
            "monthly_amount_usd": "Monthly Amount (USD)",
            "_reconciliation_status": "Reconciliation Status",
        },
    )
    fig.update_traces(
        hovertemplate=(
            "<b>%{x}</b> — %{fullData.name}<br>"
            "Amount: $%{y:,.2f}<br>"
            "Contracts: %{customdata[0]}<extra></extra>"
        )
    )
    _apply_plotly_corporate_layout(
        fig,
        title="Monthly Portfolio Amount by Region & Status (USD)",
        height=410,
        margin={"l": 20, "r": 20, "t": 75, "b": 30},
    )
    fig.update_layout(
        yaxis={"tickprefix": "$", "tickformat": ",.0f"},
        legend={
            "orientation": "h",
            "yanchor": "bottom",
            "y": 1.02,
            "xanchor": "right",
            "x": 1.0,
            "title_text": "",
            "font": {"color": TEXT_PRIMARY},
        },
    )
    return fig


def _build_qa_errors_chart(errors_by_rule: dict[str, int]) -> go.Figure:
    """Build horizontal bar chart of QA/QC error counts by violated rule."""
    if not errors_by_rule:
        fig = go.Figure()
        return _apply_plotly_corporate_layout(
            fig,
            title="Quarantined Records Breakdown by QA Rule (0 Violations)",
            height=320,
        )

    err_df = pd.DataFrame(
        [{"rule": rule, "rows": count} for rule, count in errors_by_rule.items()]
    ).sort_values(by=["rows", "rule"], ascending=[True, False])

    fig = px.bar(
        err_df,
        x="rows",
        y="rule",
        orientation="h",
        text="rows",
        labels={"rows": "Affected Rows", "rule": "QA Rule"},
    )
    fig.update_traces(
        marker_color=RED,
        textposition="outside",
        textfont={"color": TEXT_PRIMARY, "size": 12},
        hovertemplate="<b>%{y}</b><br>Affected rows: %{x}<extra></extra>",
    )
    max_x = int(err_df["rows"].max()) * 1.18
    _apply_plotly_corporate_layout(
        fig,
        title="Quarantined Records Breakdown by QA Rule",
        height=320,
        margin={"l": 20, "r": 35, "t": 50, "b": 30},
    )
    fig.update_layout(xaxis={"range": [0, max(1, max_x)]})
    return fig


def _build_top_variances_chart(amount_changes: pd.DataFrame) -> go.Figure:
    """Build horizontal bar chart of top 10 monthly amount variances in USD."""
    top_movers = (
        amount_changes.assign(abs_delta=amount_changes["amount_delta_usd"].abs())
        .sort_values("abs_delta", ascending=False)
        .head(10)
        .sort_values("amount_delta_usd")
    )
    mover_colors = [GREEN if v >= 0 else RED for v in top_movers["amount_delta_usd"]]
    fig = go.Figure(
        go.Bar(
            x=top_movers["amount_delta_usd"],
            y=top_movers["contract_id"],
            orientation="h",
            marker_color=mover_colors,
            text=[f"${v:+,.2f}" for v in top_movers["amount_delta_usd"]],
            textposition="outside",
            textfont={"color": TEXT_PRIMARY, "size": 11},
            hovertemplate="<b>%{y}</b><br>Delta: $%{x:+,.2f}<extra></extra>",
        )
    )
    max_abs = float(top_movers["abs_delta"].max()) * 1.25
    _apply_plotly_corporate_layout(
        fig,
        title="Top 10 Largest Monthly Amount Variances (USD)",
        height=340,
        margin={"l": 20, "r": 65, "t": 50, "b": 30},
    )
    fig.update_layout(
        xaxis={
            "tickprefix": "$",
            "tickformat": "+,.0f",
            "range": [-max_abs, max_abs],
            "zeroline": True,
            "zerolinecolor": SLATE,
            "zerolinewidth": 1.5,
        }
    )
    return fig


def _render_ingestion_trace(bundle: PipelineBundle) -> None:
    """Render collapsible parser traceability and extracted metadata table."""
    with st.expander("Ingestion & metadata traceability (SmartExcelParser)", expanded=False):
        rows = []
        for res in [bundle.v1_parse, *bundle.v2_parses]:
            rows.append(
                {
                    "Source File": res.source_file,
                    "Detected Sheet": res.source_sheet,
                    "Header Position": f"Row {res.header_row}, Col {res.header_col}",
                    "Rows Detected": res.rows_detected,
                    "Summary Rows Removed": res.summary_rows_removed,
                    "Extracted Metadata": str(res.metadata) if res.metadata else "—",
                }
            )
        st.dataframe(
            pd.DataFrame(rows),
            width="stretch",
            hide_index=True,
            alt="Workbook ingestion traceability showing detected sheets, header coordinates, row counts, and extracted metadata",
        )


def main() -> None:
    """Entrypoint for the DataGuard-Reconciler Streamlit dashboard."""
    st.set_page_config(
        page_title="DataGuard-Reconciler | Executive Audit",
        page_icon=":material/verified_user:",
        layout="wide",
        initial_sidebar_state="expanded",
    )
    _render_banner()

    # --- Sidebar: Control Panel ---
    with st.sidebar:
        st.subheader("Control panel")
        mode = st.radio(
            "Data source mode",
            options=["Use Built-in Demo Dataset", "Upload Custom Excel Files"],
            index=0,
        )

        bundle: PipelineBundle | None = None

        if mode == "Use Built-in Demo Dataset":
            if st.button("Run Demo Dataset", type="secondary", width="stretch"):
                run_demo_pipeline.clear()
            raw_dir = PROJECT_ROOT / "data" / "raw"
            try:
                bundle = run_demo_pipeline(str(raw_dir))
            except Exception as exc:  # noqa: BLE001
                st.error(f"Failed to execute demo dataset pipeline: {exc}")
                st.stop()
        else:
            st.caption("Upload a clean baseline workbook (v1) and one or more regional reports (v2).")
            v1_upload = st.file_uploader(
                "Baseline master (v1 .xlsx)",
                type=["xlsx"],
                accept_multiple_files=False,
                key="v1_uploader",
            )
            v2_uploads = st.file_uploader(
                "Current regional files (v2 .xlsx)",
                type=["xlsx"],
                accept_multiple_files=True,
                key="v2_uploader",
            )
            if v1_upload is None or not v2_uploads:
                st.info("Upload both a baseline v1 file and at least one regional v2 file to run reconciliation.")
                st.stop()

            v1_payload = (v1_upload.name, v1_upload.getvalue())
            v2_payloads = tuple((f.name, f.getvalue()) for f in v2_uploads)
            try:
                bundle = run_uploaded_pipeline(v1_payload, v2_payloads)
            except Exception as exc:  # noqa: BLE001
                st.error(f"Error processing uploaded workbooks: {exc}")
                st.stop()

        assert bundle is not None

        st.divider()
        st.subheader("Global filters")

        master_df = bundle.reconciliation_result.reconciled_master_df
        available_regions = sorted(master_df["region"].dropna().unique().tolist())
        selected_regions = st.multiselect(
            "Region",
            options=available_regions,
            default=available_regions,
        )

        available_statuses = [
            s for s in STATUS_ORDER if s in set(master_df["_reconciliation_status"].unique())
        ]
        selected_statuses = st.multiselect(
            "Reconciliation status",
            options=available_statuses,
            default=available_statuses,
        )

        st.divider()
        st.download_button(
            label="Download Executive Excel Report (.xlsx)",
            data=bundle.excel_report_bytes,
            file_name="reconciled_executive_report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            icon=":material/download:",
            width="stretch",
        )

    qa_res = bundle.qa_result
    rec_res = bundle.reconciliation_result
    qa_m = qa_res.metrics
    rec_m = rec_res.summary_metrics

    # Apply global filters to master, quarantine, and changelog views
    filtered_master = master_df[
        master_df["region"].isin(selected_regions)
        & master_df["_reconciliation_status"].isin(selected_statuses)
    ].copy()

    quarantine_df = qa_res.quarantine_df
    all_regions_selected = set(selected_regions) == set(available_regions)
    if quarantine_df.empty or not selected_regions:
        filtered_quarantine = quarantine_df.iloc[0:0].copy()
    elif all_regions_selected:
        filtered_quarantine = quarantine_df.copy()
    else:
        filtered_quarantine = quarantine_df[
            quarantine_df["region"].isin(selected_regions)
        ].copy()

    changelog_df = rec_res.changelog_df
    filtered_changelog_base = (
        changelog_df[changelog_df["region"].isin(selected_regions)].copy()
        if selected_regions and not changelog_df.empty
        else changelog_df.iloc[0:0].copy()
    )

    # --- Top KPI Row (native bordered metric cards) ---
    kpi1, kpi2, kpi3, kpi4 = st.columns(4)
    kpi1.metric(
        label="Data Quality Rate",
        value=f"{qa_m['quality_pct']:.2f}%",
        delta=f"{qa_m['clean_rows']:,} / {qa_m['total_rows']:,} clean rows",
        delta_color="normal",
        border=True,
    )
    kpi2.metric(
        label="Reconciled Master Total (USD)",
        value=f"${rec_m['reconciled_total_usd']:,.2f}",
        delta=f"${rec_m['net_reconciled_delta_usd']:+,.2f} vs v1",
        border=True,
    )
    kpi3.metric(
        label="Protected Capital (Anti-Deletion)",
        value=f"${rec_m['protected_contracts_usd']:,.2f}",
        delta=f"{rec_m['missing_protected_count']:,} contracts preserved",
        delta_color="off",
        border=True,
    )
    kpi4.metric(
        label="Records in QA Quarantine",
        value=f"{qa_m['quarantine_rows']:,}",
        delta=f"{len(qa_m['errors_by_rule'])} rules triggered",
        delta_color="inverse" if qa_m["quarantine_rows"] > 0 else "normal",
        border=True,
    )

    # --- Interactive Tabs ---
    tab1, tab2, tab3, tab4 = st.tabs(
        [
            "Executive & Financial Overview",
            "QA/QC Audit & Quarantine",
            "Field-Level Changelog",
            "Reconciled Master Explorer",
        ]
    )

    # Tab 1 — Executive & Financial Overview
    with tab1:
        col_left, col_right = st.columns(2)
        with col_left:
            st.plotly_chart(
                _build_waterfall_chart(rec_m),
                width="stretch",
                theme=None,
                alt=(
                    f"Monthly portfolio rises from ${rec_m['v1_total_usd']:,.2f} baseline "
                    f"to ${rec_m['reconciled_total_usd']:,.2f} reconciled master via new and modified contracts"
                ),
            )
        with col_right:
            st.plotly_chart(
                _build_region_status_chart(filtered_master),
                width="stretch",
                theme=None,
                alt="Monthly reconciled portfolio amount broken down by region and reconciliation status",
            )

        st.subheader("Anti-deletion protection breakdown")
        p1, p2, p3 = st.columns(3)
        p1.metric(
            "Omitted in Regional v2 Reports",
            f"${rec_m['protected_omitted_usd']:,.2f}",
            delta=f"{rec_m['missing_omitted_count']:,} contracts preserved from v1",
            delta_color="off",
            border=True,
        )
        p2.metric(
            "Held in QA Quarantine",
            f"${rec_m['protected_quarantine_usd']:,.2f}",
            delta=f"{rec_m['missing_quarantine_count']:,} contracts preserved from v1",
            delta_color="off",
            border=True,
        )
        p3.metric(
            "Incoming v2 Clean Total (Pre-Protection)",
            f"${rec_m['v2_clean_total_usd']:,.2f}",
            delta=f"{rec_m['v2_clean_rows']:,} validated rows",
            delta_color="off",
            border=True,
        )

        _render_ingestion_trace(bundle)

    # Tab 2 — QA/QC Audit & Quarantine
    with tab2:
        st.plotly_chart(
            _build_qa_errors_chart(qa_m["errors_by_rule"]),
            width="stretch",
            theme=None,
            alt="Counts of quarantined contract rows grouped by each violated QA/QC business rule",
        )

        ctrl_col1, ctrl_col2 = st.columns([3, 1], vertical_alignment="bottom")
        all_rules = sorted(qa_m["errors_by_rule"].keys())
        with ctrl_col1:
            selected_rules = st.multiselect(
                "Filter quarantine by violated QA rule",
                options=all_rules,
                default=all_rules,
            )

        if selected_rules and not filtered_quarantine.empty:
            rule_mask = filtered_quarantine["_qa_error_reasons"].apply(
                lambda txt: any(rule in str(txt).split("; ") for rule in selected_rules)
            )
            display_quarantine = filtered_quarantine[rule_mask].copy()
        else:
            display_quarantine = filtered_quarantine.iloc[0:0].copy()

        with ctrl_col2:
            st.download_button(
                label="Download Quarantine (.csv)",
                data=display_quarantine.to_csv(index=False).encode("utf-8"),
                file_name="qa_quarantine.csv",
                mime="text/csv",
                icon=":material/download:",
                width="stretch",
            )

        st.caption(
            f"Showing {len(display_quarantine):,} quarantined records "
            f"(out of {len(quarantine_df):,} total)."
        )
        q_col_config: dict[str, Any] = {
            "_qa_error_count": st.column_config.NumberColumn(
                "_qa_error_count",
                format="%d",
            ),
        }
        if pd.api.types.is_numeric_dtype(display_quarantine["monthly_amount_usd"]):
            q_col_config["monthly_amount_usd"] = st.column_config.NumberColumn(
                "monthly_amount_usd",
                format="$%.2f",
            )
        else:
            display_quarantine["monthly_amount_usd"] = display_quarantine[
                "monthly_amount_usd"
            ].astype(str)

        st.dataframe(
            display_quarantine,
            width="stretch",
            hide_index=True,
            column_config=q_col_config,
            alt="Quarantined contract records rejected by QA/QC validation along with error counts and failure reasons",
        )

    # Tab 3 — Field-Level Changelog
    with tab3:
        available_fields = sorted(changelog_df["field_changed"].dropna().unique().tolist())
        selected_fields = st.multiselect(
            "Filter by field changed",
            options=available_fields,
            default=available_fields,
        )

        display_changelog = (
            filtered_changelog_base[
                filtered_changelog_base["field_changed"].isin(selected_fields)
            ].copy()
            if selected_fields and not filtered_changelog_base.empty
            else filtered_changelog_base.iloc[0:0].copy()
        )

        amount_changes = display_changelog[
            display_changelog["amount_delta_usd"].notna()
        ].copy()

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Field Changes Shown", f"{len(display_changelog):,}", border=True)
        c2.metric(
            "Net Amount Variance (Filtered)",
            f"${amount_changes['amount_delta_usd'].sum():+,.2f}" if not amount_changes.empty else "$0.00",
            border=True,
        )
        c3.metric(
            "Largest Single Increase",
            f"${amount_changes['amount_delta_usd'].max():+,.2f}" if not amount_changes.empty else "$0.00",
            border=True,
        )
        c4.metric(
            "Largest Single Reduction",
            f"${amount_changes['amount_delta_usd'].min():+,.2f}" if not amount_changes.empty else "$0.00",
            border=True,
        )

        if not amount_changes.empty:
            st.plotly_chart(
                _build_top_variances_chart(amount_changes),
                width="stretch",
                theme=None,
                alt="Top ten contracts with the largest positive or negative monthly amount variances in USD",
            )

        st.dataframe(
            display_changelog,
            width="stretch",
            hide_index=True,
            column_config={
                "amount_delta_usd": st.column_config.NumberColumn(
                    "amount_delta_usd",
                    format="$%.2f",
                ),
            },
            alt="Auditable field-level changelog listing old values, new values, and USD amount deltas for modified contracts",
        )

    # Tab 4 — Reconciled Master Explorer
    with tab4:
        search_col, stats_col = st.columns([3, 2], vertical_alignment="bottom")
        with search_col:
            query = st.text_input(
                "Search by contract_id or vendor_name",
                placeholder="e.g. CTR-0022 or NovaTech",
            ).strip()

        if query:
            mask = (
                filtered_master["contract_id"].astype(str).str.contains(query, case=False, na=False)
                | filtered_master["vendor_name"].astype(str).str.contains(query, case=False, na=False)
            )
            explorer_df = filtered_master[mask].copy()
        else:
            explorer_df = filtered_master.copy()

        with stats_col:
            st.info(
                f"Showing **{len(explorer_df):,}** of **{len(master_df):,}** contracts  |  "
                f"Filtered Monthly Total: **${explorer_df['monthly_amount_usd'].sum():,.2f}**"
            )

        st.dataframe(
            explorer_df,
            width="stretch",
            hide_index=True,
            column_config={
                "monthly_amount_usd": st.column_config.NumberColumn(
                    "monthly_amount_usd",
                    format="$%.2f",
                ),
            },
            alt="Full reconciled master dataset of operational contracts with reconciliation status and source traceability",
        )


if __name__ == "__main__":
    main()
