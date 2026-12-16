"""Executive Excel report generator for DataGuard-Reconciler.

Produces a styled, multi-sheet ``.xlsx`` workbook (on disk or in-memory via
``io.BytesIO`` for Streamlit downloads) containing:
1. ``Executive_Summary``: QA/QC KPIs, error breakdown, financial reconciliation
   impact, and regional roll-up table.
2. ``Reconciled_Master``: Full reconciled contract master with status-coded
   soft fills, currency formatting, auto-filters, and frozen header panes.
3. ``QA_Quarantine``: Rejected records highlighting error counts and reasons.
4. ``Field_Changelog``: Auditable field-level delta log with signed USD deltas.
"""

from __future__ import annotations

import io
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from src.qa_validator import QAResult
from src.reconciler import (
    ReconciliationResult,
    STATUS_MISSING_PROTECTED,
    STATUS_MODIFIED,
    STATUS_NEW,
    STATUS_UNCHANGED,
)

# Corporate palette (hex without leading '#')
COLOR_NAVY: str = "1B365D"
COLOR_SLATE: str = "4A5568"
COLOR_GREEN: str = "2E7D32"
COLOR_AMBER: str = "ED6C02"
COLOR_RED: str = "C62828"
COLOR_WHITE: str = "FFFFFF"
COLOR_DARK_TEXT: str = "1A202C"

FILL_NAVY_HEADER: str = COLOR_NAVY
FILL_SECTION_BG: str = "EDF2F7"
FILL_ZEBRA: str = "F8FAFC"
FILL_GREEN_SOFT: str = "E8F5E9"
FILL_AMBER_SOFT: str = "FFF3E0"
FILL_RED_SOFT: str = "FFEBEE"
BORDER_COLOR: str = "CBD5E0"

CURRENCY_FMT: str = "$#,##0.00"
SIGNED_CURRENCY_FMT: str = "+$#,##0.00;-$#,##0.00;$0.00"
INTEGER_FMT: str = "#,##0"
PERCENT_FMT: str = "0.00%"

SHEET_NAMES: tuple[str, ...] = (
    "Executive_Summary",
    "Reconciled_Master",
    "QA_Quarantine",
    "Field_Changelog",
)


def _excel_safe(value: Any) -> Any:
    """Convert pandas/NumPy missing values to Python ``None`` for openpyxl."""
    if value is None:
        return None
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(value, (int, float, str, bool)):
        return value
    return str(value)


def _thin_border() -> Border:
    """Return a clean subtle cell border matching the corporate palette."""
    side = Side(style="thin", color=BORDER_COLOR)
    return Border(left=side, right=side, top=side, bottom=side)


def _bottom_accent_border(color: str = COLOR_NAVY) -> Border:
    """Return a medium bottom border for section dividers and totals."""
    thin = Side(style="thin", color=BORDER_COLOR)
    med = Side(style="medium", color=color)
    return Border(left=thin, right=thin, top=thin, bottom=med)


class ExecutiveReportBuilder:
    """Builds executive-ready Excel audit & reconciliation reports via openpyxl."""

    def __init__(self, font_family: str = "Calibri") -> None:
        """Initialize report builder styling primitives.

        Args:
            font_family: Spreadsheet font name applied across all worksheets.
        """
        self.font_family: str = font_family
        self._border: Border = _thin_border()
        self._header_fill = PatternFill(
            start_color=FILL_NAVY_HEADER,
            end_color=FILL_NAVY_HEADER,
            fill_type="solid",
        )
        self._section_fill = PatternFill(
            start_color=FILL_SECTION_BG,
            end_color=FILL_SECTION_BG,
            fill_type="solid",
        )
        self._zebra_fill = PatternFill(
            start_color=FILL_ZEBRA,
            end_color=FILL_ZEBRA,
            fill_type="solid",
        )
        self._status_fills: dict[str, PatternFill] = {
            STATUS_NEW: PatternFill(
                start_color=FILL_GREEN_SOFT,
                end_color=FILL_GREEN_SOFT,
                fill_type="solid",
            ),
            STATUS_MODIFIED: PatternFill(
                start_color=FILL_AMBER_SOFT,
                end_color=FILL_AMBER_SOFT,
                fill_type="solid",
            ),
            STATUS_MISSING_PROTECTED: PatternFill(
                start_color=FILL_RED_SOFT,
                end_color=FILL_RED_SOFT,
                fill_type="solid",
            ),
        }
        self._status_text_colors: dict[str, str] = {
            STATUS_NEW: COLOR_GREEN,
            STATUS_MODIFIED: COLOR_AMBER,
            STATUS_MISSING_PROTECTED: COLOR_RED,
            STATUS_UNCHANGED: COLOR_SLATE,
        }

    def _font(
        self,
        *,
        size: int = 10,
        bold: bool = False,
        italic: bool = False,
        color: str = COLOR_DARK_TEXT,
    ) -> Font:
        """Create a styled openpyxl Font instance."""
        return Font(
            name=self.font_family,
            size=size,
            bold=bold,
            italic=italic,
            color=color,
        )

    def _style_table_header(
        self,
        ws: Worksheet,
        row_idx: int,
        col_count: int,
        start_col: int = 1,
    ) -> None:
        """Style a tabular header row in corporate Navy with white bold text."""
        ws.row_dimensions[row_idx].height = 24
        for offset in range(col_count):
            cell = ws.cell(row=row_idx, column=start_col + offset)
            cell.fill = self._header_fill
            cell.font = self._font(size=10, bold=True, color=COLOR_WHITE)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = self._border

    def _style_section_banner(
        self,
        ws: Worksheet,
        row_idx: int,
        title: str,
        start_col: int,
        end_col: int,
    ) -> None:
        """Render a clean slate/navy section header bar across columns."""
        ws.merge_cells(
            start_row=row_idx,
            start_column=start_col,
            end_row=row_idx,
            end_column=end_col,
        )
        ws.row_dimensions[row_idx].height = 22
        cell = ws.cell(row=row_idx, column=start_col, value=title)
        cell.fill = self._section_fill
        cell.font = self._font(size=11, bold=True, color=COLOR_NAVY)
        cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for col in range(start_col, end_col + 1):
            ws.cell(row=row_idx, column=col).border = _bottom_accent_border(COLOR_NAVY)

    def _autofit_columns(
        self,
        ws: Worksheet,
        min_width: int = 12,
        max_width: int = 52,
        padding: int = 4,
    ) -> None:
        """Auto-adjust column widths while ignoring horizontally merged banners."""
        merged_horizontal_coords: set[tuple[int, int]] = set()
        for merged_range in ws.merged_cells.ranges:
            if merged_range.max_col > merged_range.min_col:
                for row in range(merged_range.min_row, merged_range.max_row + 1):
                    for col in range(merged_range.min_col, merged_range.max_col + 1):
                        merged_horizontal_coords.add((row, col))

        for col_idx in range(1, ws.max_column + 1):
            max_len = 0
            for row_idx in range(1, ws.max_row + 1):
                if (row_idx, col_idx) in merged_horizontal_coords:
                    continue
                cell = ws.cell(row=row_idx, column=col_idx)
                if isinstance(cell, MergedCell) or cell.value is None:
                    continue

                val = cell.value
                num_fmt = str(cell.number_format or "")
                if isinstance(val, (int, float)):
                    if "%" in num_fmt:
                        rendered = f"{val * 100:.2f}%"
                    elif "$" in num_fmt:
                        rendered = f"+${abs(val):,.2f}"
                    else:
                        rendered = f"{val:,}"
                else:
                    rendered = str(val)

                # Measure longest line if multiline text
                line_len = max((len(line) for line in rendered.splitlines()), default=0)
                if line_len > max_len:
                    max_len = line_len

            width = max(min_width, min(max_width, max_len + padding))
            ws.column_dimensions[get_column_letter(col_idx)].width = width

    def _build_executive_summary(
        self,
        ws: Worksheet,
        qa_result: QAResult,
        rec_result: ReconciliationResult,
        report_timestamp: str,
    ) -> None:
        """Populate the ``Executive_Summary`` dashboard worksheet."""
        ws.title = "Executive_Summary"
        ws.views.sheetView[0].showGridLines = False

        qa_m = qa_result.metrics
        rec_m = rec_result.summary_metrics

        # Corporate Banner (A1:G2)
        ws.merge_cells("A1:G1")
        ws.row_dimensions[1].height = 30
        title_cell = ws["A1"]
        title_cell.value = "DATAGUARD-RECONCILER — EXECUTIVE AUDIT & RECONCILIATION REPORT"
        title_cell.fill = self._header_fill
        title_cell.font = self._font(size=14, bold=True, color=COLOR_WHITE)
        title_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws.merge_cells("A2:G2")
        ws.row_dimensions[2].height = 20
        sub_cell = ws["A2"]
        sub_cell.value = (
            f"Execution Timestamp: {report_timestamp}  |  "
            "Automated QA/QC Governance & Hash-Based Anti-Deletion Reconciliation"
        )
        sub_cell.fill = PatternFill(
            start_color=COLOR_SLATE,
            end_color=COLOR_SLATE,
            fill_type="solid",
        )
        sub_cell.font = self._font(size=9, italic=True, color=COLOR_WHITE)
        sub_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        # --- Block 1: QA/QC KPIs (Cols A:C) & Errors by Rule (Cols E:G) ---
        self._style_section_banner(ws, row_idx=4, title="1. Data Quality (QA/QC) Overview", start_col=1, end_col=3)
        self._style_section_banner(ws, row_idx=4, title="QA/QC Errors by Rule", start_col=5, end_col=7)

        qa_kpis: list[tuple[str, Any, str, str]] = [
            ("Total Records Evaluated (v2)", qa_m["total_rows"], INTEGER_FMT, COLOR_DARK_TEXT),
            ("Clean Validated Records", qa_m["clean_rows"], INTEGER_FMT, COLOR_GREEN),
            ("Quarantined Records (Rejected)", qa_m["quarantine_rows"], INTEGER_FMT, COLOR_RED),
            ("Data Quality Rate (%)", qa_m["quality_pct"] / 100.0, PERCENT_FMT, COLOR_NAVY),
        ]

        # Headers for QA blocks
        ws.cell(row=5, column=1, value="KPI Metric")
        ws.cell(row=5, column=2, value="Value")
        ws.cell(row=5, column=3, value="Status")
        self._style_table_header(ws, row_idx=5, col_count=3, start_col=1)

        ws.cell(row=5, column=5, value="QA Rule Violated")
        ws.cell(row=5, column=6, value="Affected Rows")
        ws.cell(row=5, column=7, value="% of v2")
        self._style_table_header(ws, row_idx=5, col_count=3, start_col=5)

        qa_status_notes = [
            "Consolidated regional intake",
            "Passed Pandera + business rules",
            "Isolated for remediation",
            "Target >= 95.00%" if qa_m["quality_pct"] < 95.0 else "Meets quality SLA",
        ]
        for idx, ((label, val, fmt, color), note) in enumerate(zip(qa_kpis, qa_status_notes), start=6):
            ws.row_dimensions[idx].height = 20
            c1 = ws.cell(row=idx, column=1, value=label)
            c2 = ws.cell(row=idx, column=2, value=val)
            c3 = ws.cell(row=idx, column=3, value=note)

            c1.font = self._font(bold=True)
            c2.font = self._font(bold=True, color=color)
            c2.number_format = fmt
            c2.alignment = Alignment(horizontal="right", vertical="center")
            c3.font = self._font(size=9, italic=True, color=COLOR_SLATE)

            for c in (c1, c2, c3):
                c.border = self._border
                if idx % 2 == 1:
                    c.fill = self._zebra_fill

        errors_by_rule: dict[str, int] = qa_m.get("errors_by_rule", {})
        total_v2 = max(1, int(qa_m["total_rows"]))
        if errors_by_rule:
            for idx, (rule, count) in enumerate(errors_by_rule.items(), start=6):
                ws.row_dimensions[idx].height = 20
                r1 = ws.cell(row=idx, column=5, value=rule)
                r2 = ws.cell(row=idx, column=6, value=count)
                r3 = ws.cell(row=idx, column=7, value=count / total_v2)

                r1.font = self._font(color=COLOR_DARK_TEXT)
                r2.font = self._font(bold=True, color=COLOR_RED)
                r2.number_format = INTEGER_FMT
                r2.alignment = Alignment(horizontal="right", vertical="center")
                r3.font = self._font(color=COLOR_SLATE)
                r3.number_format = PERCENT_FMT
                r3.alignment = Alignment(horizontal="right", vertical="center")

                for c in (r1, r2, r3):
                    c.border = self._border
                    if idx % 2 == 1:
                        c.fill = self._zebra_fill
        else:
            ws.merge_cells("E6:G6")
            ok_cell = ws["E6"]
            ok_cell.value = "No QA/QC rule violations detected."
            ok_cell.font = self._font(italic=True, color=COLOR_GREEN)
            ok_cell.border = self._border

        # --- Block 2: Financial & Reconciliation KPIs ---
        block2_start = max(6 + len(qa_kpis), 6 + max(1, len(errors_by_rule))) + 2
        self._style_section_banner(
            ws,
            row_idx=block2_start,
            title="2. Financial Reconciliation & Anti-Deletion Impact (USD / Month)",
            start_col=1,
            end_col=3,
        )
        self._style_section_banner(
            ws,
            row_idx=block2_start,
            title="Reconciliation Status Breakdown",
            start_col=5,
            end_col=7,
        )

        hdr2_row = block2_start + 1
        ws.cell(row=hdr2_row, column=1, value="Financial Metric")
        ws.cell(row=hdr2_row, column=2, value="Amount (USD)")
        ws.cell(row=hdr2_row, column=3, value="Notes")
        self._style_table_header(ws, row_idx=hdr2_row, col_count=3, start_col=1)

        ws.cell(row=hdr2_row, column=5, value="Reconciliation Category")
        ws.cell(row=hdr2_row, column=6, value="Contracts")
        ws.cell(row=hdr2_row, column=7, value="Share")
        self._style_table_header(ws, row_idx=hdr2_row, col_count=3, start_col=5)

        net_color = COLOR_GREEN if rec_m["net_reconciled_delta_usd"] >= 0 else COLOR_RED
        mod_color = COLOR_GREEN if rec_m["modified_contracts_delta_usd"] >= 0 else COLOR_AMBER

        financial_rows: list[tuple[str, float, str, str, str]] = [
            ("Baseline v1 Total (Prior Month)", rec_m["v1_total_usd"], CURRENCY_FMT, COLOR_DARK_TEXT, f"{rec_m['v1_rows']:,} contracts"),
            ("Incoming v2 Clean Total (Raw)", rec_m["v2_clean_total_usd"], CURRENCY_FMT, COLOR_SLATE, "Before anti-deletion protection"),
            ("Reconciled Master Total", rec_m["reconciled_total_usd"], CURRENCY_FMT, COLOR_NAVY, f"{rec_m['reconciled_total_rows']:,} total master contracts"),
            ("Net Financial Delta (Reconciled - v1)", rec_m["net_reconciled_delta_usd"], SIGNED_CURRENCY_FMT, net_color, "Exact balance: New + Modified"),
            ("  + Impact from NEW Contracts", rec_m["new_contracts_delta_usd"], SIGNED_CURRENCY_FMT, COLOR_GREEN, f"{rec_m['new_count']:,} new contracts"),
            ("  +/- Impact from MODIFIED Contracts", rec_m["modified_contracts_delta_usd"], SIGNED_CURRENCY_FMT, mod_color, f"{rec_m['modified_count']:,} modified contracts"),
            ("Protected Capital (Anti-Deletion)", rec_m["protected_contracts_usd"], CURRENCY_FMT, COLOR_RED, f"{rec_m['missing_protected_count']:,} contracts preserved"),
            ("  * Omitted in v2 Reports", rec_m["protected_omitted_usd"], CURRENCY_FMT, COLOR_SLATE, f"{rec_m['missing_omitted_count']:,} contracts"),
            ("  * Held in QA Quarantine", rec_m["protected_quarantine_usd"], CURRENCY_FMT, COLOR_SLATE, f"{rec_m['missing_quarantine_count']:,} contracts"),
        ]

        for offset, (label, val, fmt, color, note) in enumerate(financial_rows, start=1):
            r = hdr2_row + offset
            ws.row_dimensions[r].height = 20
            c1 = ws.cell(row=r, column=1, value=label)
            c2 = ws.cell(row=r, column=2, value=val)
            c3 = ws.cell(row=r, column=3, value=note)

            is_key = label.startswith(("Reconciled Master", "Net Financial", "Protected Capital"))
            c1.font = self._font(bold=is_key or not label.startswith("  "))
            c2.font = self._font(bold=is_key, color=color)
            c2.number_format = fmt
            c2.alignment = Alignment(horizontal="right", vertical="center")
            c3.font = self._font(size=9, italic=True, color=COLOR_SLATE)

            for c in (c1, c2, c3):
                c.border = self._border
                if is_key:
                    c.fill = self._section_fill
                elif offset % 2 == 0:
                    c.fill = self._zebra_fill

        total_master = max(1, int(rec_m["reconciled_total_rows"]))
        status_rows: list[tuple[str, int, str]] = [
            ("UNCHANGED (Hash Match)", rec_m["unchanged_count"], COLOR_SLATE),
            ("MODIFIED (Hash Changed)", rec_m["modified_count"], COLOR_AMBER),
            ("NEW (Added in v2)", rec_m["new_count"], COLOR_GREEN),
            ("MISSING_PROTECTED (Total)", rec_m["missing_protected_count"], COLOR_RED),
            ("  - omitted_in_v2", rec_m["missing_omitted_count"], COLOR_SLATE),
            ("  - held_in_qa_quarantine", rec_m["missing_quarantine_count"], COLOR_SLATE),
            ("Reconciled Master Total", rec_m["reconciled_total_rows"], COLOR_NAVY),
            ("Field-Level Changes Logged", rec_m["changelog_entries_count"], COLOR_NAVY),
        ]
        for offset, (label, count, color) in enumerate(status_rows, start=1):
            r = hdr2_row + offset
            s1 = ws.cell(row=r, column=5, value=label)
            s2 = ws.cell(row=r, column=6, value=count)
            share_val: Any = (
                count / total_master
                if label != "Field-Level Changes Logged"
                else None
            )
            s3 = ws.cell(row=r, column=7, value=share_val)

            is_bold = label in ("Reconciled Master Total", "MISSING_PROTECTED (Total)")
            s1.font = self._font(bold=is_bold)
            s2.font = self._font(bold=True, color=color)
            s2.number_format = INTEGER_FMT
            s2.alignment = Alignment(horizontal="right", vertical="center")
            s3.font = self._font(color=COLOR_SLATE)
            if share_val is not None:
                s3.number_format = PERCENT_FMT
                s3.alignment = Alignment(horizontal="right", vertical="center")

            for c in (s1, s2, s3):
                c.border = self._border
                if is_bold:
                    c.fill = self._section_fill
                elif offset % 2 == 0:
                    c.fill = self._zebra_fill

        # --- Block 3: Regional Summary Table ---
        block3_start = hdr2_row + max(len(financial_rows), len(status_rows)) + 2
        self._style_section_banner(
            ws,
            row_idx=block3_start,
            title="3. Reconciled Portfolio Summary by Region",
            start_col=1,
            end_col=7,
        )

        hdr3_row = block3_start + 1
        regional_headers = [
            "Region",
            "Reconciled Contracts",
            "Unchanged",
            "Modified",
            "New",
            "Missing Protected",
            "Monthly Amount (USD)",
        ]
        for col_idx, text in enumerate(regional_headers, start=1):
            ws.cell(row=hdr3_row, column=col_idx, value=text)
        self._style_table_header(ws, row_idx=hdr3_row, col_count=len(regional_headers), start_col=1)

        master_df = rec_result.reconciled_master_df
        regions_sorted = sorted(master_df["region"].dropna().unique().tolist()) if not master_df.empty else []

        curr_row = hdr3_row + 1
        for idx, region in enumerate(regions_sorted):
            sub = master_df.loc[master_df["region"] == region]
            status_counts = sub["_reconciliation_status"].value_counts()
            row_values = [
                region,
                int(len(sub)),
                int(status_counts.get(STATUS_UNCHANGED, 0)),
                int(status_counts.get(STATUS_MODIFIED, 0)),
                int(status_counts.get(STATUS_NEW, 0)),
                int(status_counts.get(STATUS_MISSING_PROTECTED, 0)),
                round(float(sub["monthly_amount_usd"].sum()), 2),
            ]
            ws.row_dimensions[curr_row].height = 20
            for col_idx, val in enumerate(row_values, start=1):
                cell = ws.cell(row=curr_row, column=col_idx, value=val)
                cell.border = self._border
                if idx % 2 == 1:
                    cell.fill = self._zebra_fill
                if col_idx == 1:
                    cell.font = self._font(bold=True, color=COLOR_NAVY)
                elif col_idx == 7:
                    cell.font = self._font(bold=True)
                    cell.number_format = CURRENCY_FMT
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.font = self._font()
                    cell.number_format = INTEGER_FMT
                    cell.alignment = Alignment(horizontal="right", vertical="center")
            curr_row += 1

        # Regional TOTAL row
        total_values = [
            "TOTAL",
            int(len(master_df)),
            int(rec_m["unchanged_count"]),
            int(rec_m["modified_count"]),
            int(rec_m["new_count"]),
            int(rec_m["missing_protected_count"]),
            rec_m["reconciled_total_usd"],
        ]
        ws.row_dimensions[curr_row].height = 22
        for col_idx, val in enumerate(total_values, start=1):
            cell = ws.cell(row=curr_row, column=col_idx, value=val)
            cell.fill = self._section_fill
            cell.border = _bottom_accent_border(COLOR_NAVY)
            cell.font = self._font(bold=True, color=COLOR_NAVY)
            if col_idx == 7:
                cell.number_format = CURRENCY_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx > 1:
                cell.number_format = INTEGER_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")

        self._autofit_columns(ws, min_width=14, max_width=44, padding=4)
        ws.column_dimensions["D"].width = 4  # Visual spacer between left/right blocks

    def _build_reconciled_master(
        self,
        ws: Worksheet,
        master_df: pd.DataFrame,
    ) -> None:
        """Populate the ``Reconciled_Master`` worksheet with status highlighting."""
        columns = list(master_df.columns)
        ws.append(columns)
        self._style_table_header(ws, row_idx=1, col_count=len(columns), start_col=1)

        amount_col_idx = columns.index("monthly_amount_usd") + 1 if "monthly_amount_usd" in columns else -1
        status_col_idx = (
            columns.index("_reconciliation_status") + 1
            if "_reconciliation_status" in columns
            else -1
        )

        for row_idx, rec in enumerate(master_df.to_dict(orient="records"), start=2):
            status = str(rec.get("_reconciliation_status", ""))
            row_fill = self._status_fills.get(status)
            if row_fill is None and row_idx % 2 == 1:
                row_fill = self._zebra_fill

            for col_idx, col_name in enumerate(columns, start=1):
                val = _excel_safe(rec.get(col_name))
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.border = self._border
                if row_fill is not None:
                    cell.fill = row_fill

                if col_idx == amount_col_idx and isinstance(val, (int, float)):
                    cell.number_format = CURRENCY_FMT
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.font = self._font()
                elif col_idx == status_col_idx:
                    text_color = self._status_text_colors.get(status, COLOR_DARK_TEXT)
                    cell.font = self._font(bold=True, color=text_color)
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.font = self._font()

        ws.freeze_panes = "A2"
        last_col = get_column_letter(max(1, len(columns)))
        ws.auto_filter.ref = f"A1:{last_col}{max(1, len(master_df) + 1)}"
        self._autofit_columns(ws, min_width=12, max_width=42, padding=3)

    def _build_qa_quarantine(
        self,
        ws: Worksheet,
        quarantine_df: pd.DataFrame,
    ) -> None:
        """Populate the ``QA_Quarantine`` worksheet highlighting failed QA rules."""
        columns = list(quarantine_df.columns)
        ws.append(columns)
        self._style_table_header(ws, row_idx=1, col_count=len(columns), start_col=1)

        amount_col_idx = columns.index("monthly_amount_usd") + 1 if "monthly_amount_usd" in columns else -1
        err_count_col_idx = columns.index("_qa_error_count") + 1 if "_qa_error_count" in columns else -1
        err_reason_col_idx = columns.index("_qa_error_reasons") + 1 if "_qa_error_reasons" in columns else -1
        error_fill = PatternFill(
            start_color=FILL_RED_SOFT,
            end_color=FILL_RED_SOFT,
            fill_type="solid",
        )

        for row_idx, rec in enumerate(quarantine_df.to_dict(orient="records"), start=2):
            for col_idx, col_name in enumerate(columns, start=1):
                val = _excel_safe(rec.get(col_name))
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.border = self._border

                if col_idx in (err_count_col_idx, err_reason_col_idx):
                    cell.fill = error_fill
                    cell.font = self._font(bold=True, color=COLOR_RED)
                    if col_idx == err_count_col_idx:
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    if row_idx % 2 == 1:
                        cell.fill = self._zebra_fill
                    if col_idx == amount_col_idx and isinstance(val, (int, float)):
                        cell.number_format = CURRENCY_FMT
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                        cell.font = self._font(
                            bold=val <= 0,
                            color=COLOR_RED if val <= 0 else COLOR_DARK_TEXT,
                        )
                    else:
                        cell.font = self._font()

        ws.freeze_panes = "A2"
        last_col = get_column_letter(max(1, len(columns)))
        ws.auto_filter.ref = f"A1:{last_col}{max(1, len(quarantine_df) + 1)}"
        self._autofit_columns(ws, min_width=12, max_width=52, padding=3)

    def _build_field_changelog(
        self,
        ws: Worksheet,
        changelog_df: pd.DataFrame,
    ) -> None:
        """Populate the ``Field_Changelog`` worksheet with signed USD formatting."""
        columns = list(changelog_df.columns)
        ws.append(columns)
        self._style_table_header(ws, row_idx=1, col_count=len(columns), start_col=1)

        delta_col_idx = columns.index("amount_delta_usd") + 1 if "amount_delta_usd" in columns else -1

        for row_idx, rec in enumerate(changelog_df.to_dict(orient="records"), start=2):
            for col_idx, col_name in enumerate(columns, start=1):
                val = _excel_safe(rec.get(col_name))
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.border = self._border
                if row_idx % 2 == 1:
                    cell.fill = self._zebra_fill

                if col_idx == delta_col_idx and isinstance(val, (int, float)):
                    cell.number_format = SIGNED_CURRENCY_FMT
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    delta_color = COLOR_GREEN if val >= 0 else COLOR_RED
                    cell.font = self._font(bold=True, color=delta_color)
                elif col_name == "field_changed":
                    cell.font = self._font(bold=True, color=COLOR_NAVY)
                else:
                    cell.font = self._font()

        ws.freeze_panes = "A2"
        last_col = get_column_letter(max(1, len(columns)))
        ws.auto_filter.ref = f"A1:{last_col}{max(1, len(changelog_df) + 1)}"
        self._autofit_columns(ws, min_width=14, max_width=40, padding=3)

    def build_workbook(
        self,
        qa_result: QAResult,
        reconciliation_result: ReconciliationResult,
        report_date: str | None = None,
    ) -> openpyxl.Workbook:
        """Assemble the 4-sheet executive openpyxl Workbook.

        Args:
            qa_result: Output from ``DataQualityValidator.validate``.
            reconciliation_result: Output from ``DataReconciler.reconcile``.
            report_date: Optional display timestamp for the report banner.

        Returns:
            Fully formatted ``openpyxl.Workbook`` ready to save or stream.
        """
        timestamp = report_date or datetime.now().strftime("%Y-%m-%d %H:%M")

        wb = openpyxl.Workbook()
        ws_summary = wb.active
        self._build_executive_summary(
            ws=ws_summary,
            qa_result=qa_result,
            rec_result=reconciliation_result,
            report_timestamp=timestamp,
        )

        ws_master = wb.create_sheet(title="Reconciled_Master")
        self._build_reconciled_master(ws_master, reconciliation_result.reconciled_master_df)

        ws_quarantine = wb.create_sheet(title="QA_Quarantine")
        self._build_qa_quarantine(ws_quarantine, qa_result.quarantine_df)

        ws_changelog = wb.create_sheet(title="Field_Changelog")
        self._build_field_changelog(ws_changelog, reconciliation_result.changelog_df)

        return wb

    def build_bytes(
        self,
        qa_result: QAResult,
        reconciliation_result: ReconciliationResult,
        report_date: str | None = None,
    ) -> io.BytesIO:
        """Render the executive report to an in-memory ``BytesIO`` buffer.

        Args:
            qa_result: Output from ``DataQualityValidator.validate``.
            reconciliation_result: Output from ``DataReconciler.reconcile``.
            report_date: Optional display timestamp for the report banner.

        Returns:
            Rewound ``io.BytesIO`` stream containing the ``.xlsx`` binary payload.
        """
        wb = self.build_workbook(
            qa_result=qa_result,
            reconciliation_result=reconciliation_result,
            report_date=report_date,
        )
        buffer = io.BytesIO()
        wb.save(buffer)
        buffer.seek(0)
        return buffer

    def save_report(
        self,
        qa_result: QAResult,
        reconciliation_result: ReconciliationResult,
        output_path: str | Path | None = None,
        report_date: str | None = None,
    ) -> Path:
        """Write the executive Excel report to disk.

        Args:
            qa_result: Output from ``DataQualityValidator.validate``.
            reconciliation_result: Output from ``DataReconciler.reconcile``.
            output_path: Destination ``.xlsx`` path. Defaults to
                ``<project_root>/data/processed/reconciled_executive_report.xlsx``.
            report_date: Optional display timestamp for the report banner.

        Returns:
            Resolved ``Path`` of the generated Excel workbook.
        """
        if output_path is None:
            project_root = Path(__file__).resolve().parent.parent
            destination = project_root / "data" / "processed" / "reconciled_executive_report.xlsx"
        else:
            destination = Path(output_path)

        destination.parent.mkdir(parents=True, exist_ok=True)
        wb = self.build_workbook(
            qa_result=qa_result,
            reconciliation_result=reconciliation_result,
            report_date=report_date,
        )
        wb.save(destination)
        return destination


if __name__ == "__main__":
    from src.excel_parser import SmartExcelParser
    from src.qa_validator import DataQualityValidator
    from src.reconciler import DataReconciler

    project_root = Path(__file__).resolve().parent.parent
    raw_dir = project_root / "data" / "raw"
    master_v1_path = raw_dir / "master_v1.xlsx"
    v2_files = sorted(raw_dir.glob("*_v2.xlsx"))

    if not master_v1_path.exists() or not v2_files:
        raise SystemExit(
            f"Raw input files missing in {raw_dir}. Run 'python src/data_generator.py' first."
        )

    parser = SmartExcelParser()
    v1_parsed = parser.parse_file(master_v1_path)
    v2_consolidated, _ = parser.parse_files(v2_files)

    qa_res = DataQualityValidator().validate(v2_consolidated)
    rec_res = DataReconciler().reconcile(
        v1_df=v1_parsed.df,
        v2_clean_df=qa_res.clean_df,
        v2_quarantine_df=qa_res.quarantine_df,
    )

    builder = ExecutiveReportBuilder()
    report_path = builder.save_report(qa_res, rec_res)
    in_memory = builder.build_bytes(qa_res, rec_res)

    wb_check = openpyxl.load_workbook(report_path, read_only=True)
    sheet_list = wb_check.sheetnames
    wb_check.close()

    size_bytes = report_path.stat().st_size
    print("=== DataGuard-Reconciler Executive Excel Report Generated ===")
    print(f"Output file      : {report_path}")
    print(f"File size        : {size_bytes:,} bytes ({size_bytes / 1024:.2f} KB)")
    print(f"BytesIO payload  : {len(in_memory.getvalue()):,} bytes")
    print(f"Sheets created ({len(sheet_list)}): {sheet_list}")
    print(
        f"Row summary      : Reconciled_Master={len(rec_res.reconciled_master_df)}, "
        f"QA_Quarantine={len(qa_res.quarantine_df)}, "
        f"Field_Changelog={len(rec_res.changelog_df)}"
    )
