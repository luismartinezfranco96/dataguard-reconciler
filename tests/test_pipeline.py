"""Unit and integration test suite for the DataGuard-Reconciler core pipeline.

Validates:
1. ``SmartExcelParser`` (displaced headers, multi-sheet selection, alias
   normalization, key-value metadata extraction, TOTAL removal, currency parsing).
2. ``DataQualityValidator`` (all five business/Pandera QA rules, multi-rule
   accumulation, and spotless ``clean_df`` guarantee).
3. ``DataReconciler`` (deterministic SHA-256 hashing, status conservation laws,
   anti-deletion protection for omitted vs. quarantined IDs, financial balance).
4. ``ExecutiveReportBuilder`` (in-memory ``BytesIO`` workbook integrity and
   four-sheet executive layout).
"""

from __future__ import annotations

import sys
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
import pytest

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src import (
    DataQualityValidator,
    DataReconciler,
    ExecutiveReportBuilder,
    QAResult,
    ReconciliationResult,
    STANDARD_COLUMNS,
    SmartExcelParser,
)
from src.data_generator import generate_all_datasets
from src.reconciler import (
    REASON_OMITTED,
    REASON_QUARANTINED,
    STATUS_MISSING_PROTECTED,
)


@pytest.fixture(scope="module")
def raw_dataset_dir(tmp_path_factory: pytest.TempPathFactory) -> Path:
    """Generate a fresh, isolated deterministic dataset (seed=42) for tests."""
    out_dir = tmp_path_factory.mktemp("raw_data")
    generate_all_datasets(output_dir=out_dir, seed=42)
    return out_dir


@pytest.fixture(scope="module")
def parsed_pipeline_inputs(
    raw_dataset_dir: Path,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Parse master_v1 and consolidated regional v2 workbooks once per module."""
    parser = SmartExcelParser()
    v1_df = parser.parse_file(raw_dataset_dir / "master_v1.xlsx").df
    v2_files = sorted(raw_dataset_dir.glob("*_v2.xlsx"))
    v2_df, _ = parser.parse_files(v2_files)
    return v1_df, v2_df


@pytest.fixture(scope="module")
def qa_result(parsed_pipeline_inputs: tuple[pd.DataFrame, pd.DataFrame]) -> QAResult:
    """Run DataQualityValidator over the consolidated v2 DataFrame."""
    _, v2_df = parsed_pipeline_inputs
    return DataQualityValidator().validate(v2_df)


@pytest.fixture(scope="module")
def reconciliation_result(
    parsed_pipeline_inputs: tuple[pd.DataFrame, pd.DataFrame],
    qa_result: QAResult,
) -> ReconciliationResult:
    """Run DataReconciler comparing v1 baseline against validated v2 data."""
    v1_df, _ = parsed_pipeline_inputs
    return DataReconciler().reconcile(
        v1_df=v1_df,
        v2_clean_df=qa_result.clean_df,
        v2_quarantine_df=qa_result.quarantine_df,
    )


def test_parser_displaced_headers_and_currency_normalization(
    raw_dataset_dir: Path,
) -> None:
    """Verify displaced header detection (row 6, col C) and currency float parsing."""
    parser = SmartExcelParser()
    result = parser.parse_file(raw_dataset_dir / "sede_norte_v2.xlsx")

    assert result.source_sheet == "Reporte_Norte"
    assert (result.header_row, result.header_col) == (6, 3)
    assert result.rows_detected == 187
    assert list(result.df.columns) == list(STANDARD_COLUMNS) + [
        "_source_file",
        "_source_sheet",
    ]
    assert result.df["monthly_amount_usd"].dtype == "float64"
    # Raw currency string "$ 2,639.36" injected with seed=42 must parse cleanly to float
    assert 2639.36 in set(result.df["monthly_amount_usd"].round(2))
    assert result.df["monthly_amount_usd"].apply(lambda v: isinstance(v, str)).sum() == 0


def test_parser_multisheet_selection_and_alias_normalization(
    raw_dataset_dir: Path,
) -> None:
    """Verify automatic data-sheet selection and Spanish column alias normalization."""
    parser = SmartExcelParser()
    result = parser.parse_file(raw_dataset_dir / "sede_centro_v2.xlsx")

    assert result.source_sheet == "Datos_Operativos"
    assert (result.header_row, result.header_col) == (1, 1)
    assert result.rows_detected == 194
    assert result.metadata == {}
    for col in STANDARD_COLUMNS:
        assert col in result.df.columns
    assert (result.df["_source_sheet"] == "Datos_Operativos").all()


def test_parser_metadata_extraction_and_total_row_removal(
    raw_dataset_dir: Path,
) -> None:
    """Verify key-value metadata extraction and trailing TOTAL summary row removal."""
    parser = SmartExcelParser()
    result = parser.parse_file(raw_dataset_dir / "sede_sur_v2.xlsx")

    assert result.source_sheet == "Consolidado_Sur"
    assert (result.header_row, result.header_col) == (7, 1)
    assert result.rows_detected == 182
    assert result.summary_rows_removed == 1
    assert result.metadata == {
        "Sede": "Sur",
        "Responsable": "Carlos Mendoza",
        "Corte": "2026-11-30",
        "Moneda": "USD",
    }
    assert not result.df["contract_id"].astype(str).str.upper().str.contains("TOTAL").any()


def test_qa_validator_catches_all_five_rules_and_leaves_clean_df_error_free(
    qa_result: QAResult,
) -> None:
    """Verify all five seeded QA/QC anomaly rules are quarantined and clean_df passes."""
    metrics = qa_result.metrics
    assert metrics["total_rows"] == 563
    assert metrics["clean_rows"] == 518
    assert metrics["quarantine_rows"] == 45
    assert metrics["quality_pct"] == pytest.approx(92.01, abs=0.01)

    expected_rules = {
        "duplicate_contract_id": 16,
        "missing_approval_over_5000": 8,
        "invalid_category": 7,
        "invalid_start_date": 7,
        "negative_amount": 7,
    }
    assert metrics["errors_by_rule"] == expected_rules
    assert {"_qa_error_count", "_qa_error_reasons"}.issubset(qa_result.quarantine_df.columns)
    assert (qa_result.quarantine_df["_qa_error_count"] >= 1).all()

    # Re-validating clean_df must yield zero quarantined records
    recheck = DataQualityValidator().validate(qa_result.clean_df)
    assert recheck.metrics["quarantine_rows"] == 0
    assert recheck.metrics["quality_pct"] == 100.0


def test_qa_validator_accumulates_multiple_errors_per_row() -> None:
    """Verify a row failing multiple rules reports all failure reasons deterministically."""
    sample_df = pd.DataFrame(
        [
            {
                "contract_id": "CTR-9901",
                "region": "Norte",
                "vendor_name": "Acme Logistics Corp",
                "category": "Otros_No_Valido",
                "start_date": "31/02/2026",
                "monthly_amount_usd": -250.0,
                "status": "Active",
                "approval_code": "APP-2026-1001",
                "cost_center": "CC-100",
                "last_updated": "2026-11-30",
            },
            {
                "contract_id": "CTR-9902",
                "region": "Centro",
                "vendor_name": "NovaTech Solutions",
                "category": "IT_Services",
                "start_date": "2026-06-15",
                "monthly_amount_usd": 7500.0,
                "status": "Active",
                "approval_code": None,
                "cost_center": "CC-200",
                "last_updated": "2026-11-30",
            },
        ]
    )

    result = DataQualityValidator().validate(sample_df)
    assert len(result.clean_df) == 0
    assert len(result.quarantine_df) == 2

    row0_reasons = result.quarantine_df.loc[0, "_qa_error_reasons"]
    assert result.quarantine_df.loc[0, "_qa_error_count"] == 3
    assert row0_reasons == "invalid_category; invalid_start_date; negative_amount"

    assert result.quarantine_df.loc[1, "_qa_error_count"] == 1
    assert result.quarantine_df.loc[1, "_qa_error_reasons"] == "missing_approval_over_5000"


def test_reconciler_deterministic_hashing_ignores_operational_metadata() -> None:
    """Verify SHA-256 row hashing ignores metadata/NaN differences and catches business edits."""
    reconciler = DataReconciler()
    base_df = pd.DataFrame(
        [
            {
                "contract_id": "CTR-0001",
                "region": "Norte",
                "vendor_name": "Acme Logistics Corp",
                "category": "Logistics",
                "start_date": "2025-01-10",
                "monthly_amount_usd": 4500,
                "status": "Active",
                "approval_code": None,
                "cost_center": "CC-100",
                "last_updated": "2026-10-31",
                "_source_file": "master_v1.xlsx",
                "_source_sheet": "Contracts",
            },
            {
                "contract_id": "CTR-0001",
                "region": "Norte",
                "vendor_name": "Acme Logistics Corp ",
                "category": "Logistics",
                "start_date": "2025-01-10",
                "monthly_amount_usd": 4500.00,
                "status": "Active",
                "approval_code": np.nan,
                "cost_center": "CC-100",
                "last_updated": "2026-11-30",
                "_source_file": "sede_norte_v2.xlsx",
                "_source_sheet": "Reporte_Norte",
            },
            {
                "contract_id": "CTR-0001",
                "region": "Norte",
                "vendor_name": "Acme Logistics Corp",
                "category": "Logistics",
                "start_date": "2025-01-10",
                "monthly_amount_usd": 4500.01,
                "status": "Active",
                "approval_code": None,
                "cost_center": "CC-100",
                "last_updated": "2026-11-30",
                "_source_file": "sede_norte_v2.xlsx",
                "_source_sheet": "Reporte_Norte",
            },
        ]
    )

    hashes = reconciler.compute_row_hashes(base_df)
    assert len(hashes.iloc[0]) == 64
    assert hashes.iloc[0] == hashes.iloc[1]
    assert hashes.iloc[0] != hashes.iloc[2]


def test_reconciler_counts_antideletion_and_financial_balance(
    parsed_pipeline_inputs: tuple[pd.DataFrame, pd.DataFrame],
    qa_result: QAResult,
    reconciliation_result: ReconciliationResult,
) -> None:
    """Verify reconciliation count invariants, anti-deletion protection, and exact USD math."""
    v1_df, _ = parsed_pipeline_inputs
    metrics = reconciliation_result.summary_metrics
    master_df = reconciliation_result.reconciled_master_df
    changelog_df = reconciliation_result.changelog_df

    # Row conservation laws
    assert (
        metrics["unchanged_count"]
        + metrics["modified_count"]
        + metrics["missing_protected_count"]
        == len(v1_df)
    )
    assert (
        metrics["unchanged_count"] + metrics["modified_count"] + metrics["new_count"]
        == len(qa_result.clean_df)
    )
    assert len(master_df) == len(v1_df) + metrics["new_count"] == 580

    # Anti-deletion protection distinguishes omitted vs. quarantined v1 records
    protected_df = master_df[master_df["_reconciliation_status"] == STATUS_MISSING_PROTECTED]
    assert len(protected_df) == 62
    assert (protected_df["_missing_reason"] == REASON_OMITTED).sum() == 25
    assert (protected_df["_missing_reason"] == REASON_QUARANTINED).sum() == 37
    assert set(v1_df["contract_id"]).issubset(set(master_df["contract_id"]))

    # Exact financial accounting identities
    assert metrics["net_reconciled_delta_usd"] == pytest.approx(
        round(metrics["new_contracts_delta_usd"] + metrics["modified_contracts_delta_usd"], 2),
        abs=1e-6,
    )
    assert metrics["reconciled_total_usd"] == pytest.approx(
        round(metrics["v1_total_usd"] + metrics["net_reconciled_delta_usd"], 2),
        abs=1e-6,
    )
    assert metrics["reconciled_total_usd"] == pytest.approx(
        round(metrics["v2_clean_total_usd"] + metrics["protected_contracts_usd"], 2),
        abs=1e-6,
    )

    # Changelog amount deltas match modified_contracts_delta_usd
    assert len(changelog_df) == 85
    assert changelog_df["amount_delta_usd"].dropna().sum() == pytest.approx(
        metrics["modified_contracts_delta_usd"],
        abs=1e-6,
    )


def test_executive_report_builder_bytes_and_worksheets(
    qa_result: QAResult,
    reconciliation_result: ReconciliationResult,
) -> None:
    """Verify ExecutiveReportBuilder outputs a non-empty 4-sheet workbook in memory."""
    buffer = ExecutiveReportBuilder().build_bytes(
        qa_result=qa_result,
        reconciliation_result=reconciliation_result,
    )
    payload = buffer.getvalue()
    assert len(payload) > 0

    wb = openpyxl.load_workbook(buffer)
    try:
        assert wb.sheetnames == [
            "Executive_Summary",
            "Reconciled_Master",
            "QA_Quarantine",
            "Field_Changelog",
        ]
        assert wb["Reconciled_Master"].max_row == 581  # header + 580 rows
        assert wb["QA_Quarantine"].max_row == 46       # header + 45 rows
        assert wb["Field_Changelog"].max_row == 86     # header + 85 rows
        assert wb["Reconciled_Master"].freeze_panes == "A2"
        assert wb["Reconciled_Master"].cell(2, 6).number_format == "$#,##0.00"
    finally:
        wb.close()
