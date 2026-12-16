"""Deterministic SHA-256 historical reconciliation engine for DataGuard-Reconciler.

Compares a prior baseline snapshot (v1) against validated current-month data
(v2 clean) using normalized business-column hashing, enforces anti-deletion
protection for missing/quarantined records, builds a field-level audit
changelog, and computes exact USD financial variance metrics.
"""

from __future__ import annotations

import hashlib
import json
import sys
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Sequence

import numpy as np
import pandas as pd

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from src.config import BUSINESS_HASH_COLUMNS, STANDARD_COLUMNS

NUMERIC_HASH_COLUMNS: frozenset[str] = frozenset({"monthly_amount_usd"})

CHANGELOG_COLUMNS: tuple[str, ...] = (
    "contract_id",
    "region",
    "field_changed",
    "old_value",
    "new_value",
    "amount_delta_usd",
)

STATUS_UNCHANGED: str = "UNCHANGED"
STATUS_MODIFIED: str = "MODIFIED"
STATUS_NEW: str = "NEW"
STATUS_MISSING_PROTECTED: str = "MISSING_PROTECTED"

REASON_OMITTED: str = "omitted_in_v2"
REASON_QUARANTINED: str = "held_in_qa_quarantine"


@dataclass
class ReconciliationResult:
    """Structured output returned by ``DataReconciler.reconcile``."""

    reconciled_master_df: pd.DataFrame
    changelog_df: pd.DataFrame
    summary_metrics: dict[str, Any]


def _is_missing(value: Any) -> bool:
    """Return True if value is None, NaN/NA, or whitespace-only string."""
    if value is None:
        return True
    if isinstance(value, str):
        return not value.strip()
    try:
        return bool(pd.isna(value))
    except (TypeError, ValueError):
        return False


def _normalize_for_hash(value: Any, col_name: str) -> str:
    """Normalize a single field value into a canonical string for SHA-256 hashing."""
    if _is_missing(value):
        return ""

    if col_name in NUMERIC_HASH_COLUMNS:
        numeric = float(value)
        if numeric == 0.0:
            numeric = 0.0  # Normalize -0.0 to 0.0
        return f"{numeric:.2f}"

    if isinstance(value, (datetime, pd.Timestamp)):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()

    return str(value).strip()


def _format_changelog_value(value: Any, col_name: str) -> str | None:
    """Format a field value cleanly as string or None for ``changelog_df``."""
    normalized = _normalize_for_hash(value, col_name)
    return normalized if normalized != "" else None


class DataReconciler:
    """SHA-256 hash-based historical reconciler with anti-deletion protection.

    Tracks unchanged, modified, new, and missing-protected contracts between
    baseline v1 and validated v2 datasets while preserving complete field-level
    audit history and financial reconciliation metrics.
    """

    def __init__(
        self,
        key_column: str = "contract_id",
        hash_columns: Sequence[str] = BUSINESS_HASH_COLUMNS,
    ) -> None:
        """Initialize the reconciler with join key and hash column definitions.

        Args:
            key_column: Unique business primary key column (default ``contract_id``).
            hash_columns: Ordered business columns included in the SHA-256 row hash.
                Operational metadata columns (``last_updated``, ``_source_file``,
                ``_source_sheet``) are excluded by default.
        """
        self.key_column: str = key_column
        self.hash_columns: tuple[str, ...] = tuple(hash_columns)

    def _compute_single_hash(self, row: dict[str, Any]) -> str:
        """Compute deterministic SHA-256 hex digest for one record."""
        canonical_payload = [
            _normalize_for_hash(row.get(col), col) for col in self.hash_columns
        ]
        encoded = json.dumps(
            canonical_payload,
            ensure_ascii=False,
            separators=(",", ":"),
        ).encode("utf-8")
        return hashlib.sha256(encoded).hexdigest()

    def compute_row_hashes(self, df: pd.DataFrame) -> pd.Series:
        """Compute deterministic SHA-256 ``_row_hash`` values for a DataFrame.

        Args:
            df: DataFrame containing all configured ``hash_columns``.

        Returns:
            String Series of 64-character SHA-256 hexadecimal digests aligned to ``df.index``.
        """
        missing_cols = [col for col in self.hash_columns if col not in df.columns]
        if missing_cols:
            raise ValueError(f"DataFrame is missing required hash columns: {missing_cols}")

        if df.empty:
            return pd.Series(dtype="string", index=df.index)

        records = df[list(self.hash_columns)].to_dict(orient="records")
        hashes = [self._compute_single_hash(rec) for rec in records]
        return pd.Series(hashes, index=df.index, dtype="string")

    def _validate_input_keys(self, df: pd.DataFrame, label: str) -> None:
        """Ensure join keys are non-null and unique before reconciliation."""
        if self.key_column not in df.columns:
            raise ValueError(f"{label} is missing key column '{self.key_column}'.")
        if df[self.key_column].isna().any():
            raise ValueError(f"{label} contains null values in '{self.key_column}'.")
        if df[self.key_column].duplicated().any():
            raise ValueError(
                f"{label} contains duplicate '{self.key_column}' values. "
                "Run DataQualityValidator before reconciliation."
            )

    def reconcile(
        self,
        v1_df: pd.DataFrame,
        v2_clean_df: pd.DataFrame,
        v2_quarantine_df: pd.DataFrame | None = None,
    ) -> ReconciliationResult:
        """Reconcile baseline v1 contracts against validated v2 contracts.

        Args:
            v1_df: Parsed baseline snapshot (e.g. from ``master_v1.xlsx``).
            v2_clean_df: Validated current-month DataFrame (``QAResult.clean_df``).
            v2_quarantine_df: Optional quarantined DataFrame (``QAResult.quarantine_df``)
                used to distinguish ``held_in_qa_quarantine`` from ``omitted_in_v2``
                under the anti-deletion protection rule.

        Returns:
            ``ReconciliationResult`` containing ``reconciled_master_df``,
            ``changelog_df``, and ``summary_metrics``.
        """
        self._validate_input_keys(v1_df, "v1_df")
        self._validate_input_keys(v2_clean_df, "v2_clean_df")

        v1_work = v1_df.reset_index(drop=True).copy()
        v2_work = v2_clean_df.reset_index(drop=True).copy()

        v1_work["monthly_amount_usd"] = pd.to_numeric(
            v1_work["monthly_amount_usd"], errors="raise"
        ).astype(float)
        v2_work["monthly_amount_usd"] = pd.to_numeric(
            v2_work["monthly_amount_usd"], errors="raise"
        ).astype(float)

        v1_work["_row_hash"] = self.compute_row_hashes(v1_work)
        v2_work["_row_hash"] = self.compute_row_hashes(v2_work)

        quarantined_ids: set[str] = set()
        if v2_quarantine_df is not None and self.key_column in v2_quarantine_df.columns:
            valid_q_ids = v2_quarantine_df[self.key_column].dropna().astype(str).str.strip()
            quarantined_ids = {cid for cid in valid_q_ids if cid}

        v1_by_id: dict[str, dict[str, Any]] = {
            str(rec[self.key_column]).strip(): rec
            for rec in v1_work.to_dict(orient="records")
        }
        v2_by_id: dict[str, dict[str, Any]] = {
            str(rec[self.key_column]).strip(): rec
            for rec in v2_work.to_dict(orient="records")
        }

        all_ids = sorted(set(v1_by_id.keys()) | set(v2_by_id.keys()))
        compare_fields = [col for col in self.hash_columns if col != self.key_column]

        master_rows: list[dict[str, Any]] = []
        changelog_rows: list[dict[str, Any]] = []

        counts = {
            STATUS_UNCHANGED: 0,
            STATUS_MODIFIED: 0,
            STATUS_NEW: 0,
            STATUS_MISSING_PROTECTED: 0,
            REASON_OMITTED: 0,
            REASON_QUARANTINED: 0,
        }

        new_contracts_delta_usd = 0.0
        modified_contracts_delta_usd = 0.0
        protected_omitted_usd = 0.0
        protected_quarantine_usd = 0.0

        for cid in all_ids:
            in_v1 = cid in v1_by_id
            in_v2 = cid in v2_by_id

            if in_v1 and in_v2:
                rec_v1 = v1_by_id[cid]
                rec_v2 = dict(v2_by_id[cid])
                if rec_v1["_row_hash"] == rec_v2["_row_hash"]:
                    rec_v2["_reconciliation_status"] = STATUS_UNCHANGED
                    rec_v2["_missing_reason"] = None
                    counts[STATUS_UNCHANGED] += 1
                else:
                    rec_v2["_reconciliation_status"] = STATUS_MODIFIED
                    rec_v2["_missing_reason"] = None
                    counts[STATUS_MODIFIED] += 1

                    amt_delta = round(
                        float(rec_v2["monthly_amount_usd"]) - float(rec_v1["monthly_amount_usd"]),
                        2,
                    )
                    modified_contracts_delta_usd += amt_delta

                    for field in compare_fields:
                        old_norm = _normalize_for_hash(rec_v1.get(field), field)
                        new_norm = _normalize_for_hash(rec_v2.get(field), field)
                        if old_norm != new_norm:
                            field_amount_delta = (
                                amt_delta if field == "monthly_amount_usd" else np.nan
                            )
                            changelog_rows.append(
                                {
                                    "contract_id": cid,
                                    "region": rec_v2.get("region"),
                                    "field_changed": field,
                                    "old_value": _format_changelog_value(
                                        rec_v1.get(field), field
                                    ),
                                    "new_value": _format_changelog_value(
                                        rec_v2.get(field), field
                                    ),
                                    "amount_delta_usd": field_amount_delta,
                                }
                            )
                master_rows.append(rec_v2)

            elif in_v2 and not in_v1:
                rec_v2 = dict(v2_by_id[cid])
                rec_v2["_reconciliation_status"] = STATUS_NEW
                rec_v2["_missing_reason"] = None
                counts[STATUS_NEW] += 1
                new_contracts_delta_usd += float(rec_v2["monthly_amount_usd"])
                master_rows.append(rec_v2)

            else:
                # Anti-deletion protection: preserve v1 record with explicit reason
                rec_v1 = dict(v1_by_id[cid])
                reason = REASON_QUARANTINED if cid in quarantined_ids else REASON_OMITTED
                rec_v1["_reconciliation_status"] = STATUS_MISSING_PROTECTED
                rec_v1["_missing_reason"] = reason
                counts[STATUS_MISSING_PROTECTED] += 1
                counts[reason] += 1

                amt_v1 = float(rec_v1["monthly_amount_usd"])
                if reason == REASON_QUARANTINED:
                    protected_quarantine_usd += amt_v1
                else:
                    protected_omitted_usd += amt_v1

                master_rows.append(rec_v1)

        base_cols = list(STANDARD_COLUMNS)
        trace_cols = [
            col
            for col in ("_source_file", "_source_sheet")
            if col in v1_work.columns or col in v2_work.columns
        ]
        reconcile_cols = ["_row_hash", "_reconciliation_status", "_missing_reason"]
        master_columns = base_cols + trace_cols + reconcile_cols

        reconciled_master_df = pd.DataFrame(master_rows, columns=master_columns)
        if not reconciled_master_df.empty:
            reconciled_master_df = reconciled_master_df.sort_values(
                by=self.key_column,
                kind="mergesort",
            ).reset_index(drop=True)

        changelog_df = pd.DataFrame(changelog_rows, columns=list(CHANGELOG_COLUMNS))
        if not changelog_df.empty:
            changelog_df = changelog_df.sort_values(
                by=["contract_id", "field_changed"],
                kind="mergesort",
            ).reset_index(drop=True)
            changelog_df["amount_delta_usd"] = pd.to_numeric(
                changelog_df["amount_delta_usd"],
                errors="coerce",
            )

        v1_total_usd = round(float(v1_work["monthly_amount_usd"].sum()), 2)
        v2_clean_total_usd = round(float(v2_work["monthly_amount_usd"].sum()), 2)
        reconciled_total_usd = round(
            float(reconciled_master_df["monthly_amount_usd"].sum())
            if not reconciled_master_df.empty
            else 0.0,
            2,
        )
        new_contracts_delta_usd = round(new_contracts_delta_usd, 2)
        modified_contracts_delta_usd = round(modified_contracts_delta_usd, 2)
        protected_omitted_usd = round(protected_omitted_usd, 2)
        protected_quarantine_usd = round(protected_quarantine_usd, 2)
        protected_contracts_usd = round(
            protected_omitted_usd + protected_quarantine_usd,
            2,
        )
        net_reconciled_delta_usd = round(reconciled_total_usd - v1_total_usd, 2)

        summary_metrics: dict[str, Any] = {
            "v1_rows": len(v1_work),
            "v2_clean_rows": len(v2_work),
            "reconciled_total_rows": len(reconciled_master_df),
            "unchanged_count": counts[STATUS_UNCHANGED],
            "modified_count": counts[STATUS_MODIFIED],
            "new_count": counts[STATUS_NEW],
            "missing_protected_count": counts[STATUS_MISSING_PROTECTED],
            "missing_omitted_count": counts[REASON_OMITTED],
            "missing_quarantine_count": counts[REASON_QUARANTINED],
            "changelog_entries_count": len(changelog_df),
            "v1_total_usd": v1_total_usd,
            "v2_clean_total_usd": v2_clean_total_usd,
            "reconciled_total_usd": reconciled_total_usd,
            "net_reconciled_delta_usd": net_reconciled_delta_usd,
            "new_contracts_delta_usd": new_contracts_delta_usd,
            "modified_contracts_delta_usd": modified_contracts_delta_usd,
            "protected_contracts_usd": protected_contracts_usd,
            "protected_omitted_usd": protected_omitted_usd,
            "protected_quarantine_usd": protected_quarantine_usd,
        }

        return ReconciliationResult(
            reconciled_master_df=reconciled_master_df,
            changelog_df=changelog_df,
            summary_metrics=summary_metrics,
        )


if __name__ == "__main__":
    from src.excel_parser import SmartExcelParser
    from src.qa_validator import DataQualityValidator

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

    qa_result = DataQualityValidator().validate(v2_consolidated)
    rec_result = DataReconciler().reconcile(
        v1_df=v1_parsed.df,
        v2_clean_df=qa_result.clean_df,
        v2_quarantine_df=qa_result.quarantine_df,
    )

    qa_m = qa_result.metrics
    rec_m = rec_result.summary_metrics

    print("=== 1. QA/QC Audit Summary (v2 Consolidated) ===")
    print(f"Total rows evaluated     : {qa_m['total_rows']}")
    print(f"Clean rows               : {qa_m['clean_rows']}")
    print(f"Quarantine rows          : {qa_m['quarantine_rows']}")
    print(f"Data quality rate        : {qa_m['quality_pct']:.2f}%")
    print("Errors by rule:")
    for rule, count in qa_m["errors_by_rule"].items():
        print(f"  - {rule:<28}: {count}")

    print("\n=== 2. Historical Reconciliation Summary (v1 vs v2 Clean) ===")
    print(f"Baseline v1 rows         : {rec_m['v1_rows']}")
    print(f"Validated v2 rows        : {rec_m['v2_clean_rows']}")
    print(f"Reconciled master rows   : {rec_m['reconciled_total_rows']}")
    print(f"  - UNCHANGED            : {rec_m['unchanged_count']}")
    print(f"  - MODIFIED             : {rec_m['modified_count']} ({rec_m['changelog_entries_count']} field changes)")
    print(f"  - NEW                  : {rec_m['new_count']}")
    print(f"  - MISSING_PROTECTED    : {rec_m['missing_protected_count']}")
    print(f"      * omitted_in_v2          : {rec_m['missing_omitted_count']}")
    print(f"      * held_in_qa_quarantine  : {rec_m['missing_quarantine_count']}")

    print("\n=== 3. Financial Impact Summary (USD / Month) ===")
    print(f"v1 baseline total        : ${rec_m['v1_total_usd']:>14,.2f}")
    print(f"v2 clean incoming total  : ${rec_m['v2_clean_total_usd']:>14,.2f}")
    print(f"Reconciled master total  : ${rec_m['reconciled_total_usd']:>14,.2f}")
    print(f"Net delta (Rec - v1)     : ${rec_m['net_reconciled_delta_usd']:>+14,.2f}")
    print(f"  - Delta from NEW       : ${rec_m['new_contracts_delta_usd']:>+14,.2f}")
    print(f"  - Delta from MODIFIED  : ${rec_m['modified_contracts_delta_usd']:>+14,.2f}")
    print(f"Protected anti-deletion  : ${rec_m['protected_contracts_usd']:>14,.2f}")
    print(f"  - Omitted in v2        : ${rec_m['protected_omitted_usd']:>14,.2f}")
    print(f"  - Held in QA quarantine: ${rec_m['protected_quarantine_usd']:>14,.2f}")

    pd.set_option("display.max_columns", None)
    pd.set_option("display.width", 220)

    print("\n=== 4. Quarantine Sample (first 5 rows) ===")
    q_cols = [
        "contract_id",
        "region",
        "category",
        "start_date",
        "monthly_amount_usd",
        "approval_code",
        "_source_file",
        "_qa_error_count",
        "_qa_error_reasons",
    ]
    print(qa_result.quarantine_df[q_cols].head(5).to_string(index=False))

    print("\n=== 5. Field-Level Changelog Sample (first 5 rows) ===")
    print(rec_result.changelog_df.head(5).to_string(index=False))
