"""Data quality (QA/QC) auditing engine for DataGuard-Reconciler.

Uses Pandera ``DataFrameSchema`` with lazy validation and explicit business
rules to partition ingested contract records into ``clean_df`` (valid) and
``quarantine_df`` (rejected with per-row error counts and human-readable
failure reasons).
"""

from __future__ import annotations

import sys
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Sequence

import numpy as np
import pandas as pd
import pandera.pandas as pa

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from src.config import (
    APPROVAL_THRESHOLD_USD,
    CONTRACT_ID_PATTERN,
    ISO_DATE_PATTERN,
    STANDARD_COLUMNS,
    VALID_CATEGORIES,
    VALID_COST_CENTERS,
    VALID_REGIONS,
    VALID_STATUSES,
)

RULE_ORDER: tuple[str, ...] = (
    "missing_contract_id",
    "invalid_contract_id_format",
    "duplicate_contract_id",
    "invalid_region",
    "missing_vendor_name",
    "invalid_category",
    "invalid_start_date",
    "missing_amount",
    "non_numeric_amount",
    "negative_amount",
    "zero_amount",
    "invalid_status",
    "invalid_cost_center",
    "invalid_last_updated",
    "missing_approval_over_5000",
)


@dataclass
class QAResult:
    """Structured output returned by ``DataQualityValidator.validate``."""

    clean_df: pd.DataFrame
    quarantine_df: pd.DataFrame
    metrics: dict[str, Any]


def _is_present_text(series: pd.Series) -> pd.Series:
    """Return boolean mask of values that are non-null and non-blank."""
    return series.notna() & (series.astype(str).str.strip() != "")


def _is_valid_iso_date(series: pd.Series) -> pd.Series:
    """Validate strict ``YYYY-MM-DD`` format and real calendar date parseability."""
    present = _is_present_text(series)
    stripped = series.where(present, "").astype(str).str.strip()
    matches_format = stripped.str.match(ISO_DATE_PATTERN)
    parsed = pd.to_datetime(
        stripped.where(matches_format, None),
        format="%Y-%m-%d",
        errors="coerce",
    )
    return present & matches_format & parsed.notna()


def _parse_finite_numeric(series: pd.Series) -> pd.Series:
    """Convert series to numeric floats, coercing non-finite values to NaN."""
    numeric = pd.to_numeric(series, errors="coerce")
    return numeric.where(np.isfinite(numeric), np.nan)


class DataQualityValidator:
    """Pandera-backed QA/QC auditor separating valid and quarantined contracts.

    Evaluates schema, domain, date, uniqueness, numeric positivity, and
    cross-column approval governance rules in lazy mode so every failing rule
    on every row is captured without halting on the first error.
    """

    def __init__(
        self,
        valid_regions: Sequence[str] = VALID_REGIONS,
        valid_categories: Sequence[str] = VALID_CATEGORIES,
        valid_statuses: Sequence[str] = VALID_STATUSES,
        valid_cost_centers: Sequence[str] = VALID_COST_CENTERS,
        approval_threshold_usd: float = APPROVAL_THRESHOLD_USD,
        contract_id_pattern: str = CONTRACT_ID_PATTERN,
    ) -> None:
        """Initialize the validator with domain vocabularies and thresholds.

        Args:
            valid_regions: Allowed region names.
            valid_categories: Allowed service category names.
            valid_statuses: Allowed contract status values.
            valid_cost_centers: Allowed cost center identifiers.
            approval_threshold_usd: Monthly USD threshold above which
                ``approval_code`` becomes mandatory.
            contract_id_pattern: Regular expression defining valid contract IDs.
        """
        self.valid_regions: tuple[str, ...] = tuple(valid_regions)
        self.valid_categories: tuple[str, ...] = tuple(valid_categories)
        self.valid_statuses: tuple[str, ...] = tuple(valid_statuses)
        self.valid_cost_centers: tuple[str, ...] = tuple(valid_cost_centers)
        self.approval_threshold_usd: float = float(approval_threshold_usd)
        self.contract_id_pattern: str = contract_id_pattern
        self.schema: pa.DataFrameSchema = self._build_schema()

    def _build_schema(self) -> pa.DataFrameSchema:
        """Construct the Pandera ``DataFrameSchema`` encoding all QA/QC rules."""
        pattern = self.contract_id_pattern
        regions = self.valid_regions
        categories = self.valid_categories
        statuses = self.valid_statuses
        cost_centers = self.valid_cost_centers
        threshold = self.approval_threshold_usd

        def _check_contract_id_format(s: pd.Series) -> pd.Series:
            present = _is_present_text(s)
            stripped = s.where(present, "").astype(str).str.strip()
            return (~present) | stripped.str.match(pattern)

        def _check_contract_id_unique(s: pd.Series) -> pd.Series:
            present = _is_present_text(s)
            stripped = s.where(present, None)
            if present.any():
                stripped = stripped.where(~present, stripped.astype(str).str.strip())
            is_dup = present & stripped.duplicated(keep=False)
            return ~is_dup

        def _check_amount_numeric(s: pd.Series) -> pd.Series:
            present = _is_present_text(s)
            numeric = _parse_finite_numeric(s)
            return (~present) | numeric.notna()

        def _check_amount_not_negative(s: pd.Series) -> pd.Series:
            numeric = _parse_finite_numeric(s)
            return numeric.isna() | (numeric >= 0.0)

        def _check_amount_not_zero(s: pd.Series) -> pd.Series:
            numeric = _parse_finite_numeric(s)
            return numeric.isna() | (numeric != 0.0)

        def _check_approval_over_threshold(df: pd.DataFrame) -> pd.Series:
            numeric_amount = _parse_finite_numeric(df["monthly_amount_usd"])
            missing_approval = ~_is_present_text(df["approval_code"])
            return ~((numeric_amount > threshold) & missing_approval)

        return pa.DataFrameSchema(
            columns={
                "contract_id": pa.Column(
                    nullable=True,
                    checks=[
                        pa.Check(
                            _is_present_text,
                            name="missing_contract_id",
                            ignore_na=False,
                        ),
                        pa.Check(
                            _check_contract_id_format,
                            name="invalid_contract_id_format",
                            ignore_na=False,
                        ),
                        pa.Check(
                            _check_contract_id_unique,
                            name="duplicate_contract_id",
                            ignore_na=False,
                        ),
                    ],
                ),
                "region": pa.Column(
                    nullable=True,
                    checks=[
                        pa.Check(
                            lambda s: s.isin(regions),
                            name="invalid_region",
                            ignore_na=False,
                        ),
                    ],
                ),
                "vendor_name": pa.Column(
                    nullable=True,
                    checks=[
                        pa.Check(
                            _is_present_text,
                            name="missing_vendor_name",
                            ignore_na=False,
                        ),
                    ],
                ),
                "category": pa.Column(
                    nullable=True,
                    checks=[
                        pa.Check(
                            lambda s: s.isin(categories),
                            name="invalid_category",
                            ignore_na=False,
                        ),
                    ],
                ),
                "start_date": pa.Column(
                    nullable=True,
                    checks=[
                        pa.Check(
                            _is_valid_iso_date,
                            name="invalid_start_date",
                            ignore_na=False,
                        ),
                    ],
                ),
                "monthly_amount_usd": pa.Column(
                    nullable=True,
                    checks=[
                        pa.Check(
                            _is_present_text,
                            name="missing_amount",
                            ignore_na=False,
                        ),
                        pa.Check(
                            _check_amount_numeric,
                            name="non_numeric_amount",
                            ignore_na=False,
                        ),
                        pa.Check(
                            _check_amount_not_negative,
                            name="negative_amount",
                            ignore_na=False,
                        ),
                        pa.Check(
                            _check_amount_not_zero,
                            name="zero_amount",
                            ignore_na=False,
                        ),
                    ],
                ),
                "status": pa.Column(
                    nullable=True,
                    checks=[
                        pa.Check(
                            lambda s: s.isin(statuses),
                            name="invalid_status",
                            ignore_na=False,
                        ),
                    ],
                ),
                "approval_code": pa.Column(nullable=True),
                "cost_center": pa.Column(
                    nullable=True,
                    checks=[
                        pa.Check(
                            lambda s: s.isin(cost_centers),
                            name="invalid_cost_center",
                            ignore_na=False,
                        ),
                    ],
                ),
                "last_updated": pa.Column(
                    nullable=True,
                    checks=[
                        pa.Check(
                            _is_valid_iso_date,
                            name="invalid_last_updated",
                            ignore_na=False,
                        ),
                    ],
                ),
            },
            checks=[
                pa.Check(
                    _check_approval_over_threshold,
                    name="missing_approval_over_5000",
                ),
            ],
            strict=False,
        )

    @staticmethod
    def _sort_rules(rules: set[str]) -> list[str]:
        """Sort rule identifiers deterministically according to ``RULE_ORDER``."""
        order_index = {rule: idx for idx, rule in enumerate(RULE_ORDER)}
        return sorted(rules, key=lambda rule: (order_index.get(rule, len(RULE_ORDER)), rule))

    def validate(self, df: pd.DataFrame) -> QAResult:
        """Audit an ingested contracts DataFrame and split into clean vs. quarantine.

        Args:
            df: Consolidated DataFrame containing at least ``STANDARD_COLUMNS``.

        Returns:
            ``QAResult`` with ``clean_df``, ``quarantine_df``, and ``metrics``.

        Raises:
            ValueError: If any required standard column is missing from ``df``.
        """
        missing_cols = [col for col in STANDARD_COLUMNS if col not in df.columns]
        if missing_cols:
            raise ValueError(f"Input DataFrame is missing required columns: {missing_cols}")

        working_df = df.reset_index(drop=True).copy()
        total_rows = len(working_df)

        if total_rows == 0:
            quarantine_empty = working_df.copy()
            quarantine_empty["_qa_error_count"] = pd.Series(dtype="int64")
            quarantine_empty["_qa_error_reasons"] = pd.Series(dtype="string")
            return QAResult(
                clean_df=working_df,
                quarantine_df=quarantine_empty,
                metrics={
                    "total_rows": 0,
                    "clean_rows": 0,
                    "quarantine_rows": 0,
                    "quality_pct": 100.0,
                    "errors_by_rule": {},
                },
            )

        row_errors: dict[int, set[str]] = {}
        try:
            self.schema.validate(working_df, lazy=True)
        except pa.errors.SchemaErrors as exc:
            failure_cases = exc.failure_cases
            for row_idx, check_name in zip(
                failure_cases["index"],
                failure_cases["check"],
            ):
                if pd.isna(row_idx):
                    continue
                idx_int = int(row_idx)
                rule_name = str(check_name)
                row_errors.setdefault(idx_int, set()).add(rule_name)

        quarantine_indices = sorted(row_errors.keys())
        quarantine_mask = working_df.index.isin(quarantine_indices)

        clean_df = working_df.loc[~quarantine_mask].reset_index(drop=True).copy()
        if not clean_df.empty:
            clean_df["monthly_amount_usd"] = pd.to_numeric(
                clean_df["monthly_amount_usd"],
                errors="raise",
            ).astype(float)
            # Post-condition check guaranteeing 100% Pandera contract compliance
            self.schema.validate(clean_df)

        quarantine_df = working_df.loc[quarantine_mask].copy()
        if quarantine_df.empty:
            quarantine_df["_qa_error_count"] = pd.Series(dtype="int64")
            quarantine_df["_qa_error_reasons"] = pd.Series(dtype="string")
        else:
            sorted_reasons = [self._sort_rules(row_errors[idx]) for idx in quarantine_df.index]
            quarantine_df["_qa_error_count"] = [len(reasons) for reasons in sorted_reasons]
            quarantine_df["_qa_error_reasons"] = ["; ".join(reasons) for reasons in sorted_reasons]
            quarantine_df = quarantine_df.reset_index(drop=True)

        rule_counter: Counter[str] = Counter()
        for rules in row_errors.values():
            for rule in rules:
                rule_counter[rule] += 1

        errors_by_rule = dict(
            sorted(rule_counter.items(), key=lambda item: (-item[1], item[0]))
        )

        clean_rows = len(clean_df)
        quarantine_rows = len(quarantine_df)
        quality_pct = round((clean_rows / total_rows) * 100.0, 2)

        metrics: dict[str, Any] = {
            "total_rows": total_rows,
            "clean_rows": clean_rows,
            "quarantine_rows": quarantine_rows,
            "quality_pct": quality_pct,
            "errors_by_rule": errors_by_rule,
        }

        return QAResult(
            clean_df=clean_df,
            quarantine_df=quarantine_df,
            metrics=metrics,
        )


if __name__ == "__main__":
    from src.excel_parser import SmartExcelParser

    project_root = Path(__file__).resolve().parent.parent
    v2_files = sorted((project_root / "data" / "raw").glob("*_v2.xlsx"))
    if not v2_files:
        raise SystemExit("No '*_v2.xlsx' files found. Run 'python src/data_generator.py' first.")

    consolidated_v2, _ = SmartExcelParser().parse_files(v2_files)
    qa_result = DataQualityValidator().validate(consolidated_v2)

    print("=== DataGuard-Reconciler QA/QC Audit Summary ===")
    print(f"Total rows evaluated : {qa_result.metrics['total_rows']}")
    print(f"Clean rows           : {qa_result.metrics['clean_rows']}")
    print(f"Quarantine rows      : {qa_result.metrics['quarantine_rows']}")
    print(f"Data quality rate    : {qa_result.metrics['quality_pct']:.2f}%")
    print("Errors by rule:")
    for rule, count in qa_result.metrics["errors_by_rule"].items():
        print(f"  - {rule}: {count}")

    print("\nQuarantine sample (first 5 rows):")
    pd.set_option("display.max_columns", None)
    pd.set_option("display.width", 220)
    sample_cols = [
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
    print(qa_result.quarantine_df[sample_cols].head(5).to_string(index=False))
