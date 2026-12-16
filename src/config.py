"""Centralized schema and domain configuration for DataGuard-Reconciler.

Serves as the single source of truth for canonical column definitions,
valid categorical domains, business thresholds, and hashing rules shared
across synthetic data generation, Excel ingestion, QA/QC validation, and
historical reconciliation.
"""

from __future__ import annotations

STANDARD_COLUMNS: tuple[str, ...] = (
    "contract_id",
    "region",
    "vendor_name",
    "category",
    "start_date",
    "monthly_amount_usd",
    "status",
    "approval_code",
    "cost_center",
    "last_updated",
)

VALID_REGIONS: tuple[str, ...] = ("Norte", "Centro", "Sur")

VALID_CATEGORIES: tuple[str, ...] = (
    "IT_Services",
    "Facilities",
    "Logistics",
    "Security",
    "Consulting",
    "Telecom",
)

VALID_STATUSES: tuple[str, ...] = (
    "Active",
    "Pending_Renewal",
    "Suspended",
    "Closed",
)

VALID_COST_CENTERS: tuple[str, ...] = (
    "CC-100",
    "CC-200",
    "CC-300",
    "CC-400",
    "CC-500",
)

APPROVAL_THRESHOLD_USD: float = 5000.0
CONTRACT_ID_PATTERN: str = r"^CTR-\d{4,}$"
ISO_DATE_PATTERN: str = r"^\d{4}-\d{2}-\d{2}$"

HASH_EXCLUDED_COLUMNS: frozenset[str] = frozenset(
    {"last_updated", "_source_file", "_source_sheet"}
)

BUSINESS_HASH_COLUMNS: tuple[str, ...] = tuple(
    col for col in STANDARD_COLUMNS if col not in HASH_EXCLUDED_COLUMNS
)
