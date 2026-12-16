"""Synthetic operational contracts dataset generator for DataGuard-Reconciler.

Generates a 100% reproducible synthetic dataset (fixed seed = 42) consisting of:
1. ``data/raw/master_v1.xlsx``: Clean prior-month baseline snapshot (500 contracts).
2. Three deliberately messy regional Excel files for the current-month cutoff (v2):
   - ``data/raw/sede_norte_v2.xlsx``: Displaced headers (row 6, col C) with corporate titles.
   - ``data/raw/sede_centro_v2.xlsx``: Multi-sheet workbook with column aliases.
   - ``data/raw/sede_sur_v2.xlsx``: Key-value metadata block (A1:B4), table at row 7,
     and a trailing ``TOTAL`` summary row.
"""

from __future__ import annotations

import random
import re
import sys
from dataclasses import dataclass
from datetime import date, timedelta
from pathlib import Path
from typing import Any

import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from src.config import (
    APPROVAL_THRESHOLD_USD,
    STANDARD_COLUMNS,
    VALID_CATEGORIES,
    VALID_COST_CENTERS,
    VALID_REGIONS,
    VALID_STATUSES,
)

RANDOM_SEED: int = 42
V1_CONTRACT_COUNT: int = 500
V2_NEW_CONTRACTS_COUNT: int = 80
V1_CUTOFF_DATE: str = "2026-10-31"
V2_CUTOFF_DATE: str = "2026-11-30"

REGIONS: tuple[str, ...] = VALID_REGIONS
COST_CENTERS: tuple[str, ...] = VALID_COST_CENTERS

VENDORS: tuple[str, ...] = (
    "Acme Logistics Corp",
    "Andes Cloud Services",
    "Pacific Facilities S.A.",
    "NovaTech Solutions",
    "Global Security Group",
    "Delta Fleet Management",
    "Vertex Industrial Supplies",
    "Horizon Telecom",
    "Summit Energy Partners",
    "Atlas Maintenance Ltd",
    "Prime Catering Services",
    "CoreData Analytics",
    "Metro Cleaning Corp",
    "Vanguard Consulting",
    "Shield Cyber Defense",
)

CENTRO_COLUMN_ALIASES: dict[str, str] = {
    "contract_id": "ID_Contrato",
    "vendor_name": "Proveedor",
    "monthly_amount_usd": "Monto_USD",
    "status": "Estado",
}

MALFORMED_DATES: tuple[str, ...] = (
    "31/02/2026",
    "2026-13-45",
    "fecha_invalida",
    "99/99/2025",
)


@dataclass(frozen=True)
class GenerationSummary:
    """Summary statistics produced by a synthetic dataset generation run."""

    v1_rows: int
    v2_total_rows: int
    intact_v1_rows: int
    modified_v1_rows: int
    deleted_v1_rows: int
    new_v2_rows: int
    qa_error_rows: int
    regional_counts: dict[str, int]
    output_files: tuple[Path, ...]


def _random_date_str(
    rng: np.random.Generator,
    start: date,
    end: date,
) -> str:
    """Return a reproducible ISO-8601 date string within ``[start, end]``."""
    delta_days = (end - start).days
    offset = int(rng.integers(0, delta_days + 1))
    return (start + timedelta(days=offset)).isoformat()


def _make_approval_code(rng: np.random.Generator) -> str:
    """Generate a valid approval code string."""
    number = int(rng.integers(1000, 9999))
    return f"APP-2026-{number}"


def _build_contract_record(
    contract_num: int,
    region: str,
    rng: np.random.Generator,
    start_min: date,
    start_max: date,
    last_updated: str,
) -> dict[str, Any]:
    """Create a single clean operational contract record."""
    amount = round(float(rng.uniform(750.0, 14500.0)), 2)
    status = str(rng.choice(VALID_STATUSES, p=[0.70, 0.15, 0.10, 0.05]))
    if amount > APPROVAL_THRESHOLD_USD:
        approval_code: str | None = _make_approval_code(rng)
    else:
        approval_code = _make_approval_code(rng) if float(rng.random()) < 0.35 else None

    return {
        "contract_id": f"CTR-{contract_num:04d}",
        "region": region,
        "vendor_name": str(rng.choice(VENDORS)),
        "category": str(rng.choice(VALID_CATEGORIES)),
        "start_date": _random_date_str(rng, start_min, start_max),
        "monthly_amount_usd": amount,
        "status": status,
        "approval_code": approval_code,
        "cost_center": str(rng.choice(COST_CENTERS)),
        "last_updated": last_updated,
    }


def generate_v1_records(
    count: int = V1_CONTRACT_COUNT,
    seed: int = RANDOM_SEED,
) -> list[dict[str, Any]]:
    """Generate the clean baseline (v1) contracts dataset.

    Args:
        count: Number of synthetic contracts to generate.
        seed: Random seed for full reproducibility.

    Returns:
        List of dictionaries following ``STANDARD_COLUMNS``.
    """
    random.seed(seed)
    np.random.seed(seed)
    rng = np.random.default_rng(seed)

    start_min = date(2023, 1, 1)
    start_max = date(2026, 9, 30)

    records: list[dict[str, Any]] = []
    for idx in range(1, count + 1):
        region = REGIONS[(idx - 1) % len(REGIONS)]
        record = _build_contract_record(
            contract_num=idx,
            region=region,
            rng=rng,
            start_min=start_min,
            start_max=start_max,
            last_updated=V1_CUTOFF_DATE,
        )
        records.append(record)

    return records


def _parse_numeric_amount(value: Any) -> float:
    """Extract numeric float from either a number or currency-formatted string."""
    if isinstance(value, (int, float)):
        return float(value)
    cleaned = re.sub(r"[^0-9.\-]", "", str(value))
    return float(cleaned) if cleaned else 0.0


def build_v2_records(
    v1_records: list[dict[str, Any]],
    new_count: int = V2_NEW_CONTRACTS_COUNT,
    seed: int = RANDOM_SEED,
) -> tuple[list[dict[str, Any]], dict[str, int]]:
    """Simulate current-month (v2) records with controlled mutations and QA errors.

    Partitioning over the 500 v1 records:
    - 70% (350 records): kept strictly intact.
    - 15% (75 records): business-modified (``monthly_amount_usd`` or ``status``).
    - 5% (25 records): deleted/omitted from v2.
    - 10% (50 records): retained as pool for deliberate QA/QC error injection.

    Additionally appends ``new_count`` (~80) new contracts and injects deliberate
    QA/QC anomalies across ~8% of the final v2 dataset.

    Args:
        v1_records: Baseline v1 contract records.
        new_count: Number of new contracts to add in v2.
        seed: Random seed for deterministic mutations.

    Returns:
        Tuple of ``(v2_records, stats_dict)``.
    """
    rng = np.random.default_rng(seed + 100)
    total_v1 = len(v1_records)

    n_deleted = round(total_v1 * 0.05)  # 25 (5%)
    n_modified = round(total_v1 * 0.15)  # 75 (15%)
    n_intact = round(total_v1 * 0.70)  # 350 (70%)

    permuted = rng.permutation(total_v1).tolist()
    deleted_idx = set(permuted[:n_deleted])
    modified_idx = set(permuted[n_deleted : n_deleted + n_modified])
    intact_idx = set(permuted[n_deleted + n_modified : n_deleted + n_modified + n_intact])
    qa_pool_idx = permuted[n_deleted + n_modified + n_intact :]  # 50 indices

    v2_records: list[dict[str, Any]] = []
    qa_pool_records: list[dict[str, Any]] = []

    for idx, rec in enumerate(v1_records):
        if idx in deleted_idx:
            continue

        cloned = dict(rec)
        if idx in modified_idx:
            mutation_kind = str(rng.choice(["amount", "status", "both"], p=[0.50, 0.35, 0.15]))
            if mutation_kind in ("amount", "both"):
                factor = float(rng.choice([rng.uniform(0.80, 0.94), rng.uniform(1.06, 1.25)]))
                new_amount = round(float(cloned["monthly_amount_usd"]) * factor, 2)
                cloned["monthly_amount_usd"] = new_amount
                if new_amount > APPROVAL_THRESHOLD_USD and not cloned["approval_code"]:
                    cloned["approval_code"] = _make_approval_code(rng)
            if mutation_kind in ("status", "both"):
                other_statuses = [s for s in VALID_STATUSES if s != cloned["status"]]
                cloned["status"] = str(rng.choice(other_statuses))
            cloned["last_updated"] = V2_CUTOFF_DATE
            v2_records.append(cloned)
        elif idx in intact_idx:
            v2_records.append(cloned)
        else:
            qa_pool_records.append(cloned)

    # Generate new contracts for v2
    new_start_min = date(2026, 11, 1)
    new_start_max = date(2026, 11, 28)
    for offset in range(1, new_count + 1):
        contract_num = total_v1 + offset
        region = REGIONS[(offset - 1) % len(REGIONS)]
        new_rec = _build_contract_record(
            contract_num=contract_num,
            region=region,
            rng=rng,
            start_min=new_start_min,
            start_max=new_start_max,
            last_updated=V2_CUTOFF_DATE,
        )
        v2_records.append(new_rec)

    # Inject deliberate QA/QC errors across ~8% of v2 records (~45 rows out of ~563)
    # Using the non-intact qa_pool_records keeps the 350 intact v1 rows strictly untouched.
    error_counts = {
        "duplicate_id": 8,
        "negative_amount": 7,
        "currency_string": 8,
        "invalid_category": 7,
        "malformed_date": 7,
        "missing_approval_high_amount": 8,
    }
    duplicate_rows: list[dict[str, Any]] = []
    cursor = 0

    # 1. Negative amounts
    for rec in qa_pool_records[cursor : cursor + error_counts["negative_amount"]]:
        rec["monthly_amount_usd"] = -abs(round(float(rec["monthly_amount_usd"]), 2))
        rec["last_updated"] = V2_CUTOFF_DATE
    cursor += error_counts["negative_amount"]

    # 2. Currency-formatted strings (e.g. "$ 4,500.00")
    for rec in qa_pool_records[cursor : cursor + error_counts["currency_string"]]:
        amt = float(rec["monthly_amount_usd"])
        if amt < 1000.0:
            amt = round(float(rng.uniform(1500.0, 4900.0)), 2)
        rec["monthly_amount_usd"] = f"$ {amt:,.2f}"
        rec["last_updated"] = V2_CUTOFF_DATE
    cursor += error_counts["currency_string"]

    # 3. Out-of-domain category ("Otros_No_Valido")
    for rec in qa_pool_records[cursor : cursor + error_counts["invalid_category"]]:
        rec["category"] = "Otros_No_Valido"
        rec["last_updated"] = V2_CUTOFF_DATE
    cursor += error_counts["invalid_category"]

    # 4. Malformed dates
    for i, rec in enumerate(qa_pool_records[cursor : cursor + error_counts["malformed_date"]]):
        rec["start_date"] = MALFORMED_DATES[i % len(MALFORMED_DATES)]
        rec["last_updated"] = V2_CUTOFF_DATE
    cursor += error_counts["malformed_date"]

    # 5. Amounts > 5000 without approval_code
    for rec in qa_pool_records[
        cursor : cursor + error_counts["missing_approval_high_amount"]
    ]:
        amt = float(rec["monthly_amount_usd"])
        if amt <= APPROVAL_THRESHOLD_USD:
            amt = round(float(rng.uniform(5500.0, 14000.0)), 2)
        rec["monthly_amount_usd"] = amt
        rec["approval_code"] = None
        rec["last_updated"] = V2_CUTOFF_DATE
    cursor += error_counts["missing_approval_high_amount"]

    # 6. Duplicate contract_id rows (appended to v2, staying within the same region)
    dup_source = qa_pool_records[cursor : cursor + error_counts["duplicate_id"]]
    for rec in dup_source:
        dup_copy = dict(rec)
        dup_copy["last_updated"] = V2_CUTOFF_DATE
        duplicate_rows.append(dup_copy)

    v2_records.extend(qa_pool_records)
    v2_records.extend(duplicate_rows)

    # Deterministically shuffle v2 records so error and normal rows are interleaved
    shuffle_order = rng.permutation(len(v2_records)).tolist()
    v2_records = [v2_records[i] for i in shuffle_order]

    stats = {
        "intact_v1_rows": n_intact,
        "modified_v1_rows": n_modified,
        "deleted_v1_rows": n_deleted,
        "new_v2_rows": new_count,
        "qa_error_rows": sum(error_counts.values()),
    }
    return v2_records, stats


def _style_header_row(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    row_idx: int,
    start_col: int,
    col_count: int,
) -> None:
    """Apply subtle professional header styling to a worksheet row."""
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    for offset in range(col_count):
        cell = ws.cell(row=row_idx, column=start_col + offset)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")


def export_master_v1(records: list[dict[str, Any]], output_path: Path) -> None:
    """Export clean baseline v1 contracts to ``master_v1.xlsx``."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Contracts"

    ws.append(list(STANDARD_COLUMNS))
    _style_header_row(ws, row_idx=1, start_col=1, col_count=len(STANDARD_COLUMNS))

    for rec in records:
        ws.append([rec[col] for col in STANDARD_COLUMNS])

    wb.save(output_path)


def export_sede_norte_v2(records: list[dict[str, Any]], output_path: Path) -> None:
    """Export Norte v2 records with displaced headers (row 6, column C) and corporate banner."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Reporte_Norte"

    # Corporate banner above the table (rows 2-4, starting at column C)
    ws.cell(row=2, column=3, value="DATAGUARD CORP — REPORTE OPERATIVO MENSUAL").font = Font(
        bold=True, size=13
    )
    ws.cell(
        row=3,
        column=3,
        value="Sede Norte | Consolidado de Contratos Vigentes — Corte Noviembre 2026",
    ).font = Font(italic=True, size=10)
    ws.cell(
        row=4,
        column=3,
        value="Documento de uso interno — Gerencia de Operaciones",
    ).font = Font(size=9, color="595959")

    # Headers starting at row 6, column C (index 3)
    header_row = 6
    start_col = 3
    for col_offset, col_name in enumerate(STANDARD_COLUMNS):
        ws.cell(row=header_row, column=start_col + col_offset, value=col_name)
    _style_header_row(ws, row_idx=header_row, start_col=start_col, col_count=len(STANDARD_COLUMNS))

    for row_offset, rec in enumerate(records, start=1):
        for col_offset, col_name in enumerate(STANDARD_COLUMNS):
            ws.cell(
                row=header_row + row_offset,
                column=start_col + col_offset,
                value=rec[col_name],
            )

    wb.save(output_path)


def export_sede_centro_v2(records: list[dict[str, Any]], output_path: Path) -> None:
    """Export Centro v2 records into a multi-sheet workbook with column aliases."""
    wb = openpyxl.Workbook()

    # Sheet 1: Instrucciones (low tabular density prose)
    ws_inst = wb.active
    ws_inst.title = "Instrucciones"
    instructions = [
        "GUIA DE DILIGENCIAMIENTO — REPORTE MENSUAL SEDE CENTRO",
        "",
        "1. No modifique la estructura de la pestaña Datos_Operativos.",
        "2. Reporte todos los contratos vigentes o cerrados durante el mes de corte.",
        "3. Los contratos con monto mensual superior a USD 5,000 requieren código de aprobación.",
        "4. Envíe este archivo consolidado antes del último día hábil del mes.",
    ]
    for row_idx, line in enumerate(instructions, start=1):
        cell = ws_inst.cell(row=row_idx, column=1, value=line)
        if row_idx == 1:
            cell.font = Font(bold=True, size=12)

    # Sheet 2: Datos_Operativos (actual data with aliased columns)
    ws_data = wb.create_sheet(title="Datos_Operativos")
    aliased_headers = [CENTRO_COLUMN_ALIASES.get(col, col) for col in STANDARD_COLUMNS]
    ws_data.append(aliased_headers)
    _style_header_row(ws_data, row_idx=1, start_col=1, col_count=len(STANDARD_COLUMNS))

    for rec in records:
        ws_data.append([rec[col] for col in STANDARD_COLUMNS])

    # Sheet 3: Hoja_Vacia (completely empty)
    wb.create_sheet(title="Hoja_Vacia")

    wb.save(output_path)


def export_sede_sur_v2(records: list[dict[str, Any]], output_path: Path) -> None:
    """Export Sur v2 records with A1:B4 key-value metadata, row-7 table, and TOTAL row."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Consolidado_Sur"

    # Key-value metadata block in columns A:B, rows 1-4
    metadata_pairs = [
        ("Sede", "Sur"),
        ("Responsable", "Carlos Mendoza"),
        ("Corte", V2_CUTOFF_DATE),
        ("Moneda", "USD"),
    ]
    for row_idx, (key, value) in enumerate(metadata_pairs, start=1):
        key_cell = ws.cell(row=row_idx, column=1, value=key)
        key_cell.font = Font(bold=True)
        ws.cell(row=row_idx, column=2, value=value)

    # Main table starting at row 7
    header_row = 7
    for col_idx, col_name in enumerate(STANDARD_COLUMNS, start=1):
        ws.cell(row=header_row, column=col_idx, value=col_name)
    _style_header_row(ws, row_idx=header_row, start_col=1, col_count=len(STANDARD_COLUMNS))

    for row_offset, rec in enumerate(records, start=1):
        for col_idx, col_name in enumerate(STANDARD_COLUMNS, start=1):
            ws.cell(row=header_row + row_offset, column=col_idx, value=rec[col_name])

    # Trailing summary row ("TOTAL") with sum of monthly amounts
    total_row_idx = header_row + len(records) + 1
    amount_col_idx = STANDARD_COLUMNS.index("monthly_amount_usd") + 1
    total_amount = round(
        sum(_parse_numeric_amount(rec["monthly_amount_usd"]) for rec in records),
        2,
    )

    label_cell = ws.cell(row=total_row_idx, column=1, value="TOTAL")
    label_cell.font = Font(bold=True)
    sum_cell = ws.cell(row=total_row_idx, column=amount_col_idx, value=total_amount)
    sum_cell.font = Font(bold=True)

    wb.save(output_path)


def generate_all_datasets(
    output_dir: Path | None = None,
    seed: int = RANDOM_SEED,
) -> GenerationSummary:
    """Generate master_v1 and the three messy regional v2 Excel files.

    Args:
        output_dir: Destination directory for generated ``.xlsx`` files. Defaults to
            ``<project_root>/data/raw``.
        seed: Fixed random seed ensuring 100% deterministic output.

    Returns:
        ``GenerationSummary`` detailing record counts and created file paths.
    """
    if output_dir is None:
        project_root = Path(__file__).resolve().parent.parent
        output_dir = project_root / "data" / "raw"

    output_dir.mkdir(parents=True, exist_ok=True)

    v1_records = generate_v1_records(count=V1_CONTRACT_COUNT, seed=seed)
    v2_records, stats = build_v2_records(
        v1_records=v1_records,
        new_count=V2_NEW_CONTRACTS_COUNT,
        seed=seed,
    )

    by_region: dict[str, list[dict[str, Any]]] = {region: [] for region in REGIONS}
    for rec in v2_records:
        by_region[str(rec["region"])].append(rec)

    master_v1_path = output_dir / "master_v1.xlsx"
    norte_v2_path = output_dir / "sede_norte_v2.xlsx"
    centro_v2_path = output_dir / "sede_centro_v2.xlsx"
    sur_v2_path = output_dir / "sede_sur_v2.xlsx"

    export_master_v1(v1_records, master_v1_path)
    export_sede_norte_v2(by_region["Norte"], norte_v2_path)
    export_sede_centro_v2(by_region["Centro"], centro_v2_path)
    export_sede_sur_v2(by_region["Sur"], sur_v2_path)

    return GenerationSummary(
        v1_rows=len(v1_records),
        v2_total_rows=len(v2_records),
        intact_v1_rows=stats["intact_v1_rows"],
        modified_v1_rows=stats["modified_v1_rows"],
        deleted_v1_rows=stats["deleted_v1_rows"],
        new_v2_rows=stats["new_v2_rows"],
        qa_error_rows=stats["qa_error_rows"],
        regional_counts={region: len(rows) for region, rows in by_region.items()},
        output_files=(master_v1_path, norte_v2_path, centro_v2_path, sur_v2_path),
    )


if __name__ == "__main__":
    summary = generate_all_datasets()
    print("=== DataGuard-Reconciler Synthetic Dataset Generation ===")
    print(f"Seed                     : {RANDOM_SEED}")
    print(f"master_v1.xlsx rows      : {summary.v1_rows}")
    print(f"v2 consolidated rows     : {summary.v2_total_rows}")
    print(
        f"  - Intact from v1       : {summary.intact_v1_rows} "
        f"({summary.intact_v1_rows / summary.v1_rows:.1%} of v1)"
    )
    print(
        f"  - Modified from v1     : {summary.modified_v1_rows} "
        f"({summary.modified_v1_rows / summary.v1_rows:.1%} of v1)"
    )
    print(
        f"  - Deleted from v1      : {summary.deleted_v1_rows} "
        f"({summary.deleted_v1_rows / summary.v1_rows:.1%} of v1)"
    )
    print(f"  - New in v2            : {summary.new_v2_rows}")
    print(
        f"  - QA/QC error rows     : {summary.qa_error_rows} "
        f"({summary.qa_error_rows / summary.v2_total_rows:.1%} of v2)"
    )
    print(f"Regional v2 breakdown    : {summary.regional_counts}")
    print("Generated files:")
    for path in summary.output_files:
        print(f"  - {path}")
