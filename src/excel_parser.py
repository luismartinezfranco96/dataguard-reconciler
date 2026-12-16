"""Intelligent heuristic Excel ingestion engine for DataGuard-Reconciler.

Provides ``SmartExcelParser`` to ingest heterogeneous, messy Excel workbooks
without hardcoding sheet names, header coordinates, or column spellings.
"""

from __future__ import annotations

import re
import sys
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any, Sequence

import openpyxl
import pandas as pd

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from src.config import STANDARD_COLUMNS

DEFAULT_COLUMN_ALIASES: dict[str, tuple[str, ...]] = {
    "contract_id": (
        "contract_id",
        "contract id",
        "id_contrato",
        "id contrato",
        "contrato_id",
        "nro_contrato",
        "numero_contrato",
        "contract_number",
        "contract_no",
        "contrato",
    ),
    "region": (
        "region",
        "sede",
        "zona",
        "territory",
        "branch",
        "site",
        "regional",
    ),
    "vendor_name": (
        "vendor_name",
        "vendor name",
        "vendor",
        "proveedor",
        "nombre_proveedor",
        "supplier",
        "supplier_name",
        "contratista",
    ),
    "category": (
        "category",
        "categoria",
        "service_category",
        "rubro",
        "tipo_servicio",
        "tipo",
    ),
    "start_date": (
        "start_date",
        "start date",
        "fecha_inicio",
        "fecha inicio",
        "fecha_de_inicio",
        "effective_date",
        "inicio",
    ),
    "monthly_amount_usd": (
        "monthly_amount_usd",
        "monthly amount usd",
        "monthly_amount",
        "monto_usd",
        "monto usd",
        "monto_mensual",
        "monto_mensual_usd",
        "monto",
        "amount_usd",
        "amount",
        "valor_mensual",
        "importe_usd",
    ),
    "status": (
        "status",
        "estado",
        "estatus",
        "contract_status",
        "estado_contrato",
        "situacion",
    ),
    "approval_code": (
        "approval_code",
        "approval code",
        "codigo_aprobacion",
        "cod_aprobacion",
        "codigo_de_aprobacion",
        "aprobacion",
        "approval_id",
    ),
    "cost_center": (
        "cost_center",
        "cost center",
        "centro_costo",
        "centro_de_costo",
        "centro_costos",
        "cost_centre",
        "cc",
    ),
    "last_updated": (
        "last_updated",
        "last updated",
        "ultima_actualizacion",
        "fecha_actualizacion",
        "updated_at",
        "modified_date",
        "actualizado",
    ),
}

CURRENCY_COLUMNS: frozenset[str] = frozenset({"monthly_amount_usd"})

_SUMMARY_KEYWORD_RE = re.compile(
    r"^(sub\s*total|gran\s*total|total(\s+general|\s+sede.*)?|totals?|resumen)$",
    re.IGNORECASE,
)

_CURRENCY_CLEAN_RE = re.compile(
    r"^\s*(?P<neg_paren>\()?\s*(?P<sign>[+-])?\s*"
    r"(?:US\$|USD|\$|EUR|€|£)?\s*(?P<sign_after>[+-])?\s*"
    r"(?P<num>\d{1,3}(?:,\d{3})*(?:\.\d+)?|\d+(?:\.\d+)?)\s*"
    r"(?:USD)?\s*(?P<close_paren>\))?\s*$",
    re.IGNORECASE,
)


@dataclass
class ParseResult:
    """Structured output returned when parsing a single Excel workbook."""

    df: pd.DataFrame
    source_file: str
    source_sheet: str
    header_row: int
    header_col: int
    metadata: dict[str, Any] = field(default_factory=dict)
    rows_detected: int = 0
    summary_rows_removed: int = 0


@dataclass(frozen=True)
class _HeaderDetection:
    """Internal representation of a detected header location in a worksheet."""

    row_idx: int
    start_col: int
    end_col: int
    matched_count: int
    col_mapping: dict[int, str]


def _normalize_token(value: Any) -> str:
    """Normalize a header token by stripping accents, casing, and punctuation."""
    if value is None:
        return ""
    text = str(value).strip()
    if not text:
        return ""
    decomposed = unicodedata.normalize("NFKD", text)
    ascii_text = "".join(ch for ch in decomposed if not unicodedata.combining(ch))
    lowered = ascii_text.lower()
    normalized = re.sub(r"[\s\-/\.]+", "_", lowered)
    return normalized.strip("_")


def _is_empty_cell(value: Any) -> bool:
    """Return True if a cell value is None or whitespace-only text."""
    if value is None:
        return True
    if isinstance(value, str) and not value.strip():
        return True
    return False


def _clean_scalar(value: Any) -> Any:
    """Normalize whitespace on strings and format Excel date/datetime values."""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, str):
        stripped = value.strip()
        return stripped if stripped else None
    return value


def _standardize_currency(value: Any) -> Any:
    """Convert formatted currency strings (e.g. ``'$ 4,500.00'``) to floats.

    Preserves negative values and non-numeric strings so downstream QA/QC
    validators can inspect logical anomalies untouched.
    """
    if value is None or isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return float(value)
    if not isinstance(value, str):
        return value

    stripped = value.strip()
    if not stripped:
        return None

    match = _CURRENCY_CLEAN_RE.match(stripped)
    if not match:
        return stripped

    has_open = match.group("neg_paren") is not None
    has_close = match.group("close_paren") is not None
    if has_open != has_close:
        return stripped

    sign = match.group("sign") or match.group("sign_after") or ""
    number_str = match.group("num").replace(",", "")
    parsed = float(number_str)
    if has_open or sign == "-":
        parsed = -abs(parsed)
    return parsed


class SmartExcelParser:
    """Heuristic parser for messy, non-standardized operational Excel workbooks.

    Detects the primary tabular worksheet, locates displaced headers via an
    extensible alias dictionary, extracts optional top-level key-value metadata,
    normalizes column names to the canonical schema, performs structural cleanup,
    and attaches source traceability columns.
    """

    def __init__(
        self,
        standard_columns: Sequence[str] = STANDARD_COLUMNS,
        column_aliases: dict[str, Sequence[str]] | None = None,
        min_header_matches: int = 4,
        max_scan_rows: int = 50,
    ) -> None:
        """Initialize the parser with schema expectations and alias rules.

        Args:
            standard_columns: Ordered canonical column names for output frames.
            column_aliases: Mapping of canonical column names to accepted aliases.
            min_header_matches: Minimum distinct canonical columns required to
                recognize a row as a valid table header.
            max_scan_rows: Maximum top rows inspected per sheet for header search.
        """
        self.standard_columns: tuple[str, ...] = tuple(standard_columns)
        aliases_source = column_aliases if column_aliases is not None else DEFAULT_COLUMN_ALIASES
        self.min_header_matches: int = min(min_header_matches, len(self.standard_columns))
        self.max_scan_rows: int = max_scan_rows
        self._alias_lookup: dict[str, str] = self._build_alias_lookup(aliases_source)

    def _build_alias_lookup(
        self,
        column_aliases: dict[str, Sequence[str]],
    ) -> dict[str, str]:
        """Build a normalized alias -> canonical column lookup dictionary."""
        lookup: dict[str, str] = {}
        for canonical in self.standard_columns:
            lookup[_normalize_token(canonical)] = canonical
        for canonical, aliases in column_aliases.items():
            lookup[_normalize_token(canonical)] = canonical
            for alias in aliases:
                token = _normalize_token(alias)
                if token:
                    lookup[token] = canonical
        return lookup

    def _detect_header(self, grid: list[tuple[Any, ...]]) -> _HeaderDetection | None:
        """Heuristically locate the header row and column span in a 2D sheet grid."""
        best_candidate: _HeaderDetection | None = None
        best_score: tuple[int, int, int] = (-1, -1, 0)

        scan_limit = min(len(grid), self.max_scan_rows)
        for row_idx in range(scan_limit):
            row = grid[row_idx]
            col_mapping: dict[int, str] = {}
            seen_canonical: set[str] = set()
            non_empty_cols: list[int] = []

            for col_idx, cell_val in enumerate(row):
                if _is_empty_cell(cell_val):
                    continue
                non_empty_cols.append(col_idx)
                token = _normalize_token(cell_val)
                canonical = self._alias_lookup.get(token)
                if canonical and canonical not in seen_canonical:
                    col_mapping[col_idx] = canonical
                    seen_canonical.add(canonical)

            matched_count = len(seen_canonical)
            if matched_count < self.min_header_matches:
                continue

            matched_cols = sorted(col_mapping.keys())
            start_col = matched_cols[0]
            end_col = matched_cols[-1]
            # Extend boundaries if adjacent non-empty headers sit inside the same block
            for col_idx in non_empty_cols:
                if col_idx < start_col:
                    start_col = min(start_col, col_idx)
                elif col_idx > end_col:
                    end_col = max(end_col, col_idx)

            score = (matched_count, len(non_empty_cols), -row_idx)
            if score > best_score:
                best_score = score
                best_candidate = _HeaderDetection(
                    row_idx=row_idx,
                    start_col=start_col,
                    end_col=end_col,
                    matched_count=matched_count,
                    col_mapping=col_mapping,
                )

        return best_candidate

    def _score_sheet(
        self,
        grid: list[tuple[Any, ...]],
    ) -> tuple[float, _HeaderDetection | None]:
        """Score a worksheet by header alignment and tabular data density."""
        if not grid:
            return 0.0, None

        header = self._detect_header(grid)
        if header is None:
            return 0.0, None

        data_rows = grid[header.row_idx + 1 :]
        table_width = max(1, header.end_col - header.start_col + 1)

        tabular_row_count = 0
        non_empty_cells = 0
        total_cells = 0

        for row in data_rows:
            slice_vals = row[header.start_col : header.end_col + 1]
            populated = sum(1 for val in slice_vals if not _is_empty_cell(val))
            if populated > 0:
                total_cells += table_width
                non_empty_cells += populated
            if populated >= 2:
                tabular_row_count += 1

        density = (non_empty_cells / total_cells) if total_cells > 0 else 0.0
        # Prioritize sheets with real tabular rows over empty template sheets
        score = (
            header.matched_count * 1000.0
            + tabular_row_count * 10.0
            + density * 100.0
        )
        return score, header

    def _extract_metadata(
        self,
        grid: list[tuple[Any, ...]],
        header_row_idx: int,
    ) -> dict[str, Any]:
        """Extract key-value metadata blocks located above the detected header row."""
        metadata: dict[str, Any] = {}
        for row in grid[:header_row_idx]:
            non_empty = [
                (col_idx, _clean_scalar(val))
                for col_idx, val in enumerate(row)
                if not _is_empty_cell(val)
            ]
            if len(non_empty) != 2:
                continue

            (col_k, raw_key), (col_v, raw_val) = non_empty
            if col_v != col_k + 1:
                continue
            if not isinstance(raw_key, str):
                continue

            clean_key = raw_key.strip().rstrip(":").strip()
            if not clean_key or len(clean_key) > 40:
                continue

            metadata[clean_key] = raw_val

        return metadata

    def _is_summary_row(self, row_record: dict[str, Any]) -> bool:
        """Detect trailing or embedded TOTAL / SUBTOTAL summary rows."""
        has_summary_label = False
        populated_non_currency = 0

        for col, val in row_record.items():
            if val is None:
                continue
            if col not in CURRENCY_COLUMNS:
                populated_non_currency += 1
            if isinstance(val, str):
                candidate = val.strip().rstrip(":-").strip()
                if _SUMMARY_KEYWORD_RE.match(candidate):
                    has_summary_label = True

        # Guard against real rows (e.g. a vendor name containing "Total") by
        # requiring sparse non-currency metadata columns alongside the keyword.
        return has_summary_label and populated_non_currency <= 2

    def parse_file(self, file_path: str | Path) -> ParseResult:
        """Parse a single Excel workbook into a normalized DataFrame with traceability.

        Args:
            file_path: Path to the target ``.xlsx`` workbook.

        Returns:
            ``ParseResult`` containing the standardized DataFrame, detected
            sheet/header coordinates, extracted metadata, and row statistics.

        Raises:
            FileNotFoundError: If ``file_path`` does not exist.
            ValueError: If no worksheet with a recognizable tabular schema is found.
        """
        path = Path(file_path)
        if not path.exists():
            raise FileNotFoundError(f"Excel file not found: {path}")

        wb = openpyxl.load_workbook(path, data_only=True)
        try:
            best_sheet_name: str | None = None
            best_grid: list[tuple[Any, ...]] = []
            best_header: _HeaderDetection | None = None
            best_score: float = 0.0

            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                grid = list(ws.iter_rows(values_only=True))
                score, header = self._score_sheet(grid)
                if header is not None and score > best_score:
                    best_score = score
                    best_sheet_name = sheet_name
                    best_grid = grid
                    best_header = header
        finally:
            wb.close()

        if best_sheet_name is None or best_header is None:
            raise ValueError(
                f"No tabular data sheet with at least {self.min_header_matches} "
                f"recognized columns found in '{path.name}'."
            )

        metadata = self._extract_metadata(best_grid, best_header.row_idx)

        # Resolve column indices to canonical names (preserving unknown headers if any)
        header_row_vals = best_grid[best_header.row_idx]
        index_to_name: dict[int, str] = {}
        for col_idx in range(best_header.start_col, best_header.end_col + 1):
            if col_idx in best_header.col_mapping:
                index_to_name[col_idx] = best_header.col_mapping[col_idx]
            elif col_idx < len(header_row_vals) and not _is_empty_cell(header_row_vals[col_idx]):
                raw_name = _normalize_token(header_row_vals[col_idx])
                if raw_name and raw_name not in index_to_name.values():
                    index_to_name[col_idx] = raw_name

        cleaned_records: list[dict[str, Any]] = []
        summary_rows_removed = 0

        for raw_row in best_grid[best_header.row_idx + 1 :]:
            record: dict[str, Any] = {}
            all_empty = True

            for col_idx, col_name in index_to_name.items():
                raw_val = raw_row[col_idx] if col_idx < len(raw_row) else None
                cleaned_val = _clean_scalar(raw_val)
                if cleaned_val is not None:
                    all_empty = False
                if col_name in CURRENCY_COLUMNS:
                    cleaned_val = _standardize_currency(cleaned_val)
                record[col_name] = cleaned_val

            if all_empty:
                continue

            if self._is_summary_row(record):
                summary_rows_removed += 1
                continue

            # Ensure all canonical schema columns exist in every row
            ordered_record: dict[str, Any] = {
                col: record.get(col) for col in self.standard_columns
            }
            for extra_col, extra_val in record.items():
                if extra_col not in ordered_record:
                    ordered_record[extra_col] = extra_val

            ordered_record["_source_file"] = path.name
            ordered_record["_source_sheet"] = best_sheet_name
            cleaned_records.append(ordered_record)

        output_columns = list(self.standard_columns) + [
            col
            for col in index_to_name.values()
            if col not in self.standard_columns
        ] + ["_source_file", "_source_sheet"]

        df = pd.DataFrame(cleaned_records, columns=output_columns)

        return ParseResult(
            df=df,
            source_file=path.name,
            source_sheet=best_sheet_name,
            header_row=best_header.row_idx + 1,
            header_col=best_header.start_col + 1,
            metadata=metadata,
            rows_detected=len(df),
            summary_rows_removed=summary_rows_removed,
        )

    def parse_files(
        self,
        file_paths: Sequence[str | Path],
    ) -> tuple[pd.DataFrame, list[ParseResult]]:
        """Parse and vertically consolidate multiple Excel files into one DataFrame.

        Args:
            file_paths: Ordered sequence of Excel workbook paths to ingest.

        Returns:
            Tuple of ``(consolidated_df, per_file_results)``.
        """
        results = [self.parse_file(path) for path in file_paths]
        if not results:
            empty_cols = list(self.standard_columns) + ["_source_file", "_source_sheet"]
            return pd.DataFrame(columns=empty_cols), []

        consolidated_df = pd.concat(
            [res.df for res in results],
            ignore_index=True,
        )
        return consolidated_df, results


if __name__ == "__main__":
    project_root = Path(__file__).resolve().parent.parent
    raw_dir = project_root / "data" / "raw"
    v2_files = sorted(raw_dir.glob("*_v2.xlsx"))

    if not v2_files:
        raise SystemExit(
            f"No '*_v2.xlsx' files found in {raw_dir}. Run 'python src/data_generator.py' first."
        )

    parser = SmartExcelParser()
    consolidated_df, file_results = parser.parse_files(v2_files)

    print("=== DataGuard-Reconciler SmartExcelParser Summary ===")
    for res in file_results:
        print(
            f"\nFile: {res.source_file} | Sheet: '{res.source_sheet}' "
            f"| Header at (row={res.header_row}, col={res.header_col})"
        )
        print(
            f"  Rows detected       : {res.rows_detected} "
            f"(summary rows removed: {res.summary_rows_removed})"
        )
        print(f"  Extracted metadata  : {res.metadata if res.metadata else '{}'}")

    print("\n=== Consolidated v2 DataFrame ===")
    print(f"Total consolidated rows : {len(consolidated_df)}")
    print(f"Resulting columns ({len(consolidated_df.columns)}): {list(consolidated_df.columns)}")
    print("\nSample (first 5 rows):")
    pd.set_option("display.max_columns", None)
    pd.set_option("display.width", 200)
    print(consolidated_df.head(5).to_string(index=False))
