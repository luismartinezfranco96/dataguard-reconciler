# DataGuard-Reconciler

**Intelligent Excel Ingestion, Declarative QA/QC Auditing & Hash-Based Historical Contract Reconciliation Engine**

[![Python 3.11+](https://img.shields.io/badge/Python-3.11%2B-1B365D?style=flat-square&logo=python&logoColor=white)](https://www.python.org/)
[![Pandas](https://img.shields.io/badge/Pandas-Data%20Engineering-150458?style=flat-square&logo=pandas&logoColor=white)](https://pandas.pydata.org/)
[![Pandera](https://img.shields.io/badge/Pandera-Data%20Quality-2E7D32?style=flat-square)](https://pandera.readthedocs.io/)
[![OpenPyXL](https://img.shields.io/badge/OpenPyXL-Executive%20Excel-1B365D?style=flat-square)](https://openpyxl.readthedocs.io/)
[![Streamlit](https://img.shields.io/badge/Streamlit-Interactive%20BI-FF4B4B?style=flat-square&logo=streamlit&logoColor=white)](https://dataguard-reconciler.streamlit.app)
[![Pytest](https://img.shields.io/badge/Pytest-Verified%20Suite-0A9EDC?style=flat-square&logo=pytest&logoColor=white)](https://docs.pytest.org/)

🚀 **[Live Interactive Demo](https://dataguard-reconciler.streamlit.app)** — Try the built-in synthetic audit pipeline or upload your own Excel workbooks directly in the browser.

---

## Business Problem

In multi-site operational and finance teams, monthly contract closings still rely heavily on regional Excel spreadsheets submitted by independent business units. In practice, every branch sends workbooks with different layouts—displaced headers under corporate banners, inconsistent Spanish/English column aliases, decoy instruction or empty tabs, top key-value metadata blocks, trailing `"TOTAL"` summary rows, and string-formatted currencies (`"$ 4,500.00"`).

Consolidating these files manually or with brittle scripts introduces two critical financial and governance risks:
1. **Silent Data Corruption:** Duplicate contract IDs, negative amounts, out-of-domain categories, invalid calendar dates, or high-value contracts (`> $5,000/mo`) missing approval codes leak directly into executive reporting.
2. **Accidental Contract Deletion:** If a regional branch omits active contracts from its monthly export—or if malformed rows are dropped during validation—naive month-over-month overwrites erase active recurring obligations and distort financial variance reporting.

**DataGuard-Reconciler** solves both challenges end-to-end through heuristic Excel ingestion, Pandera-enforced quarantine isolation, deterministic SHA-256 diffing with anti-deletion protection, executive Excel reporting, and a self-contained Streamlit BI interface.

---

## Key Features

- **Smart Excel Parser (`src/excel_parser.py`):** Ingests heterogeneous workbooks without hardcoded sheet names or header coordinates. Automatically scores worksheets by header alignment and tabular density, locates displaced headers via an accent-insensitive alias dictionary, extracts top key-value metadata blocks, strips empty/summary (`TOTAL`/`SUBTOTAL`) rows, standardizes currency strings to floats, and appends `_source_file` / `_source_sheet` traceability.
- **Declarative QA/QC Quarantine (`src/qa_validator.py`):** Validates every consolidated record against a lazy **Pandera** `DataFrameSchema` plus cross-column governance rules (`monthly_amount_usd > 5000` requires `approval_code`). Splits data into 100% contract-compliant `clean_df` and an actionable `quarantine_df` enriched with `_qa_error_count` and deterministic `_qa_error_reasons`.
- **Deterministic SHA-256 Reconciler with Anti-Deletion Guard (`src/reconciler.py`):** Computes normalized business-column SHA-256 hashes (`_row_hash`) excluding operational metadata (`last_updated`, `_source_file`, `_source_sheet`) to eliminate false positives. Classifies contracts as `UNCHANGED`, `MODIFIED`, `NEW`, or `MISSING_PROTECTED`—preserving baseline v1 records with explicit `_missing_reason` (`omitted_in_v2` vs. `held_in_qa_quarantine`) while generating a field-level `changelog_df` and balanced USD variance metrics.
- **Executive Excel Report Builder (`src/report_builder.py`):** Generates a corporate-styled 4-sheet `.xlsx` deliverable (`Executive_Summary`, `Reconciled_Master`, `QA_Quarantine`, `Field_Changelog`) with frozen panes, auto-filters, currency formatting, status-coded row fills, and auto-fitted columns—both on disk and in-memory (`io.BytesIO`).
- **Interactive Streamlit & Plotly Dashboard (`app/dashboard.py`):** Corporate light-themed executive BI interface featuring a financial waterfall bridge, regional status breakdowns, QA rule diagnostics, searchable reconciled master explorer, CSV/Excel exports, and dual execution modes (**Built-in Demo Dataset** + **Custom Excel Uploads**).

---

## Architecture Diagram

```mermaid
flowchart LR
    A["Raw Messy Excels<br/>(master_v1 + regional *_v2)"] --> B["SmartExcelParser<br/>(Sheet, Header, Alias &amp; Metadata)"]
    B --> C["DataQualityValidator<br/>(Pandera Lazy Audit)"]
    C -->|"Clean Records (518)"| D["DataReconciler<br/>(SHA-256 Diffing &amp; Anti-Deletion)"]
    C -->|"Quarantine (45)"| Q["QA Quarantine<br/>(Error Reasons + Remediation)"]
    Q -.->|"Protected ID Lookup"| D
    D --> E["ExecutiveReportBuilder<br/>(4-Sheet Styled .xlsx)"]
    D --> F["Streamlit + Plotly BI<br/>(Interactive Executive Dashboard)"]
    Q --> E
    Q --> F
```

---

## Verified Demo Results

All results below are 100% reproducible via the built-in synthetic data generator (`RANDOM_SEED = 42`):

| Audit Dimension | Metric | Verified Value |
| :--- | :--- | ---: |
| **Ingestion** | Regional `v2` records consolidated (`Norte` 187 + `Centro` 194 + `Sur` 182) | **563 rows** |
| **QA/QC Governance** | Clean validated rows / Data Quality Rate | **518 rows (92.01%)** |
| **QA/QC Quarantine** | Rejected records isolated across 5 rules (16 duplicate IDs, 8 missing approvals > $5k, 7 invalid categories, 7 malformed dates, 7 negative amounts) | **45 rows (7.99%)** |
| **Historical Master** | Reconciled master portfolio (`363` unchanged, `75` modified / `85` field changes, `80` new, `62` missing-protected) | **580 contracts** |
| **Financial Baseline** | Prior-month `v1` baseline total (`500` contracts) | **$4,010,429.54 / mo** |
| **Financial Reconciled** | Reconciled master monthly total (`v1 + New + Modified`) | **$4,654,338.79 / mo** |
| **Net Financial Variance** | Net delta vs. `v1` (`+$640,945.07` new + `+$2,964.18` modified) | **+$643,909.25 / mo** |
| **Anti-Deletion Guard** | Capital protected from accidental deletion (`$203,124.61` across 25 omitted + `$293,728.89` across 37 quarantined) | **$496,853.50 / mo** |

---

## Quickstart

### 1. Clone & set up virtual environment

```bash
git clone https://github.com/luismartinezfranco96/dataguard-reconciler.git
cd dataguard-reconciler

python -m venv .venv
# Windows (PowerShell):
.\.venv\Scripts\Activate.ps1
# macOS / Linux:
# source .venv/bin/activate

pip install -r requirements.txt
```

### 2. Generate reproducible synthetic Excel datasets

```bash
python src/data_generator.py
```

### 3. Run the CLI reconciliation & executive Excel builder

```bash
python src/reconciler.py
python src/report_builder.py
```

### 4. Execute the unit test suite

```bash
pytest -v
```

### 5. Launch the interactive Streamlit dashboard

```bash
streamlit run app/dashboard.py
```

---

## Project Structure

```text
dataguard-reconciler/
├── .streamlit/
│   └── config.toml                # Locked corporate light theme & dataframe styling
├── app/
│   └── dashboard.py               # Streamlit + Plotly executive BI dashboard
├── data/
│   ├── raw/                       # Baseline master_v1.xlsx & messy regional *_v2.xlsx files
│   └── processed/                 # Generated reconciled_executive_report.xlsx
├── src/
│   ├── __init__.py                # Public package exports
│   ├── config.py                  # Centralized schema, domain vocabularies & hash rules
│   ├── data_generator.py          # Reproducible synthetic dataset generator (seed=42)
│   ├── excel_parser.py            # Heuristic SmartExcelParser ingestion engine
│   ├── qa_validator.py            # Pandera-backed DataQualityValidator (Clean vs Quarantine)
│   ├── reconciler.py              # SHA-256 DataReconciler with anti-deletion protection
│   └── report_builder.py          # OpenPyXL 4-sheet ExecutiveReportBuilder
├── tests/
│   └── test_pipeline.py           # Pytest suite covering parser, QA, reconciler & reports
├── .gitignore
├── README.md
└── requirements.txt
```
