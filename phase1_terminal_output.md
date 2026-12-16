# DataGuard-Reconciler — Salida Exacta de Terminal (Fase 1)

Registro completo y textual de los comandos ejecutados y sus salidas en Windows PowerShell 5.1 dentro de `c:\Users\Usuario\Desktop\Personal\Proyectos_IA\dataguard-reconciler`.

---

## 1. Creación del entorno virtual e instalación de `requirements.txt`

**Comando:**

```powershell
& "C:\Users\Usuario\anaconda3\python.exe" -m venv .venv; if ($LASTEXITCODE -eq 0) { & ".\.venv\Scripts\python.exe" --version; & ".\.venv\Scripts\python.exe" -m pip install -r requirements.txt }
```

**Salida exacta (`exit code 0`, duración `2m35s`):**

```text
Python 3.14.6
Collecting pandas (from -r requirements.txt (line 1))
  Downloading pandas-3.1.2-cp314-cp314-win_amd64.whl.metadata (16 kB)
Collecting openpyxl (from -r requirements.txt (line 2))
  Using cached openpyxl-3.1.5-py2.py3-none-any.whl.metadata (2.5 kB)
Collecting numpy (from -r requirements.txt (line 3))
  Downloading numpy-2.5.5-cp314-cp314-win_amd64.whl.metadata (6.6 kB)
Collecting pandera (from -r requirements.txt (line 4))
  Downloading pandera-0.36.0-py3-none-any.whl.metadata (12 kB)
Collecting streamlit (from -r requirements.txt (line 5))
  Downloading streamlit-1.68.0-py3-none-any.whl.metadata (14 kB)
Collecting plotly (from -r requirements.txt (line 6))
  Downloading plotly-7.2.0-py3-none-any.whl.metadata (9.2 kB)
Collecting pytest (from -r requirements.txt (line 7))
  Downloading pytest-9.2.0-py3-none-any.whl.metadata (7.9 kB)
Collecting python-dateutil>=2.9.0 (from pandas->-r requirements.txt (line 1))
  Using cached python_dateutil-4.0.0-py3-none-any.whl.metadata (7.3 kB)
Collecting tzdata (from pandas->-r requirements.txt (line 1))
  Using cached tzdata-2026.6-py2.py3-none-any.whl.metadata (1.4 kB)
Collecting et-xmlfile (from openpyxl->-r requirements.txt (line 2))
  Using cached et_xmlfile-2.0.0-py3-none-any.whl.metadata (2.7 kB)
Collecting packaging>=20.0 (from pandera->-r requirements.txt (line 4))
  Using cached packaging-26.4-py3-none-any.whl.metadata (3.5 kB)
Collecting pydantic (from pandera->-r requirements.txt (line 4))
  Downloading pydantic-2.14.4-py3-none-any.whl.metadata (143 kB)
Collecting typeguard (from pandera->-r requirements.txt (line 4))
  Downloading typeguard-4.7.0-py3-none-any.whl.metadata (3.8 kB)
Collecting typing_extensions (from pandera->-r requirements.txt (line 4))
  Using cached typing_extensions-4.16.0-py3-none-any.whl.metadata (3.3 kB)
Collecting typing_inspect>=0.6.0 (from pandera->-r requirements.txt (line 4))
  Downloading typing_inspect-0.9.0-py3-none-any.whl.metadata (1.5 kB)
Collecting altair!=5.4.0,!=5.4.1,<7,>=5.0.0 (from streamlit->-r requirements.txt (line 5))
  Downloading altair-6.4.0-py3-none-any.whl.metadata (9.7 kB)
Collecting click<9,>=7.0 (from streamlit->-r requirements.txt (line 5))
  Downloading click-8.5.1-py3-none-any.whl.metadata (2.6 kB)
Collecting pillow<14,>=9.2.0 (from streamlit->-r requirements.txt (line 5))
  Downloading pillow-13.0.0-cp314-cp314-win_amd64.whl.metadata (9.3 kB)
Collecting pydeck<1,>=0.8.0b4 (from streamlit->-r requirements.txt (line 5))
  Downloading pydeck-0.9.4-py2.py3-none-any.whl.metadata (4.2 kB)
Collecting protobuf<8,>=5.26.1 (from streamlit->-r requirements.txt (line 5))
  Downloading protobuf-7.37.0-cp310-abi3-win_amd64.whl.metadata (587 bytes)
Collecting pyarrow!=25.0.0,<27,>=12.0.0 (from streamlit->-r requirements.txt (line 5))
  Downloading pyarrow-26.0.1-cp314-cp314-win_amd64.whl.metadata (3.0 kB)
Collecting requests<3,>=2.27 (from streamlit->-r requirements.txt (line 5))
  Using cached requests-2.34.2-py3-none-any.whl.metadata (4.8 kB)
Collecting starlette<2,>=0.46.0 (from streamlit->-r requirements.txt (line 5))
  Downloading starlette-1.10.0-py3-none-any.whl.metadata (6.6 kB)
Collecting uvicorn<1,>=0.30.0 (from streamlit->-r requirements.txt (line 5))
  Downloading uvicorn-0.57.0-py3-none-any.whl.metadata (6.8 kB)
Collecting anyio<5,>=4.0.0 (from streamlit->-r requirements.txt (line 5))
  Downloading anyio-4.16.0-py3-none-any.whl.metadata (4.7 kB)
Collecting python-multipart<1,>=0.0.10 (from streamlit->-r requirements.txt (line 5))
  Downloading python_multipart-0.0.34-py3-none-any.whl.metadata (6.3 kB)
Collecting websockets<18,>=12.0.0 (from streamlit->-r requirements.txt (line 5))
  Downloading websockets-17.4-cp314-cp314-win_amd64.whl.metadata (6.5 kB)
Collecting itsdangerous<3,>=2.1.2 (from streamlit->-r requirements.txt (line 5))
  Downloading itsdangerous-2.2.0-py3-none-any.whl.metadata (1.9 kB)
Collecting watchdog<8,>=2.1.5 (from streamlit->-r requirements.txt (line 5))
  Downloading watchdog-7.1.1-py3-none-win_amd64.whl.metadata (69 kB)
Collecting jinja2 (from altair!=5.4.0,!=5.4.1,<7,>=5.0.0->streamlit->-r requirements.txt (line 5))
  Downloading jinja2-3.1.6-py3-none-any.whl.metadata (2.9 kB)
Collecting jsonschema>=4.18.0 (from altair!=5.4.0,!=5.4.1,<7,>=5.0.0->streamlit->-r requirements.txt (line 5))
  Downloading jsonschema-4.26.0-py3-none-any.whl.metadata (7.6 kB)
Collecting narwhals>=2.4.0 (from altair!=5.4.0,!=5.4.1,<7,>=5.0.0->streamlit->-r requirements.txt (line 5))
  Downloading narwhals-2.31.0-py3-none-any.whl.metadata (15 kB)
Collecting idna>=2.8 (from anyio<5,>=4.0.0->streamlit->-r requirements.txt (line 5))
  Downloading idna-3.22-py3-none-any.whl.metadata (7.2 kB)
Collecting charset_normalizer<4,>=2 (from requests<3,>=2.27->streamlit->-r requirements.txt (line 5))
  Downloading charset_normalizer-3.5.3-cp314-cp314-win_amd64.whl.metadata (44 kB)
Collecting urllib3<3,>=1.26 (from requests<3,>=2.27->streamlit->-r requirements.txt (line 5))
  Downloading urllib3-2.8.1-py3-none-any.whl.metadata (6.9 kB)
Collecting certifi>=2023.5.7 (from requests<3,>=2.27->streamlit->-r requirements.txt (line 5))
  Downloading certifi-2026.11.20-py3-none-any.whl.metadata (2.5 kB)
Collecting h11>=0.8 (from uvicorn<1,>=0.30.0->streamlit->-r requirements.txt (line 5))
  Downloading h11-0.16.0-py3-none-any.whl.metadata (8.3 kB)
Collecting colorama>=0.4 (from pytest->-r requirements.txt (line 7))
  Downloading colorama-0.4.6-py2.py3-none-any.whl.metadata (17 kB)
Collecting iniconfig>=2 (from pytest->-r requirements.txt (line 7))
  Downloading iniconfig-2.3.1-py3-none-any.whl.metadata (2.8 kB)
Collecting pluggy<2,>=1.6 (from pytest->-r requirements.txt (line 7))
  Downloading pluggy-1.7.0-py3-none-any.whl.metadata (5.0 kB)
Collecting pygments>=2.15 (from pytest->-r requirements.txt (line 7))
  Downloading pygments-2.21.0-py3-none-any.whl.metadata (2.5 kB)
Collecting MarkupSafe>=2.0 (from jinja2->altair!=5.4.0,!=5.4.1,<7,>=5.0.0->streamlit->-r requirements.txt (line 5))
  Downloading markupsafe-3.0.4-cp314-cp314-win_amd64.whl.metadata (2.8 kB)
Collecting attrs>=22.2.0 (from jsonschema>=4.18.0->altair!=5.4.0,!=5.4.1,<7,>=5.0.0->streamlit->-r requirements.txt (line 5))
  Downloading attrs-26.1.0-py3-none-any.whl.metadata (8.8 kB)
Collecting jsonschema-specifications>=2023.03.6 (from jsonschema>=4.18.0->altair!=5.4.0,!=5.4.1,<7,>=5.0.0->streamlit->-r requirements.txt (line 5))
  Downloading jsonschema_specifications-2025.9.1-py3-none-any.whl.metadata (2.9 kB)
Collecting referencing>=0.28.4 (from jsonschema>=4.18.0->altair!=5.4.0,!=5.4.1,<7,>=5.0.0->streamlit->-r requirements.txt (line 5))
  Downloading referencing-0.37.0-py3-none-any.whl.metadata (2.8 kB)
Collecting rpds-py>=0.25.0 (from jsonschema>=4.18.0->altair!=5.4.0,!=5.4.1,<7,>=5.0.0->streamlit->-r requirements.txt (line 5))
  Downloading rpds_py-2026.9.1-cp314-cp314-win_amd64.whl.metadata (4.2 kB)
Collecting mypy-extensions>=0.3.0 (from typing_inspect>=0.6.0->pandera->-r requirements.txt (line 4))
  Downloading mypy_extensions-1.2.0-py3-none-any.whl.metadata (1.1 kB)
Collecting annotated-types>=0.6.0 (from pydantic->pandera->-r requirements.txt (line 4))
  Downloading annotated_types-0.8.0-py3-none-any.whl.metadata (15 kB)
Collecting pydantic-core==2.50.5 (from pydantic->pandera->-r requirements.txt (line 4))
  Downloading pydantic_core-2.50.5-cp314-cp314-win_amd64.whl.metadata (6.7 kB)
Collecting typing-inspection>=0.4.4 (from pydantic->pandera->-r requirements.txt (line 4))
  Downloading typing_inspection-0.4.5-py3-none-any.whl.metadata (2.6 kB)
Downloading pandas-3.1.2-cp314-cp314-win_amd64.whl (10.8 MB)
   ---------------------------------------- 10.8/10.8 MB 19.3 MB/s  0:00:00
Using cached openpyxl-3.1.5-py2.py3-none-any.whl (250 kB)
Downloading numpy-2.5.5-cp314-cp314-win_amd64.whl (12.7 MB)
   ---------------------------------------- 12.7/12.7 MB 22.2 MB/s  0:00:00
Downloading pandera-0.36.0-py3-none-any.whl (604 kB)
   ---------------------------------------- 604.6/604.6 kB 14.6 MB/s  0:00:00
Downloading streamlit-1.68.0-py3-none-any.whl (11.4 MB)
   ---------------------------------------- 11.4/11.4 MB 24.7 MB/s  0:00:00
Downloading altair-6.4.0-py3-none-any.whl (799 kB)
   ---------------------------------------- 799.0/799.0 kB 17.9 MB/s  0:00:00
Downloading anyio-4.16.0-py3-none-any.whl (134 kB)
Downloading click-8.5.1-py3-none-any.whl (126 kB)
Downloading itsdangerous-2.2.0-py3-none-any.whl (16 kB)
Downloading pillow-13.0.0-cp314-cp314-win_amd64.whl (7.3 MB)
   ---------------------------------------- 7.3/7.3 MB 24.2 MB/s  0:00:00
Downloading protobuf-7.37.0-cp310-abi3-win_amd64.whl (473 kB)
Downloading pyarrow-26.0.1-cp314-cp314-win_amd64.whl (29.8 MB)
   ---------------------------------------- 29.8/29.8 MB 28.1 MB/s  0:00:01
Downloading pydeck-0.9.4-py2.py3-none-any.whl (13.1 MB)
   ---------------------------------------- 13.1/13.1 MB 27.5 MB/s  0:00:00
Downloading python_multipart-0.0.34-py3-none-any.whl (32 kB)
Using cached requests-2.34.2-py3-none-any.whl (73 kB)
Downloading charset_normalizer-3.5.3-cp314-cp314-win_amd64.whl (218 kB)
Downloading idna-3.22-py3-none-any.whl (70 kB)
Downloading starlette-1.10.0-py3-none-any.whl (80 kB)
Using cached typing_extensions-4.16.0-py3-none-any.whl (45 kB)
Downloading urllib3-2.8.1-py3-none-any.whl (137 kB)
Downloading uvicorn-0.57.0-py3-none-any.whl (89 kB)
Downloading watchdog-7.1.1-py3-none-win_amd64.whl (116 kB)
Downloading websockets-17.4-cp314-cp314-win_amd64.whl (219 kB)
Downloading plotly-7.2.0-py3-none-any.whl (9.7 MB)
   ---------------------------------------- 9.7/9.7 MB 29.3 MB/s  0:00:00
Downloading pytest-9.2.0-py3-none-any.whl (411 kB)
Downloading pluggy-1.7.0-py3-none-any.whl (27 kB)
Downloading certifi-2026.11.20-py3-none-any.whl (127 kB)
Downloading colorama-0.4.6-py2.py3-none-any.whl (25 kB)
Downloading h11-0.16.0-py3-none-any.whl (37 kB)
Downloading iniconfig-2.3.1-py3-none-any.whl (7.6 kB)
Downloading jinja2-3.1.6-py3-none-any.whl (134 kB)
Downloading jsonschema-4.26.0-py3-none-any.whl (90 kB)
Downloading attrs-26.1.0-py3-none-any.whl (67 kB)
Downloading jsonschema_specifications-2025.9.1-py3-none-any.whl (18 kB)
Downloading markupsafe-3.0.4-cp314-cp314-win_amd64.whl (14 kB)
Downloading narwhals-2.31.0-py3-none-any.whl (510 kB)
Using cached packaging-26.4-py3-none-any.whl (140 kB)
Downloading pygments-2.21.0-py3-none-any.whl (1.3 MB)
   ---------------------------------------- 1.3/1.3 MB 15.6 MB/s  0:00:00
Using cached python_dateutil-4.0.0-py3-none-any.whl (92 kB)
Downloading referencing-0.37.0-py3-none-any.whl (26 kB)
Downloading rpds_py-2026.9.1-cp314-cp314-win_amd64.whl (222 kB)
Downloading typing_inspect-0.9.0-py3-none-any.whl (8.8 kB)
Downloading mypy_extensions-1.2.0-py3-none-any.whl (5.1 kB)
Using cached et_xmlfile-2.0.0-py3-none-any.whl (18 kB)
Downloading pydantic-2.14.4-py3-none-any.whl (494 kB)
Downloading pydantic_core-2.50.5-cp314-cp314-win_amd64.whl (2.3 MB)
   ---------------------------------------- 2.3/2.3 MB 22.3 MB/s  0:00:00
Downloading annotated_types-0.8.0-py3-none-any.whl (13 kB)
Downloading typing_inspection-0.4.5-py3-none-any.whl (14 kB)
Downloading typeguard-4.7.0-py3-none-any.whl (38 kB)
Using cached tzdata-2026.6-py2.py3-none-any.whl (348 kB)
Installing collected packages: websockets, watchdog, urllib3, tzdata, typing_extensions, rpds-py, python-multipart, pygments, pyarrow, protobuf, pluggy, pillow, packaging, numpy, narwhals, mypy-extensions, MarkupSafe, itsdangerous, iniconfig, idna, h11, et-xmlfile, colorama, click, charset_normalizer, certifi, attrs, annotated-types, uvicorn, typing-inspection, typing_inspect, typeguard, requests, referencing, python-dateutil, pytest, pydantic-core, plotly, openpyxl, jinja2, anyio, starlette, pydeck, pydantic, pandas, jsonschema-specifications, pandera, jsonschema, altair, streamlit

Successfully installed MarkupSafe-3.0.4 altair-6.4.0 annotated-types-0.8.0 anyio-4.16.0 attrs-26.1.0 certifi-2026.11.20 charset_normalizer-3.5.3 click-8.5.1 colorama-0.4.6 et-xmlfile-2.0.0 h11-0.16.0 idna-3.22 iniconfig-2.3.1 itsdangerous-2.2.0 jinja2-3.1.6 jsonschema-4.26.0 jsonschema-specifications-2025.9.1 mypy-extensions-1.2.0 narwhals-2.31.0 numpy-2.5.5 openpyxl-3.1.5 packaging-26.4 pandas-3.1.2 pandera-0.36.0 pillow-13.0.0 plotly-7.2.0 pluggy-1.7.0 protobuf-7.37.0 pyarrow-26.0.1 pydantic-2.14.4 pydantic_core-2.50.5 pydeck-0.9.4 pygments-2.21.0 pytest-9.2.0 python-dateutil-4.0.0 python-multipart-0.0.34 referencing-0.37.0 requests-2.34.2 rpds-py-2026.9.1 starlette-1.10.0 streamlit-1.68.0 typeguard-4.7.0 typing-inspection-0.4.5 typing_extensions-4.16.0 typing_inspect-0.9.0 tzdata-2026.6 urllib3-2.8.1 uvicorn-0.57.0 watchdog-7.1.1 websockets-17.4

[notice] A new release of pip is available: 26.1.2 -> 26.3.1
[notice] To update, run: C:\Users\Usuario\Desktop\Personal\Proyectos_IA\dataguard-reconciler\.venv\Scripts\python.exe -m pip install --upgrade pip
```

---

## 2. Ejecución de `src/data_generator.py` y verificación en `data/raw/`

**Comando:**

```powershell
& ".\.venv\Scripts\python.exe" src/data_generator.py; if ($LASTEXITCODE -eq 0) { Write-Host "`n--- data/raw contents ---"; Get-ChildItem data/raw -Filter *.xlsx | Select-Object Name, Length, LastWriteTime | Format-Table -AutoSize }
```

**Salida exacta (`exit code 0`):**

```text
=== DataGuard-Reconciler Synthetic Dataset Generation ===
Seed                     : 42
master_v1.xlsx rows      : 500
v2 consolidated rows     : 563
  - Intact from v1       : 350 (70.0% of v1)
  - Modified from v1     : 75 (15.0% of v1)
  - Deleted from v1      : 25 (5.0% of v1)
  - New in v2            : 80
  - QA/QC error rows     : 45 (8.0% of v2)
Regional v2 breakdown    : {'Norte': 187, 'Centro': 194, 'Sur': 182}
Generated files:
  - C:\Users\Usuario\Desktop\Personal\Proyectos_IA\dataguard-reconciler\data\raw\master_v1.xlsx
  - C:\Users\Usuario\Desktop\Personal\Proyectos_IA\dataguard-reconciler\data\raw\sede_norte_v2.xlsx
  - C:\Users\Usuario\Desktop\Personal\Proyectos_IA\dataguard-reconciler\data\raw\sede_centro_v2.xlsx
  - C:\Users\Usuario\Desktop\Personal\Proyectos_IA\dataguard-reconciler\data\raw\sede_sur_v2.xlsx

--- data/raw contents ---

Name                Length LastWriteTime           
----                ------ -------------           
master_v1.xlsx       33474 15/12/2026 5:43:39 p. m.
sede_centro_v2.xlsx  17671 15/12/2026 5:43:39 p. m.
sede_norte_v2.xlsx   16324 15/12/2026 5:43:39 p. m.
sede_sur_v2.xlsx     16024 15/12/2026 5:43:39 p. m.
```

---

## 3. Ejecución de `src/excel_parser.py`

**Comando:**

```powershell
& ".\.venv\Scripts\python.exe" src/excel_parser.py
```

**Salida exacta (`exit code 0`):**

```text
=== DataGuard-Reconciler SmartExcelParser Summary ===

File: sede_centro_v2.xlsx | Sheet: 'Datos_Operativos' | Header at (row=1, col=1)
  Rows detected       : 194 (summary rows removed: 0)
  Extracted metadata  : {}

File: sede_norte_v2.xlsx | Sheet: 'Reporte_Norte' | Header at (row=6, col=3)
  Rows detected       : 187 (summary rows removed: 0)
  Extracted metadata  : {}

File: sede_sur_v2.xlsx | Sheet: 'Consolidado_Sur' | Header at (row=7, col=1)
  Rows detected       : 182 (summary rows removed: 1)
  Extracted metadata  : {'Sede': 'Sur', 'Responsable': 'Carlos Mendoza', 'Corte': '2026-11-30', 'Moneda': 'USD'}

=== Consolidated v2 DataFrame ===
Total consolidated rows : 563
Resulting columns (12): ['contract_id', 'region', 'vendor_name', 'category', 'start_date', 'monthly_amount_usd', 'status', 'approval_code', 'cost_center', 'last_updated', '_source_file', '_source_sheet']

Sample (first 5 rows):
contract_id region            vendor_name    category start_date  monthly_amount_usd          status approval_code cost_center last_updated        _source_file    _source_sheet
   CTR-0577 Centro    Metro Cleaning Corp    Security 2026-11-12             2541.79          Active           NaN      CC-200   2026-11-30 sede_centro_v2.xlsx Datos_Operativos
   CTR-0485 Centro Summit Energy Partners IT_Services 2025-09-17             2490.25 Pending_Renewal           NaN      CC-500   2026-10-31 sede_centro_v2.xlsx Datos_Operativos
   CTR-0329 Centro     CoreData Analytics IT_Services 2026-01-20             7365.44 Pending_Renewal APP-2026-6233      CC-200   2026-10-31 sede_centro_v2.xlsx Datos_Operativos
   CTR-0473 Centro  Global Security Group     Telecom 2023-12-19             2182.08          Active           NaN      CC-300   2026-11-30 sede_centro_v2.xlsx Datos_Operativos
   CTR-0497 Centro     NovaTech Solutions   Logistics 2026-09-11             1670.95          Active APP-2026-3636      CC-200   2026-10-31 sede_centro_v2.xlsx Datos_Operativos
```

---

## 4. Auditoría de invariantes QA/QC y monedas crudas

### 4.1 Verificación de limpieza estructural vs. errores lógicos preservados

**Comando:**

```powershell
& ".\.venv\Scripts\python.exe" -c "
from pathlib import Path
import pandas as pd
from src import SmartExcelParser

parser = SmartExcelParser()
v1_res = parser.parse_file('data/raw/master_v1.xlsx')
v2_df, v2_res = parser.parse_files(sorted(Path('data/raw').glob('*_v2.xlsx')))

print('v1 rows:', len(v1_res.df), 'amount dtype:', v1_res.df['monthly_amount_usd'].dtype)
print('v1 negative:', (v1_res.df['monthly_amount_usd'] < 0).sum())
print('v1 dups:', v1_res.df['contract_id'].duplicated().sum())
print('v1 invalid cat:', (v1_res.df['category'] == 'Otros_No_Valido').sum())
print('v1 bad dates:', pd.to_datetime(v1_res.df['start_date'], format='%Y-%m-%d', errors='coerce').isna().sum())
print('v1 >5k no approval:', ((v1_res.df['monthly_amount_usd'] > 5000) & v1_res.df['approval_code'].isna()).sum())

print('---')
print('v2 rows:', len(v2_df), 'amount dtype:', v2_df['monthly_amount_usd'].dtype)
print('v2 remaining string amounts:', v2_df['monthly_amount_usd'].apply(lambda x: isinstance(x, str)).sum())
print('v2 negative:', (v2_df['monthly_amount_usd'] < 0).sum())
print('v2 dups:', v2_df['contract_id'].duplicated().sum())
print('v2 invalid cat:', (v2_df['category'] == 'Otros_No_Valido').sum())
print('v2 bad dates:', pd.to_datetime(v2_df['start_date'], format='%Y-%m-%d', errors='coerce').isna().sum())
print('v2 >5k no approval:', ((v2_df['monthly_amount_usd'] > 5000) & v2_df['approval_code'].isna()).sum())
print('v2 TOTAL rows leaked:', v2_df['contract_id'].astype(str).str.upper().str.contains('TOTAL').sum())
"
```

**Salida exacta (`exit code 0`):**

```text
v1 rows: 500 amount dtype: float64
v1 negative: 0
v1 dups: 0
v1 invalid cat: 0
v1 bad dates: 0
v1 >5k no approval: 0
---
v2 rows: 563 amount dtype: float64
v2 remaining string amounts: 0
v2 negative: 7
v2 dups: 8
v2 invalid cat: 7
v2 bad dates: 7
v2 >5k no approval: 8
v2 TOTAL rows leaked: 0
```

### 4.2 Verificación de montos en texto con formato moneda en los archivos crudos

**Comando:**

```powershell
& ".\.venv\Scripts\python.exe" -c "
import openpyxl
for fn, sheet, col in [('sede_norte_v2.xlsx','Reporte_Norte',8), ('sede_centro_v2.xlsx','Datos_Operativos',6), ('sede_sur_v2.xlsx','Consolidado_Sur',6)]:
    wb = openpyxl.load_workbook('data/raw/' + fn, data_only=True)
    ws = wb[sheet]
    vals = [ws.cell(r, col).value for r in range(1, ws.max_row+1)]
    str_curr = [v for v in vals if isinstance(v, str) and v.startswith('$')]
    print(fn, 'currency strings in raw file:', len(str_curr), str_curr[:2])
    wb.close()
"
```

**Salida exacta (`exit code 0`):**

```text
sede_norte_v2.xlsx currency strings in raw file: 3 ['$ 2,639.36', '$ 10,371.92']
sede_centro_v2.xlsx currency strings in raw file: 3 ['$ 1,157.10', '$ 11,682.83']
sede_sur_v2.xlsx currency strings in raw file: 2 ['$ 12,272.23', '$ 8,620.68']
```

---

## 5. Estructura final del repositorio

**Comando:**

```powershell
Get-ChildItem -Force | Where-Object { $_.Name -notin @('.venv') } | ForEach-Object { $_.Name; if ($_.PSIsContainer) { Get-ChildItem $_.FullName -Force | Where-Object { $_.Name -ne '__pycache__' } | ForEach-Object { "  " + $_.Name; if ($_.PSIsContainer) { Get-ChildItem $_.FullName -Force | ForEach-Object { "    " + $_.Name } } } } }
```

**Salida exacta (`exit code 0`):**

```text
app
  .gitkeep
data
  processed
    .gitkeep
  raw
    .gitkeep
    master_v1.xlsx
    sede_centro_v2.xlsx
    sede_norte_v2.xlsx
    sede_sur_v2.xlsx
src
  data_generator.py
  excel_parser.py
  __init__.py
tests
  .gitkeep
.gitignore
README.md
requirements.txt
```
