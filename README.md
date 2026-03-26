# RAS Data Profiler

Data profiling toolkit for the Motherson RAS Procurement Benchmarking project.
Generates comprehensive data quality analysis across all key tables and views.

## Setup

### Prerequisites
```bash
pip install pyodbc pandas openpyxl
```

You also need **ODBC Driver 17 for SQL Server** installed:
- Windows: Usually pre-installed, or download from Microsoft
- Linux: `sudo apt-get install msodbcsql17`

### Configuration
Edit `config.py` and update:
1. `DB_CONFIG` — your SQL Server connection (server, database, auth method)
2. `DATE_COLUMNS` — verify the date column names match your actual schema
3. `MONTHS_LOOKBACK` — defaults to 6 months, adjust if needed

## Running

### Run everything at once:
```bash
python run_all.py
```

### Run individual scripts:
```bash
python 01_schema_discovery.py      # Tables, columns, types, samples
python 02_data_profiling.py        # Null rates, distinct values, quality
python 03_item_quality.py          # Item_Name garbage/vague/rich analysis
python 04_attachment_analysis.py   # ATT_TYPE, file formats, docs per RAS
python 05_category_analysis.py     # Category consistency check
python 06_extraction_readiness.py  # Attachment formats, blob paths, test candidates
python 07_dashboard_kpi_fields.py # Approver comments, e-auction, SCF, insourcing fields
```

## Output

All outputs are in `./profiler_output/` as Excel files:

| File | What it tells you |
|------|-------------------|
| `01_schema_discovery.xlsx` | All tables/views in the DB, columns with data types, row counts, sample rows |
| `02_data_profiling.xlsx` | Per-column: null %, blank %, distinct values, top values, min/max, avg text length |
| `03_item_quality.xlsx` | Item_Name classified as GARBAGE/VAGUE/MODERATE/RICH with examples and % breakdown |
| `04_attachment_analysis.xlsx` | ATT_TYPE labels, file extensions, attachments per RAS, completeness patterns |
| `05_category_analysis.xlsx` | Category distribution, hierarchy, inconsistency detection (same item in multiple categories) |
| `06_extraction_readiness.xlsx` | File formats, blob storage paths, attachments per RAS, best test candidates for extraction pipeline |
| `07_dashboard_kpi_fields.xlsx` | Approver comments fields, e-auction flags, SCF, insourcing, negotiation savings — all fields needed for the 15 dashboard KPIs |

## What to look for in the results

### From 03_item_quality.xlsx:
- **Quality Summary sheet**: What % of your data is GARBAGE vs RICH? This tells you how much extraction from attachments matters.
- **Garbage Examples sheet**: The actual garbage descriptions — helps define patterns for the ingestion skip logic.
- **Quality By Category sheet**: Are some categories worse than others?

### From 04_attachment_analysis.xlsx:
- **ATT_TYPE_Distribution sheet**: What document type labels exist? How many distinct values? Are there typos/variations?
- **ATT_TYPE_vs_Extension sheet**: Does a "Quotation" ATT_TYPE always have a .pdf/.xlsx extension? Or are there mismatches?
- **Attachments_Per_RAS sheet**: How many attachments does a typical RAS have? This affects background processor load.

### From 05_category_analysis.xlsx:
- **Category_Inconsistency sheet**: Are "injection moulding" items found in multiple categories? This validates using categories as soft signals.

### From 06_extraction_readiness.xlsx:
- **File_Formats sheet**: What formats will your Document Intelligence pipeline need to handle? Mostly PDF? Or Excel, images, OLE too?
- **File_Location_Samples sheet**: What does the blob path look like? This tells you how to access files for extraction.
- **Test_Candidates sheet**: Best RAS IDs to test your extraction pipeline on — ones with 3+ attachments from 2+ suppliers.
- **Test_Candidates_Enriched sheet**: Same candidates but with item names and prices — so you can validate extraction output against known values.
