"""
RAS Data Profiler — Configuration
==================================
Update the connection settings below before running any scripts.
"""

# ============================================================
# DATABASE CONNECTION
# ============================================================
# Primary: Azure SQL Database (rasmaster)
DB_CONFIG = {
    "server": "rasmastertable.database.windows.net",
    "database": "rasmaster",
    "driver": "{ODBC Driver 17 for SQL Server}",
    "trusted_connection": False,             # Azure SQL requires SQL Auth
    "username": "YOUR_USERNAME",             # <-- UPDATE THIS
    "password": "YOUR_PASSWORD",             # <-- UPDATE THIS
}

# Secondary: On-prem PRODTEST (if needed)
DB_CONFIG_SECONDARY = {
    "server": "10.193.10.111",
    "port": "1528",
    "database": "PRODTEST",                  # Adjust if different
    "driver": "{ODBC Driver 17 for SQL Server}",
    "trusted_connection": True,              # On-prem may use Windows Auth
    "username": "",
    "password": "",
}

# ============================================================
# ANALYSIS SETTINGS
# ============================================================
# Only analyze data from the last N months (based on created/originated date)
MONTHS_LOOKBACK = 6

# Maximum rows to sample for display (keeps output manageable)
SAMPLE_ROWS = 20

# Maximum distinct values to show per column in profiling
MAX_DISTINCT_VALUES = 30

# ============================================================
# KNOWN TABLES & VIEWS (from our ADD analysis)
# ============================================================
TABLES_TO_PROFILE = [
    "purchase_req_mst",
    "purchase_req_detail",
    "purchase_attachments",
    "EXCHANGE_RATE",
    "currency_mst",
    "tbl_get_ras_data_for_bidashboard",
]

VIEWS_TO_PROFILE = [
    "vw_get_ras_data_for_bidashboard",
]

# Date columns to use for filtering last N months per table
# IMPORTANT: Based on actual DDL analysis
DATE_COLUMNS = {
    "purchase_req_mst": "C_DATETIME",            # datetime (from DDL)
    "purchase_req_detail": "C_DATETIME",          # datetime (from DDL)
    "purchase_attachments": "UPLOADED_ON",         # datetime2 (from DDL)
    "EXCHANGE_RATE": "C_DATE",                     # datetime2 (from DDL)
    "currency_mst": None,                          # Small table — no filter needed
    "tbl_get_ras_data_for_bidashboard": None,      # Originated_On is nvarchar — handled specially
    "vw_get_ras_data_for_bidashboard": None,        # Originated_On is nvarchar — handled specially
}

# NOTE: Originated_On in BI view/table is nvarchar(MAX), not datetime.
# Scripts that need date filtering on the BI view must CAST it:
#   WHERE TRY_CAST(Originated_On AS datetime) >= '2025-09-01'
BI_VIEW_DATE_COLUMN = "Originated_On"
BI_VIEW_DATE_IS_NVARCHAR = True  # Needs TRY_CAST for filtering

# ============================================================
# OUTPUT
# ============================================================
OUTPUT_DIR = "./profiler_output"
