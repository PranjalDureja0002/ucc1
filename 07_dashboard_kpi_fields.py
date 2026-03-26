"""
Script 8: Dashboard KPI Field Analysis
=========================================
Analyzes fields that directly feed the 15 dashboard KPIs.
Discovered from the DDL that purchase_req_mst has:
  - LAST_APPROVED_COMMENTS, PURCHASE_REQ_APPROVER_COMMENTS,
    PURCHASE_REQ_APPROVER_EXCPN_COMMENTS  → KPI #14 (Approver comments)
  - eOptionDone, E_AUCTION_REASON          → KPI #11 (E-Auction)
  - MPBC_Option, MPBC_Reason               → Document completeness
  - QUOTE_AVAILABLE, QUOTE_JUSTIFICATION   → Quotation availability

Also from purchase_req_detail:
  - SCF_IMPLEMENTED                        → KPI #10 (SCF)
  - Insourcing_flag                        → KPI #13 (Insourcing)
  - Initial_Offer, Negotiation, VA_VE_Reduction  → Negotiation savings

Outputs: 08_dashboard_kpi_fields.xlsx

Run: python 08_dashboard_kpi_fields.py
"""

import os
import pandas as pd
from datetime import datetime, timedelta
from db_utils import get_connection, run_query
from config import OUTPUT_DIR, MONTHS_LOOKBACK

os.makedirs(OUTPUT_DIR, exist_ok=True)


def main():
    print("=" * 60)
    print("SCRIPT 8: DASHBOARD KPI FIELD ANALYSIS")
    print("=" * 60)

    conn = get_connection()
    cutoff = (datetime.now() - timedelta(days=MONTHS_LOOKBACK * 30)).strftime("%Y-%m-%d")
    writer = pd.ExcelWriter(f"{OUTPUT_DIR}/08_dashboard_kpi_fields.xlsx", engine="openpyxl")

    # ── 1. Approver comments fields (KPI #14) ──
    print("\n[1/6] Approver comments fields from purchase_req_mst...")
    comments = run_query(f"""
        SELECT TOP 200
            PURCHASE_REQ_ID,
            LAST_APPROVED_COMMENTS,
            PURCHASE_REQ_APPROVER_COMMENTS,
            PURCHASE_REQ_APPROVER_EXCPN_COMMENTS,
            PURCHASE_REQ_APPROVER_QUESTION_COUNT
        FROM purchase_req_mst
        WHERE C_DATETIME >= '{cutoff}'
        ORDER BY C_DATETIME DESC
    """, conn)
    if len(comments) > 0:
        # Check how many are populated
        for col in ["LAST_APPROVED_COMMENTS", "PURCHASE_REQ_APPROVER_COMMENTS",
                    "PURCHASE_REQ_APPROVER_EXCPN_COMMENTS"]:
            populated = comments[col].apply(
                lambda x: x is not None and str(x).strip() not in ("", "0", "NULL")
            ).sum()
            pct = populated / len(comments) * 100
            avg_len = comments[col].apply(lambda x: len(str(x)) if x else 0).mean()
            print(f"    {col}: {populated}/{len(comments)} populated ({pct:.0f}%), avg length {avg_len:.0f} chars")

        comments.to_excel(writer, sheet_name="Approver_Comments_Sample", index=False)

    # ── 2. E-Auction fields (KPI #11) ──
    print("\n[2/6] E-Auction fields...")
    eauction = run_query(f"""
        SELECT
            eOptionDone,
            COUNT(*) as [count]
        FROM purchase_req_mst
        WHERE C_DATETIME >= '{cutoff}'
        GROUP BY eOptionDone
        ORDER BY COUNT(*) DESC
    """, conn)
    print(f"  eOptionDone values:")
    for _, row in eauction.iterrows():
        print(f"    '{row['eOptionDone']}': {row['count']:,}")
    eauction.to_excel(writer, sheet_name="E_Auction_eOptionDone", index=False)

    eauction_reason = run_query(f"""
        SELECT
            E_AUCTION_REASON,
            COUNT(*) as [count]
        FROM purchase_req_mst
        WHERE C_DATETIME >= '{cutoff}'
          AND E_AUCTION_REASON IS NOT NULL
          AND E_AUCTION_REASON != ''
        GROUP BY E_AUCTION_REASON
        ORDER BY COUNT(*) DESC
    """, conn)
    if len(eauction_reason) > 0:
        eauction_reason.to_excel(writer, sheet_name="E_Auction_Reason", index=False)

    # Also check E_Auction_Done from BI view
    eauction_bi = run_query(f"""
        SELECT
            E_Auction_Done,
            COUNT(*) as [count]
        FROM tbl_get_ras_data_for_bidashboard
        GROUP BY E_Auction_Done
        ORDER BY COUNT(*) DESC
    """, conn)
    if len(eauction_bi) > 0:
        print(f"  E_Auction_Done (BI view) values:")
        for _, row in eauction_bi.iterrows():
            print(f"    '{row['E_Auction_Done']}': {row['count']:,}")
        eauction_bi.to_excel(writer, sheet_name="E_Auction_BI_View", index=False)

    # ── 3. MPBC fields ──
    print("\n[3/6] MPBC fields...")
    mpbc = run_query(f"""
        SELECT
            MPBC_Option,
            COUNT(*) as [count]
        FROM purchase_req_mst
        WHERE C_DATETIME >= '{cutoff}'
        GROUP BY MPBC_Option
        ORDER BY COUNT(*) DESC
    """, conn)
    print(f"  MPBC_Option values:")
    for _, row in mpbc.iterrows():
        print(f"    '{row['MPBC_Option']}': {row['count']:,}")
    mpbc.to_excel(writer, sheet_name="MPBC_Option", index=False)

    # ── 4. SCF and Insourcing fields (KPIs #10, #13) ──
    print("\n[4/6] SCF and Insourcing fields from purchase_req_detail...")
    scf = run_query(f"""
        SELECT
            SCF_IMPLEMENTED,
            COUNT(*) as [count]
        FROM purchase_req_detail
        WHERE C_DATETIME >= '{cutoff}'
        GROUP BY SCF_IMPLEMENTED
        ORDER BY COUNT(*) DESC
    """, conn)
    print(f"  SCF_IMPLEMENTED values:")
    for _, row in scf.iterrows():
        print(f"    '{row['SCF_IMPLEMENTED']}': {row['count']:,}")
    scf.to_excel(writer, sheet_name="SCF_Values", index=False)

    insource = run_query(f"""
        SELECT
            Insourcing_flag,
            COUNT(*) as [count]
        FROM purchase_req_detail
        WHERE C_DATETIME >= '{cutoff}'
        GROUP BY Insourcing_flag
        ORDER BY COUNT(*) DESC
    """, conn)
    print(f"  Insourcing_flag values:")
    for _, row in insource.iterrows():
        print(f"    '{row['Insourcing_flag']}': {row['count']:,}")
    insource.to_excel(writer, sheet_name="Insourcing_Values", index=False)

    # ── 5. Negotiation savings fields ──
    print("\n[5/6] Negotiation savings fields...")
    negotiation = run_query(f"""
        SELECT TOP 500
            PURCHASE_DTL_ID,
            ITEMDESCRIPTION,
            SUPPLIER_NAME,
            PRICE,
            Initial_Offer,
            Negotiation,
            VA_VE_Reduction,
            Defeer_Reduction,
            ORIGINAL_VALUE,
            CASE
                WHEN Initial_Offer > 0 AND Negotiation IS NOT NULL
                THEN CAST(ROUND((1 - Negotiation * 1.0 / Initial_Offer) * 100, 1) AS DECIMAL(5,1))
                ELSE NULL
            END as negotiation_savings_pct
        FROM purchase_req_detail
        WHERE C_DATETIME >= '{cutoff}'
          AND Initial_Offer IS NOT NULL
          AND Initial_Offer > 0
        ORDER BY C_DATETIME DESC
    """, conn)
    if len(negotiation) > 0:
        populated_initial = negotiation["Initial_Offer"].notna().sum()
        populated_neg = negotiation["Negotiation"].notna().sum()
        populated_vave = negotiation["VA_VE_Reduction"].notna().sum()
        print(f"  Sample of {len(negotiation)} rows with Initial_Offer > 0:")
        print(f"    Initial_Offer populated: {populated_initial}")
        print(f"    Negotiation populated: {populated_neg}")
        print(f"    VA_VE_Reduction populated: {populated_vave}")
        if negotiation["negotiation_savings_pct"].notna().any():
            avg_savings = negotiation["negotiation_savings_pct"].mean()
            print(f"    Avg negotiation savings: {avg_savings:.1f}%")
        negotiation.to_excel(writer, sheet_name="Negotiation_Savings", index=False)

    # ── 6. Quote availability fields ──
    print("\n[6/6] Quote availability fields...")
    quotes = run_query(f"""
        SELECT
            QUOTE_AVAILABLE,
            COUNT(*) as [count]
        FROM purchase_req_mst
        WHERE C_DATETIME >= '{cutoff}'
        GROUP BY QUOTE_AVAILABLE
        ORDER BY COUNT(*) DESC
    """, conn)
    print(f"  QUOTE_AVAILABLE values:")
    for _, row in quotes.iterrows():
        print(f"    '{row['QUOTE_AVAILABLE']}': {row['count']:,}")
    quotes.to_excel(writer, sheet_name="Quote_Available", index=False)

    # Sample of justifications for missing quotes
    quote_just = run_query(f"""
        SELECT TOP 50
            QUOTE_AVAILABLE,
            QUOTE_JUSTIFICATION
        FROM purchase_req_mst
        WHERE C_DATETIME >= '{cutoff}'
          AND QUOTE_JUSTIFICATION IS NOT NULL
          AND QUOTE_JUSTIFICATION != ''
        ORDER BY C_DATETIME DESC
    """, conn)
    if len(quote_just) > 0:
        quote_just.to_excel(writer, sheet_name="Quote_Justification_Sample", index=False)

    writer.close()
    conn.close()

    print(f"\n[DONE] Output saved to: {OUTPUT_DIR}/08_dashboard_kpi_fields.xlsx")
    print("\n  KEY INSIGHTS:")
    print("  - Which approver comment fields are actually populated?")
    print("  - What values exist for E-Auction, MPBC, SCF, Insourcing?")
    print("  - Are negotiation savings fields (Initial_Offer, Negotiation) usable?")
    print("  - How many RAS have QUOTE_AVAILABLE = Yes/No?")


if __name__ == "__main__":
    main()
