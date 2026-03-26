"""
Script 6: Attachment Extraction Readiness Analysis
=====================================================
Analyzes the raw attachment data to prepare for building
YOUR OWN Document Intelligence extraction pipeline.

Answers:
  - How many attachments exist in last 6 months?
  - What file formats (PDF, Excel, images, OLE)?
  - What's the blob storage structure (FILE_LOCATION patterns)?
  - How many attachments per RAS, per line item, per supplier?
  - Which RAS IDs have the most attachments (good candidates for testing)?
  - What does ATT_TYPE look like vs actual file extensions?
  - Size distribution (can we estimate processing time)?

Outputs: 06_extraction_readiness.xlsx

Run: python 06_extraction_readiness.py
"""

import os
import pandas as pd
from datetime import datetime, timedelta
from db_utils import get_connection, run_query
from config import OUTPUT_DIR, MONTHS_LOOKBACK

os.makedirs(OUTPUT_DIR, exist_ok=True)


def main():
    print("=" * 60)
    print("SCRIPT 6: ATTACHMENT EXTRACTION READINESS")
    print("=" * 60)

    conn = get_connection()
    cutoff = (datetime.now() - timedelta(days=MONTHS_LOOKBACK * 30)).strftime("%Y-%m-%d")
    writer = pd.ExcelWriter(f"{OUTPUT_DIR}/06_extraction_readiness.xlsx", engine="openpyxl")

    # ── 1. Total attachment volume ──
    print("\n[1/8] Total attachment volume (last 6 months)...")
    volume = run_query(f"""
        SELECT
            COUNT(*) as total_attachments,
            COUNT(DISTINCT PURCHASE_ID) as distinct_ras,
            COUNT(DISTINCT PURCHASE_DTL_ID) as distinct_line_items,
            COUNT(DISTINCT SUPPLIER_ID) as distinct_suppliers,
            MIN(UPLOADED_ON) as earliest_upload,
            MAX(UPLOADED_ON) as latest_upload
        FROM purchase_attachments
        WHERE UPLOADED_ON >= '{cutoff}'
    """, conn)
    for col in volume.columns:
        print(f"  {col}: {volume.iloc[0][col]}")
    volume.to_excel(writer, sheet_name="Volume_Summary", index=False)

    # ── 2. File format distribution ──
    print("\n[2/8] File format distribution...")
    formats = run_query(f"""
        SELECT
            LOWER(
                CASE
                    WHEN CHARINDEX('.', REVERSE(FILES_NAME)) > 0
                    THEN RIGHT(FILES_NAME, CHARINDEX('.', REVERSE(FILES_NAME)) - 1)
                    ELSE 'no_extension'
                END
            ) as file_extension,
            COUNT(*) as [count],
            CAST(ROUND(COUNT(*) * 100.0 / (
                SELECT COUNT(*) FROM purchase_attachments WHERE UPLOADED_ON >= '{cutoff}'
            ), 1) AS DECIMAL(5,1)) as pct
        FROM purchase_attachments
        WHERE UPLOADED_ON >= '{cutoff}'
          AND FILES_NAME IS NOT NULL
        GROUP BY LOWER(
            CASE
                WHEN CHARINDEX('.', REVERSE(FILES_NAME)) > 0
                THEN RIGHT(FILES_NAME, CHARINDEX('.', REVERSE(FILES_NAME)) - 1)
                ELSE 'no_extension'
            END
        )
        ORDER BY COUNT(*) DESC
    """, conn)
    print(f"  File types:")
    for _, row in formats.head(15).iterrows():
        print(f"    .{row['file_extension']:10s} {row['count']:>6,} ({row['pct']}%)")
    formats.to_excel(writer, sheet_name="File_Formats", index=False)

    # ── 3. ATT_TYPE distribution ──
    print("\n[3/8] ATT_TYPE label distribution...")
    att_types = run_query(f"""
        SELECT
            COALESCE(ATT_TYPE, '(NULL)') as att_type,
            COUNT(*) as [count],
            CAST(ROUND(COUNT(*) * 100.0 / (
                SELECT COUNT(*) FROM purchase_attachments WHERE UPLOADED_ON >= '{cutoff}'
            ), 1) AS DECIMAL(5,1)) as pct
        FROM purchase_attachments
        WHERE UPLOADED_ON >= '{cutoff}'
        GROUP BY ATT_TYPE
        ORDER BY COUNT(*) DESC
    """, conn)
    print(f"  Found {len(att_types)} distinct ATT_TYPE values:")
    for _, row in att_types.head(20).iterrows():
        print(f"    {str(row['att_type']):35s} {row['count']:>6,} ({row['pct']}%)")
    att_types.to_excel(writer, sheet_name="ATT_TYPE_Distribution", index=False)

    # ── 4. ATT_TYPE vs file extension cross-tab ──
    print("\n[4/8] ATT_TYPE vs file extension (reliability check)...")
    cross = run_query(f"""
        SELECT
            COALESCE(ATT_TYPE, '(NULL)') as att_type,
            LOWER(
                CASE
                    WHEN CHARINDEX('.', REVERSE(FILES_NAME)) > 0
                    THEN RIGHT(FILES_NAME, CHARINDEX('.', REVERSE(FILES_NAME)) - 1)
                    ELSE 'no_ext'
                END
            ) as file_extension,
            COUNT(*) as [count]
        FROM purchase_attachments
        WHERE UPLOADED_ON >= '{cutoff}'
          AND FILES_NAME IS NOT NULL
        GROUP BY ATT_TYPE, LOWER(
            CASE
                WHEN CHARINDEX('.', REVERSE(FILES_NAME)) > 0
                THEN RIGHT(FILES_NAME, CHARINDEX('.', REVERSE(FILES_NAME)) - 1)
                ELSE 'no_ext'
            END
        )
        ORDER BY ATT_TYPE, COUNT(*) DESC
    """, conn)
    cross.to_excel(writer, sheet_name="ATT_TYPE_vs_Extension", index=False)

    # ── 5. FILE_LOCATION patterns (blob storage structure) ──
    print("\n[5/8] FILE_LOCATION patterns (blob storage structure)...")
    loc_samples = run_query(f"""
        SELECT TOP 50
            FILE_LOCATION,
            FILES_NAME,
            ATT_TYPE,
            PURCHASE_ID,
            UPLOADED_ON
        FROM purchase_attachments
        WHERE UPLOADED_ON >= '{cutoff}'
          AND FILE_LOCATION IS NOT NULL
        ORDER BY UPLOADED_ON DESC
    """, conn)
    if len(loc_samples) > 0:
        print(f"  Sample FILE_LOCATION values:")
        for _, row in loc_samples.head(5).iterrows():
            print(f"    {str(row['FILE_LOCATION'])[:100]}")
        loc_samples.to_excel(writer, sheet_name="File_Location_Samples", index=False)

    # Also analyze the path pattern
    loc_patterns = run_query(f"""
        SELECT
            LEFT(FILE_LOCATION, 
                CASE 
                    WHEN CHARINDEX('/', FILE_LOCATION, 2) > 0 
                    THEN CHARINDEX('/', FILE_LOCATION, 2)
                    WHEN CHARINDEX('\\', FILE_LOCATION, 2) > 0 
                    THEN CHARINDEX('\\', FILE_LOCATION, 2)
                    ELSE LEN(FILE_LOCATION)
                END
            ) as path_prefix,
            COUNT(*) as [count]
        FROM purchase_attachments
        WHERE UPLOADED_ON >= '{cutoff}'
          AND FILE_LOCATION IS NOT NULL
        GROUP BY LEFT(FILE_LOCATION, 
            CASE 
                WHEN CHARINDEX('/', FILE_LOCATION, 2) > 0 
                THEN CHARINDEX('/', FILE_LOCATION, 2)
                WHEN CHARINDEX('\\', FILE_LOCATION, 2) > 0 
                THEN CHARINDEX('\\', FILE_LOCATION, 2)
                ELSE LEN(FILE_LOCATION)
            END
        )
        ORDER BY COUNT(*) DESC
    """, conn)
    loc_patterns.to_excel(writer, sheet_name="File_Location_Patterns", index=False)

    # ── 6. Attachments per RAS (for estimating batch processing load) ──
    print("\n[6/8] Attachments per RAS...")
    per_ras = run_query(f"""
        SELECT
            PURCHASE_ID,
            COUNT(*) as num_attachments,
            COUNT(DISTINCT ATT_TYPE) as num_distinct_att_types,
            COUNT(DISTINCT SUPPLIER_ID) as num_distinct_suppliers,
            COUNT(DISTINCT 
                LOWER(
                    CASE
                        WHEN CHARINDEX('.', REVERSE(FILES_NAME)) > 0
                        THEN RIGHT(FILES_NAME, CHARINDEX('.', REVERSE(FILES_NAME)) - 1)
                        ELSE 'none'
                    END
                )
            ) as num_distinct_file_types,
            MIN(UPLOADED_ON) as first_upload,
            MAX(UPLOADED_ON) as last_upload
        FROM purchase_attachments
        WHERE UPLOADED_ON >= '{cutoff}'
        GROUP BY PURCHASE_ID
    """, conn)
    if len(per_ras) > 0:
        print(f"  RAS with attachments: {len(per_ras):,}")
        print(f"  Attachments per RAS:")
        print(f"    Min:    {per_ras['num_attachments'].min()}")
        print(f"    Avg:    {per_ras['num_attachments'].mean():.1f}")
        print(f"    Median: {per_ras['num_attachments'].median():.0f}")
        print(f"    Max:    {per_ras['num_attachments'].max()}")
        print(f"  Suppliers per RAS:")
        print(f"    Avg:    {per_ras['num_distinct_suppliers'].mean():.1f}")
        print(f"    Max:    {per_ras['num_distinct_suppliers'].max()}")

        per_ras.describe().to_excel(writer, sheet_name="Per_RAS_Stats")

        # Distribution histogram
        att_dist = per_ras["num_attachments"].value_counts().sort_index()
        att_dist = att_dist.reset_index()
        att_dist.columns = ["num_attachments", "num_ras"]
        att_dist.to_excel(writer, sheet_name="Attachments_Per_RAS_Dist", index=False)

    # ── 7. Best test candidates (RAS with most quotation-type attachments) ──
    print("\n[7/8] Best RAS candidates for extraction testing...")
    candidates = run_query(f"""
        SELECT TOP 50
            pa.PURCHASE_ID,
            COUNT(*) as total_attachments,
            SUM(CASE WHEN pa.ATT_TYPE LIKE '%quot%' OR pa.ATT_TYPE LIKE '%Quot%'
                      OR pa.ATT_TYPE LIKE '%QUOT%' THEN 1 ELSE 0 END) as quotation_labeled,
            COUNT(DISTINCT pa.SUPPLIER_ID) as distinct_suppliers,
            COUNT(DISTINCT pa.ATT_TYPE) as distinct_doc_types,
            STRING_AGG(DISTINCT pa.ATT_TYPE, ', ') as doc_types_present,
            STRING_AGG(DISTINCT 
                LOWER(RIGHT(pa.FILES_NAME, 
                    CASE WHEN CHARINDEX('.', REVERSE(pa.FILES_NAME)) > 0
                         THEN CHARINDEX('.', REVERSE(pa.FILES_NAME)) - 1
                         ELSE 0 END
                )), ', '
            ) as file_extensions
        FROM purchase_attachments pa
        WHERE pa.UPLOADED_ON >= '{cutoff}'
        GROUP BY pa.PURCHASE_ID
        HAVING COUNT(*) >= 3
           AND COUNT(DISTINCT pa.SUPPLIER_ID) >= 2
        ORDER BY COUNT(DISTINCT pa.SUPPLIER_ID) DESC, COUNT(*) DESC
    """, conn)
    if len(candidates) > 0:
        print(f"  Found {len(candidates)} good test candidates (3+ attachments, 2+ suppliers)")
        print(f"  Top 5:")
        for _, row in candidates.head(5).iterrows():
            print(f"    RAS {row['PURCHASE_ID']}: {row['total_attachments']} files, "
                  f"{row['distinct_suppliers']} suppliers, types: {str(row['doc_types_present'])[:60]}")
        candidates.to_excel(writer, sheet_name="Test_Candidates", index=False)

    # ── 8. Join with BI view to get item context for test candidates ──
    print("\n[8/8] Enriching test candidates with item details...")
    if len(candidates) > 0:
        top_ids = ",".join(str(x) for x in candidates["PURCHASE_ID"].head(20).tolist())
        try:
            enriched = run_query(f"""
                SELECT
                    v.PURCHASE_REQ_ID,
                    v.Item_Name,
                    v.Purchase_Category,
                    v.Sub_Category_Type,
                    v.Supplier,
                    v.Original_Item_Value_INR,
                    v.Negotiated_Item_Value_INR,
                    v.Originated_On,
                    pa_stats.total_attachments,
                    pa_stats.quotation_labeled,
                    pa_stats.distinct_suppliers
                FROM vw_get_ras_data_for_bidashboard v
                INNER JOIN (
                    SELECT
                        PURCHASE_ID,
                        COUNT(*) as total_attachments,
                        SUM(CASE WHEN ATT_TYPE LIKE '%quot%' OR ATT_TYPE LIKE '%Quot%'
                                  OR ATT_TYPE LIKE '%QUOT%' THEN 1 ELSE 0 END) as quotation_labeled,
                        COUNT(DISTINCT SUPPLIER_ID) as distinct_suppliers
                    FROM purchase_attachments
                    WHERE PURCHASE_ID IN ({top_ids})
                    GROUP BY PURCHASE_ID
                ) pa_stats ON v.PURCHASE_REQ_ID = pa_stats.PURCHASE_ID
                ORDER BY pa_stats.distinct_suppliers DESC
            """, conn)
            if len(enriched) > 0:
                enriched.to_excel(writer, sheet_name="Test_Candidates_Enriched", index=False)
                print(f"  Enriched {len(enriched)} line items from top test candidates")
        except Exception as e:
            print(f"  [WARN] Enrichment query failed: {e}")

    writer.close()
    conn.close()

    print(f"\n[DONE] Output saved to: {OUTPUT_DIR}/06_extraction_readiness.xlsx")
    print("\n  KEY OUTPUTS:")
    print("  - File_Formats: What formats will your Doc Intelligence pipeline handle?")
    print("  - ATT_TYPE_Distribution: What labels exist (your Doc Verification Agent input)")
    print("  - ATT_TYPE_vs_Extension: How unreliable is ATT_TYPE vs actual file type?")
    print("  - File_Location_Samples: How to access blobs for extraction")
    print("  - Per_RAS_Stats: Processing load estimation")
    print("  - Test_Candidates: Best RAS IDs to test your extraction pipeline on")
    print("  - Test_Candidates_Enriched: Same with item names and prices for validation")


if __name__ == "__main__":
    main()
