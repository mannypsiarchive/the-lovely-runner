# Lovely Runner Cost Tracker v1.1

## Install and try

Extract the patch into the site root, where index.html is located. It can be applied over the original supplied suite or the v1.0 patch. Refresh the hosted Lovely Runner site and open **Cost Report and Legal Flag Generator**. The page displays **1.1**.

1. Choose the cleaned Excel EDL or paste its Google Drive link and choose **Select File**.
2. Connect the episode’s Google Sheets Archive Tracker, or upload the tracker as an Excel workbook. It needs **TAPE LOG** and **VENDOR INFO AND RATES**.
3. Check the vendors and adjust the rates for the media used in the EDL.
4. Resolve any missing ARC or vendor. Enter the ARC digits and vendor, then choose **Apply**. Use **Mark as Non-Archival** when appropriate.
5. Review overlapping archival video one pair at a time. Keep both, exclude a clip, or skip the pair. Skipping includes both events in the estimate. Missing prices, asset details, and required timecodes remain open until resolved.
6. Preview and create the report in Google Sheets.

## Archive Tracker fields

The cost tracker reads vendor names from column A, notes from N, footage rate type and rate from O and P, and still rate type and rate from Q and R. If the tracker includes columns headed **Footage Order Minimum (seconds)**, **Footage Order Minimum ($)**, or **Mastering Fee**, the tool prefills those values. Minimums apply only to per-second footage. Mastering is editable.

When stills and footage both use a flat fee, identical amounts are billed once and distinct amounts are added. A footage flat fee covers stills when separate still pricing is missing, including in a still-only cut. Explicit still pricing takes precedence. Custom costs remain per asset.

The preview and export use the same 15 columns and row colors. Licensable archival is light blue, Public Domain is green, Fair Use is orange, graphics and AI-generated material are light yellow, and other non-archival footage is white.

## Verification

Run node --test cost-engine.test.mjs from the site root. To include the historical ABC regression, point TLR_ABC_EDL to the original 56-row pasted ABC example. The reference workbooks reconciled Getty at 224 unique assets and $12,544. The browser workflow was tested with simulated Google services. Verify live Google access on the hosted suite with the operator’s account.

