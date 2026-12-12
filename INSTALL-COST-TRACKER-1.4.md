# Lovely Runner Cost Tracker v1.4

Extract the patch into the Lovely Runner site root and refresh the hosted site. Open **Cost Report and Legal Flag Generator** and check for **1.4**.

For Step 1, paste the cleaned EDL’s Google Drive link and choose **Select File**. Both a native Google Sheet and an Excel workbook stored in Drive are supported. An Excel workbook in Drive is converted to a Google Sheets copy when you export the report.

**Cost by Source** ends with **Episode total** after the source rows. The preview and exported tab use the same order.

Run **node --test cost-engine.test.mjs** in the site root to check the report logic.

