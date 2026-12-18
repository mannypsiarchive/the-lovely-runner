# Lovely Runner Cost Report and Legal Flag Generator 1.6

## Install

Extract this patch at the Lovely Runner site root (the folder containing `index.html`) and overwrite the included application files. Publish or refresh the hosted site, then open **Cost Report and Legal Flag Generator** and confirm the **1.6** label.

The page imports the cleaned EDL from Google Drive only. It reads the Archive Tracker, Vendors List, and any previous Legal Flags without writing to those documents. The output is a newly created Google Sheet.

## Workflow updates

1. Select the cleaned EDL from Google Drive.
2. Connect the Archive Tracker and choose the cut type. The tool reads **Generic Legal Flag** values from column E of the **Vendors List** tab, keyed by the vendor/source name. If that tab or a value is missing, the source Legal Flag can be completed manually.
3. Review each source once. **Source Name** is used by Cost Review. Source classification has four options: **A+E Materials Release**, **Public Domain Material**, **Fair Use Material**, and **Third Party Agreement**. Source Legal Flag is prefilled from the Vendors List. Expand **Individual Clip Review** to inspect a particular EDL clip, edit an optional clip override, and expand its previous legal history.
4. Preview Legal Flags in EDL show-time order, one row per archival EDL event. Fine Cut history can prefill an approved clip as **Approved at RC** or **Approved at FC**. Rough Cut does not assume an approval; without a Generic Legal Flag it uses `E - [Licensing Status]` from the Tape Log. If both are missing, the source Legal Flag is marked `* REQUIRED` and must be completed. Conflicting Fine Cut history requires a source-level Legal Flag entry.
5. Generate Legal Flags in a new Google Sheet. Choose **Finish** or **Continue to Cost Review**. Cost Tracker, Cost by Source, and the optional Vendor Report are appended to the same output workbook.

Back/Next navigation preserves source and clip edits. Source-level classifications flow into Cost Review; individual clip edits affect Legal Flags output. Legal Flags rows use the established color coding: A+E Materials Release and Third Party Agreement light blue, Public Domain Material green, and Fair Use Material orange.

## Cost rules and verification

The v1.4 calculation engine remains in place for per-second source union/repeat billing, per-asset and custom costs, flat fees, footage minimums, mastering fees, frame-rate handling, overlap decisions, and report formatting.

Run from the site root:

```bash
node --test cost-engine.test.mjs legal-engine.test.mjs
```

The tests cover the retained cost calculations, Vendor List column E lookup, source/clip inheritance, legal approval defaults, missing flags, and EDL timecode ordering.
