# Lovely Runner Cost Report and Legal Flag Generator 1.0

## Install the patch

Extract this patch into the root of the site built from the-lovely-runner-main (7).zip. Keep the files in the paths shown in the ZIP. For a hosted test, use the same authorized web origin as the rest of the suite. Open **Cost Report and Legal Flag Generator** from the suite home or the EDL Cleaner’s completion screen.

## Try it on an episode

1. Upload the cleaned Excel EDL, or paste its Google Sheets or Google Drive file link. The Cleaner carries the Sheets link forward when it saved the cleaned workbook to Drive.
2. Connect the episode’s Archive Tracker or upload the Tracker Excel workbook. The tool reads **TAPE LOG**, and it can use **CUSTOM VENDORS** and **VENDOR INFO AND RATES** as show-local rate sources.
3. Load the live Vendor Grid. Review the starting rates, choose whether to bill repeat usage, and confirm the episode’s fees and minimums. Mark rates as **Confirmed** or **Estimated**. Resolve missing asset information and review any archival video overlaps before export.
4. Open **Create Google Sheet** to save a new report in My Drive with **COST TRACKER** and **COST BY SOURCE**. Licensable archival is light blue, public domain is green, and fair use is orange. The clearance color follows the Tape Log or the episode’s review even when access carries a cost.

The Google client is shared with Vendor Information. A direct Google Sheet link uses the Sheets read scope. A generic Drive link requests Drive read access so the tool can read either an Excel file or a native Sheet. Export prompts for Sheets write access.

## Vendor Grid entries

Use one vendor row. Set **Footage Rate Type** and **Still Rate Type** to **Per Second**, **Per Asset**, **Custom Cost**, or **No Cost** as applicable. Supply the corresponding rate for Per Second and Per Asset. Enter one **Vendor Flat Fee** when the deal covers the entire vendor, including stills and footage. Legacy flat-fee rows with a single consistent amount are supported.

The tool also reads **Minimum Seconds**, **Minimum License Fee**, **Mastering Fee**, **Repeat Usage Billing**, **Volume Discount %**, **Rate Status**, and **Vendor Rate Information**. The existing new-vendor request preview includes these terms for approval. Add the approved values to the Vendor Grid through the existing approval workflow. Episode-specific overrides are held in that session.

Enter custom asset costs in a Tape Log **Custom Cost** or **Asset Cost** column or the existing **Pond5 Cost** column. The review lets you enter a missing cost or resolve a conflict. Use **No Cost** for genuinely free material. Blank and N/A rates need review unless the row explicitly records that the material is free.

## Calculation notes

- Each per-second ARC uses its source IN and OUT across audio and video. Overlaps and gaps of at most two source frames are consolidated. Count Every Usage applies the source union within each editorial passage so repeated passes can bill separately.
- Source fps is inferred per ARC at 24, 30, or 60. The review provides source and sequence overrides. A 30 or 60 fps source without higher frame values can require a manual correction. Costing uses nominal fps and preserves fractional billable seconds.
- Per-asset and custom fees use vendor and original filename. A confirmed ARC fallback is available when that filename is missing. The first chronological use carries the charge.
- Per-second minimums apply after deduplication at vendor level. If both a time and dollar minimum are entered, the larger adjustment applies. A percentage discount applies to licensing plus the minimum adjustment. The flat mastering fee is added once per vendor.
- The spot check uses destination timecodes and lets the archivist keep overlaps or exclude specific events. The tool retains the original timecodes when an episode adjustment changes source IN or OUT.
- Legal flag generation, previously licensed reuse, and Series Budget Tracker integration are deferred.

## Verification

Run node --test cost-engine.test.mjs from the site root. To also run the historical ABC attachment check, set TLR_ABC_EDL to the path of the 56-row pasted ABC EDL.

The examples included 1,891 cleaned events and 1,882 events in the completed report. The Tape Log matched 362 of 371 archival assets. Getty reconciled at 224 unique assets and $12,544. The supplied completed report adds to $22,510. The cleaned input and completed report have different event sets and there are unresolved episode terms.

The ABC example’s frame counts were checked by enumerating occupied source frames independently. At $110 per second, unique billing is 175.8667 seconds and $19,345.33. Billing every separate use is 189.0667 seconds and $20,797.33.
