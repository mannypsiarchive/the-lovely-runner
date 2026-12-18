# Lovely Runner Cost Report and Legal Flag Generator 1.5

## Install

Extract this patch at the Lovely Runner site root (the folder containing `index.html`) and overwrite the included application files. Publish or refresh the hosted site, then open **Cost Report and Legal Flag Generator** and confirm the **1.5** label.

The existing OAuth web client and site origin are retained. Google access is read-only for the cleaned EDL, Archive Tracker, and previous Legal Flags. The tool creates a separate Google Sheet for its output; it does not write to those source documents.

## Workflow

1. Import a cleaned EDL from an Excel file or Google Drive.
2. Connect the Archive Tracker and choose Rough Cut, Fine Cut, Locked Cut, or Other. If the tracker includes a `LEGAL FLAGS` tab, the tool reads it as history. An applicable separate Legal Flags workbook can also be connected.
3. Review source names, source and ARC classifications, and source and ARC Legal Flags. Prior matching ARC history takes precedence over source-level history. Conflicting responses and historical notes remain visible.
4. For Rough Cut, Legal Flags do not assume an approval. The default is `E - [Licensing Status]` from the Tape Log. A blank Licensing Status is marked `* REQUIRED` and must be completed. At Fine Cut, a historical approval prefills `Approved at RC` or `Approved at FC` using the prior approval stage. Conflicting Fine Cut history needs an explicit Legal Flag.
5. Fair Use rows include editable show time IN and OUT values. Licensable archival is light blue, Public Domain green, and Fair Use orange.
6. Create the new **Legal Flags** Google Sheet. Choose **Finish** to stop there, or **Continue to Cost Review**. Cost Tracker and Cost by Source are appended to that same output sheet after the existing vendor, unresolved asset, and final EDL spot checks. A Vendor Report is also included when per-second usage is present.

The review uses the reviewed source name for cost vendor review. Source-wide Legal Flag and classification values provide defaults for the individual ARC entries; ARC edits can override them. Back navigation preserves selections and edits. Updating the Legal Flags sheet refreshes that tab in the generated output workbook.

## Cost calculation behavior

Cost calculations, source frame-rate handling, per-second source union and repeat billing, per-asset/custom costs, flat fees, footage minimums, mastering fees, overlap decisions, rate review, and report formatting retain the v1.4 engine behavior. The final Cost Tracker, Cost by Source, and optional Vendor Report are written into the same Google Sheet as Legal Flags.

## Verification

From the site root, run:

```bash
node --test cost-engine.test.mjs legal-engine.test.mjs
```

The tests cover cost calculation regressions, historical matching and conflicts, cut-stage defaults, Licensing Status parsing, Fair Use timecodes, and asterisked missing Legal Flags.
