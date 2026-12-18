# Lovely Runner Cost Report and Legal Flag Generator 1.7

## Install

Extract this patch at the Lovely Runner site root (the folder containing `index.html`) and overwrite the included files. Publish or refresh the hosted site, then confirm the tool shows version **1.7**. The patch ZIP includes the two test files for verification; they do not need to be deployed.

The tool reads the cleaned EDL from Google Drive. It reads the Archive Tracker and any previous Legal Flags without writing to those documents. Legal Flags are created in a new Google Sheet; Cost Tracker and Cost by Source are appended to that same output workbook.

## Updates

- Unassigned sources can be marked **Ignore this unassigned source as non-archival** during Legal Source Review. Those events are excluded from Legal Flags and treated as non-archival in the cost calculation.
- Fair Use and Public Domain sources are labeled `Fair Use - [Source]` and `Public Domain - [Source]` in Legal Flags and Cost Tracker outputs.
- Legal Flags columns are: **Num, File Name, Source, Time In, Time Out, Legal Flag, Legal Flag Response, Source Link**. Source Link is read from Tape Log column O and written as a clickable link when the cell contains a URL or `HYPERLINK` formula.
- Legal Flag Response stays blank at Rough Cut. Fine Cut and later cuts can include the matching previous flag, response, and notes in that field. Separate historical conflict and historical notes columns are omitted.
- Existing Legal Source Review, optional clip review, EDL time ordering, and Rough Cut/Fine Cut default behavior remain in place.

## Verification

From the site root, run:

```bash
node --test cost-engine.test.mjs legal-engine.test.mjs
```

The tests cover the cost calculations, Tape Log column O source links, legal source naming, ignored unassigned sources, timecode order, and cut-stage history behavior.
