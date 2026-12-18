# Lovely Runner Cost Report and Legal Flag Generator 1.8

## Install

Extract this patch at the Lovely Runner site root (the folder containing `index.html`) and overwrite the included files. Publish or refresh the hosted site, then confirm the tool shows version **1.8**. The ZIP includes the cost logic test file for verification; it does not need to be deployed.

The workflow reads the cleaned EDL from Google Drive, reads the Archive Tracker and any previous Legal Flags, creates a new Legal Flags Google Sheet, and appends Cost Tracker and Cost by Source to that same output sheet. The original tracker and previous Legal Flags remain read-only.

## Updates

- Vendor Review headings now show the reviewed source label, including `Fair Use - [Source]` and `Public Domain - [Source]` when selected in Legal Source Review.
- A source classified as Fair Use or Public Domain defaults to **No Cost** for footage and stills in Vendor Review. You can change the pricing selection before applying rates.
- Legal Flags and cost exports show visible progress during Google Sheets writes. A failed write displays the Google API error and allows retrying the same Legal Flags sheet instead of creating another one. When Cost Tabs are blocked by pending reviews, the page explains that and lists the required steps.

## Verification

From the site root, run:

```bash
node --test cost-engine.test.mjs legal-engine.test.mjs
```

The tests cover retained calculation rules, the Fair Use/Public Domain labels and No Cost defaults, Tape Log source links, legal defaults, and EDL timecode ordering.
