# Lovely Runner Cost Tracker v1.2

## Install and try

Extract the patch into the site root, where index.html is located. It can be applied over the original supplied suite or the v1.0 or v1.1 patch. Refresh the hosted site, open **Cost Report and Legal Flag Generator**, and check for **1.2**.

1. Choose a cleaned Google Sheets EDL or an Excel EDL.
2. Connect the show’s **Archive Tracker** using its Google Sheets link. The Tracker needs **TAPE LOG** and **VENDOR INFO AND RATES**.
3. Verify the vendor rates and choose **Apply vendor rates** after an edit. **Vendor rates applied** appears below that vendor’s button.
4. Resolve asset and timecode issues and finish the EDL Spot Check.
5. In **Cost Report**, choose **Add Cost Tabs to EDL**. If the button is disabled, the reasons and direct links back to the relevant steps appear beneath it.

## Where the tabs go

A linked Google Sheets EDL receives **COST BY SOURCE**, followed by **COST TRACKER**, within the same file. Use an account with edit access to that EDL. For an Excel EDL, Lovely Runner converts a copy of the workbook to Google Sheets and adds the tabs to the copy. The filename ends in **Cost Review**. After export, **Open Cost by Source** opens that tab directly.

A rerun in the same workbook refreshes the two report tabs created by this tool. When the workbook already has a report tab of the same name from another source, the tool asks you to rename it before proceeding.

The pricing and classification rules are documented in the v1.1 release. Vendor rates are pulled from columns A and N through R of **VENDOR INFO AND RATES**. Legal flag generation is deferred.

## Verification

Run node --test cost-engine.test.mjs in the site root. Set TLR_ABC_EDL to the original 56-row ABC text example to include the optional full frame-count check. The browser test uses simulated Google services. Live sign-in and permissions can be confirmed on the hosted site.

