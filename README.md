# EPF Reporting

A Google Sheets-integrated Google Apps Script project to pull coverage and embargo data from EBSCO Publication Finder API.

## Spreadsheet (File) setup

1. Open Extensions > Apps Script.
1. In Editor, paste in the contents of Code.js.  (Or sync the code with [Clasp](https://developers.google.com/apps-script/guides/clasp).)
1. In Project settings, create two Script Properties.
    - epf_username: The EBSCO Publication Finder API username
    - epf_password: The EBSCO Publication Finder API password, base64 encoded for obscurity

## Sheet (Tab) Setup

- The first row should contain column headers.
  - For each vendor whose data matters, there should be a pair of consecutive columns with headers like `{vendorid} Coverage`, `{vendorid} Embargo`, where `{vendorid}` is the Vendor ID returned by the EBSCO Publication Finder API.
  - There should be one column header `Data Loaded`, which the application uses to track its progress.
  - Any other columns will be ignored.
- Each row (after the header) will represent a publication in the knowledge base. 
  - The first column should be pre-filled with the KBID (Knowledge Base ID) of each publication.

![Header row and first data row as described above](docs/header_and_first_row.png)

## Usage

1. Set up the sheet as described above.
1. Open EBSCO PubFinder > Load Coverage.
![Google Sheets menu bar, including an "EBSCO PubFinder" menu with a "Load Coverage" menu item](docs/menu.png)
1. A batch of 100 rows will be loaded.  Re-select the menu item to load the next batch.  This should avoid the [6-minute runtime limit](https://developers.google.com/apps-script/guides/services/quotas).
