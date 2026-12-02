# geeSheets

A spreadsheet app with an Excel-style interface that opens and saves Excel files and, after you sign in with Google, works directly on your Google Sheets. Built with Electron.

- Opens and saves `.xlsx`, and opens `.xls`, `.ods`, `.csv` and `.tsv`. Exports to PDF, CSV and HTML.
- About 380 formula functions, with autocomplete, argument tips, Insert Function, named ranges, and trace precedents/dependents
- Formatting, borders, merged cells, number formats, cell styles, and conditional formatting with data bars, color scales and icon sets
- Sorting, filters, data validation (dropdown chips and checkboxes like Google Sheets), remove duplicates, text to columns, and fill series
- Charts, pictures, text boxes, comments/notes, freeze panes, sheet protection, and page setup for printing
- Templates: budget, calendars, loan amortization, formula tutorial

## Google Sheets

Sign in under **File → Account** to see the spreadsheets in your Google Drive, including the ones shared with you. geeSheets saves your edits back to Google a moment after you make them, and changes made by other people appear on their own within a few seconds. Excel files stored in Drive are opened too, and saved back to Drive as `.xlsx`. A spreadsheet shared with you as view-only opens read-only.

Google only lets an app sign in with its own OAuth client, so you set one up once (free, about 5 minutes):

1. In the [Google Cloud Console](https://console.cloud.google.com/projectcreate), create a project.
2. Enable the [Google Sheets API](https://console.cloud.google.com/apis/library/sheets.googleapis.com) and the [Google Drive API](https://console.cloud.google.com/apis/library/drive.googleapis.com).
3. Under **Google Auth Platform** (the OAuth consent screen), pick **External**, fill in the app name and your email, and add yourself as a **test user**.
4. In [Clients](https://console.cloud.google.com/auth/clients), choose **Create client** → **Desktop app**, then **Download JSON**.
5. In geeSheets, go to **File → Account → Import client file** and pick that file. Then click **Sign in with Google**.

Your password is typed only on Google's page in your browser. The sign-in token is stored encrypted on your computer, and geeSheets only sends requests to Google's Sheets and Drive APIs.

Functions that only exist in Google Sheets (for example `GOOGLEFINANCE` or `IMPORTRANGE`) keep the value Google calculated.

## Install

- Debian/Ubuntu: see [gee-apps](https://github.com/Mwixy/gee-apps) (`sudo apt install geesheets`)
- Windows: installer and zip on the [releases page](https://github.com/Mwixy/geeSheets/releases)

## Develop

```sh
npm install
npm start
npm test                                   # formula engine + Google sync tests
npm run selftest -- input.xlsx output.xlsx # import + export round trip
npm run dist          # Linux .deb, AppImage and snap
npm run dist:win      # Windows installer and zip
```

The Google sync test (`npm run test:google`) runs geeSheets against a local stand-in for Google's sign-in, Drive and Sheets APIs (`scripts/mock-google.js`), so it needs no Google account.

MIT licensed.
