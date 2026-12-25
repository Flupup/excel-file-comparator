# Excel File Comparator

Inventory exports often list the same items in different orders. This browser app matches rows by a unique ID so a move between rows does not look like a change.

Built with React, TypeScript and Vite. SheetJS and Papa Parse process spreadsheets in the browser.

Choose **Try sample data** to compare two fictional inventory exports by SKU. Expect **2 matched, 2 modified, 1 removed and 1 added** across six IDs. Inspect `005` to see Warehouse change from East to North and Quantity from 18 to 20. The third change is the quantity for `002`, from 45 to 42. The two sample CSVs are available under **How it works**.

![Sample comparison with both changes to SKU 005 expanded](docs/sample-results.png)

## Compare local files

1. Choose two UTF-8 CSV or XLSX files in any combination. Confirm the delimiter (comma, semicolon or tab) or choose a visible worksheet. Check the preview.
2. Choose a shared unique key. Review and acknowledge any columns found on only one side. At least one shared non-key field is required.
3. Compare, filter by status, search by key and inspect a row. **Export full report** downloads `comparison-report.xlsx` with all records regardless of filters or pagination.

**Summary** lists counts, key and compared and excluded columns. **Records** pairs original and updated values with source row numbers and status. **Changes** lists each modified field with both values. Missing rows have no source row number. Text is written as strings, including formula-like text. Export stops above 1.6 million cells, 32,767 UTF-16 code units per cell or 16 million across the report. Lengths include the escaping required for literal Excel sequences such as `_x0041_`.

## Matching rules

The first non-empty row supplies the headers. Names are trimmed and case-sensitive. Dropdowns mark repeated spaces with `␠` and keep the original values. Empty or duplicate names are invalid. Empty rows are skipped while preserving worksheet row numbers or CSV record numbers, including blank records. A header-only table is valid.

The comparator indexes each side in a Map and aligns shared fields by name. It walks A in source order, then appends new keys in B order. A shared ID is matched if every compared value agrees and modified once otherwise. A key change produces one removal and one addition. Styles, comments and column order are ignored.

- Keys lose surrounding whitespace only. Case, internal spaces and text zeros matter. Missing and duplicate keys block comparison. Use text for padded or long IDs. Excel may lose precision beyond 15 digits. Numeric keys must be whole numbers with at most 15 digits and General or plain integer format. Dates and booleans cannot be keys.
- CSV values stay text. Empty cells and empty strings agree. Spaces and case matter. Excel numbers use their underlying JavaScript number string and booleans use `TRUE` or `FALSE`. Numeric 42 matches `42`, while `042` and `42.00` remain distinct. No currency, locale or CSV date inference is applied.
- In non-key text, CRLF and LF line breaks compare equally. A standalone CR, blank lines and repeated spaces remain significant. Display and export use the parsed values. Excel readers may normalize line endings.
- Explicit XLSX dates and date-formatted serials use ISO text in the 1900 and 1904 systems. Serial times round to the nearest millisecond. Midnight becomes a date. Other times retain seconds and, when nonzero, three fractional digits without local timezone conversion. Use ISO dates or datetimes with a `T` separator and optional UTC `Z`. Export numeric timezone offsets, times without dates, durations and dates outside the workbook's calendar range as text. Excel's fictitious 1900 leap day is rejected.

## Limits and privacy

Use trusted, flat, values-only tables. The app includes hidden and filtered rows on the selected sheet. Unmerge cells and remove formulas and spreadsheet errors before comparing. Macros, encrypted workbooks, legacy formats and remote imports are unsupported.

Each file is limited to 5 MiB. The selected range may contain up to 10,000 data rows, 100 columns and 200,000 rectangular data cells including gaps. XLSX archives are limited to 500 entries and 32 MiB expanded across the workbook. A worker parses files and builds reports with a 30-second timeout per job. Cancel resets both inputs. Complex or malformed archives can still exhaust memory, and format checks cannot detect every damaged or disguised file.

Files, queries and results stay in browser memory. The app does not upload inputs, save history or use analytics. A static host receives page and asset requests. Reset releases app references without guaranteeing memory erasure. Downloads remain on your device. Avoid confidential files on public demos.

## Run locally

Use a security-patched Node.js LTS release with npm. For Node.js 26, use [26.15.1 or later](https://nodejs.org/en/blog/vulnerability/december-2026-json-parse-vulnerability). Tested with Node.js 26.15.1 and npm 11.21.3. Node.js 24 LTS is expected to work but has not been tested here. Installation needs the npm registry and the [official SheetJS distribution](https://docs.sheetjs.com/docs/getting-started/installation/nodejs/). Runtime dependencies are bundled locally.

```sh
npm ci --ignore-scripts
npm run dev
```

Open the local URL printed by Vite. For verification and a production preview, run the following commands.

```sh
npm run lint
npm run typecheck
npm test
npm run build
npm run preview
```

After building, `npm run smoke` runs an optional headless test with an existing Microsoft Edge installation at desktop and phone widths. It serves the build on loopback under `/excel-file-comparator/`. The static output in `dist/` uses relative asset paths.

## Licenses

Original code is released under the [MIT License](LICENSE). See [third-party notices](THIRD_PARTY_NOTICES.md) for bundled software, including SheetJS Community Edition.
