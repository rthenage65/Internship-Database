# Internship Database conversion tools

This is an unofficial tool used for the LAS internships database at the University of Utah. It converts the database's existing internship HTML into JSON and an editable Excel workbook, then imports workbook edits and generates updated HTML. The source file `input/original.html` is read-only for these commands and is never overwritten.

## Setup

Install Node.js 20.18.1 or newer, then from this folder run:

```sh
npm install
npm run parse
```

The `xlsx` dependency is installed from SheetJS's official CDN distribution because the npm registry version is outdated.

`npm run parse` writes the complete parsed data to `data/internships.json`. Review its summary and warnings before editing. The importer and generator refuse invalid IDs, missing organization names, or unknown category assignments.

## Browser publisher

Build and preview the static browser app locally:

```sh
npm run web
```

Open [http://127.0.0.1:3000](http://127.0.0.1:3000), select the edited `.xlsx` workbook, then choose **Generate HTML**. Review the record and warning summary, and copy the result into the website editor or download `internship-listings.html`. The workbook must include the **Internships**, **Categories**, and **HTML Backup** worksheets created by `npm run export`. Workbooks up to 15 MB are processed entirely in the browser; their contents are not uploaded. The local server only serves the built static files.

Run the app with `npm run web`; do not open `public/index.html` directly or serve the `public` folder as-is. The source `public/app.js` uses CommonJS modules and is bundled into browser-ready `dist/app.js` by the build step.

The same page also includes **Update the database from form alerts**. Select the current project workbook, choose the email template matching the submission's form, paste the complete email, and queue each email. **Apply all & export** parses the queued submissions, updates matching records, adds new listings, or marks removal requests with `Action = Delete`. Match candidates use organization name, website domain, and contact email; uncertain/tied matches are left unchanged and reported for manual review. Download the updated `.xlsx` and generated `.html` after processing. Email and workbook contents stay in the browser.

The importer supports these email subjects:

| Form template | Email subject |
| --- | --- |
| Community Partner Interest Form | `Community Partner Interest Form` |
| UU CSBS Internship Update | `Submission Received for UU - CSBS - Internships - Internship Update Form` |
| Internship Database | `Internship Database` |

Select the matching template, then paste the email body from the first form question through the final answer; omit the subject, sender details, and signature. The page shows a short matching example for the selected template. After applying the queue, the summary shows which existing rows matched, the organization/domain/email signal used, which submissions had no match and became new rows, and any items needing review. New listings receive an `internship-new-NNN` ID and a matching HTML Backup baseline so they remain editable in later workbook updates. The database workbook has a fixed set of fields; form details are mapped into those existing columns. Supported major labels are added to the Categories sheet as needed; unrecognized labels are reported for review.

### GitHub Pages

The GitHub Actions workflow in `.github/workflows/pages.yml` builds and deploys the browser app when changes are pushed to `main` or `master`. In the repository settings, set **Pages → Build and deployment → Source** to **GitHub Actions**. The first workflow run publishes the site. The app is static; it does not need an Express server or backend to convert workbooks.

## Typical workflow

### First conversion

```sh
npm run parse
npm run export
```

This creates `data/internships.json` and `output/internships.xlsx`.

### Edit and publish

1. Edit the **Internships** worksheet. Keep IDs unchanged; manually added entries should have a blank ID. Email-imported entries are assigned an ID automatically. Category codes are comma-separated values such as `cat8, cat14`.
2. Empty field cells mean no information. **Missing Fields** lists the fields that were empty when the workbook was exported.
3. Use **Action = Delete** to explicitly remove an entry. If an ID row is simply removed, import restores it from **HTML Backup** and reports that it was retained.
4. Do not edit the **HTML Backup** sheet. It holds field baselines, record IDs, and the Base64-chunked page template used during import and HTML generation.
5. Run:

```sh
npm run import
npm run generate
```

The importer matches existing records by ID, safely imports edited text, and reports new/deleted/missing rows. The generator rebuilds every listing card in a consistent layout from the workbook fields, omits empty fields, and safely escapes text. It retains the page's outer filter and grid structure and checks the generated panel count; original per-card HTML and formatting are not retained.

### Commands

| Command | What it does |
| --- | --- |
| `npm run build:pages` | Bundles the static browser app into `dist/` for GitHub Pages. |
| `npm run parse` | Reads `input/original.html`; writes `data/internships.json`. |
| `npm run export` | Converts the current JSON to `output/internships.xlsx`. |
| `npm run import` | Imports `output/internships.xlsx` into `data/internships.json`. |
| `npm run generate` | Validates JSON and writes `output/updated.html`. |
| `npm run web` | Builds the browser app and serves it locally at `http://127.0.0.1:3000`. |
| `npm run all` | Runs parse, export, import, then generate as a fresh end-to-end pass. **Do not use it to process an already edited workbook**: parse/export intentionally recreate their outputs from the original source. |
| `npm run fixture` | Selects real edge-case entries from the parsed JSON and writes `test/fixture.json`. |
| `npm test` | Runs a fixture-based Excel/HTML round-trip test. |

Use the optional input/output path arguments for individual scripts when you need to test copies instead of the default project files, for example `node scripts/html-to-json.js input\copy.html data\copy.json`.

## Data preservation and validation

The JSON stores category definitions, stable IDs, category codes, editable text, structured field data, original panel baselines, and the page template. The HTML generator uses the spreadsheet field text to rebuild consistent cards rather than reusing original per-card HTML. Organization website links and category filters are generated from their workbook columns.

The workbook contains **Internships**, **Categories**, and **HTML Backup** worksheets. Missing source values are shown in **Missing Fields** rather than replaced with invented data. The compensation column has a dropdown for common values, but free-form source text remains supported.

Each conversion reports counts and warnings for malformed/missing links, missing website URLs, nonstandard panel layouts, unknown categories, and record counts. Generation stops on serious data errors or if the final HTML panel count differs from the JSON record count.

## Tests

After parsing the source, create the small real-entry fixture and run the test:

```sh
npm run parse
npm run fixture
npm test
```

The fixture includes records covering missing compensation, multiple links/paragraphs, and university file references. Tests edit a field, explicitly delete a record, add a new record, and verify that generated cards use the updated spreadsheet data.
