# Free Label Maker for Addresses

A completely free, web-based tool to generate address labels for Avery and compatible label sheets. No installation required - works entirely in your browser!

## Try It Now

🔗 **[Open Label Maker](https://blondfrogs.github.io/label-maker/)**

## Features

- 📋 **Multiple Label Templates** - Support for 6+ popular Avery formats
  - Avery 8160/5160 - Standard Address (30 per sheet) ⭐ Most Popular
  - Avery 5162/8162 - Wide Address (14 per sheet)
  - Avery 5167/8167 - Return Address (80 per sheet!)
  - Avery 5161, 5163, 5164 - Various sizes
- 🖨️ **Label Printers Too** - One label per page for DYMO LabelWriter, Brother QL and 4 × 6 thermal printers, or any custom size
- 📄 **Two Input Methods**
  - Upload CSV, TSV or Excel (.xlsx/.xls) files (drag & drop)
  - Paste the link to a Google Sheet shared as "Anyone with the link"
  - Manual entry directly in the browser
- 💾 **PDF Output** - Perfect for Google Docs, Word, and all platforms
- 🌍 **International Characters** - Accented Latin, Greek and Cyrillic text prints correctly
- 🖼️ **Icons** - Preset icons, emoji, or your own SVG, PNG or JPG on return labels
- 🔒 **100% Client-Side** - Your data never leaves your browser
- ✨ **No Installation** - No sign-up, no downloads, completely free
- 🏪 **Works with Store Brands** - Compatible with Office Depot, Staples, and generic labels

## How to Use

The page has three steps.

### 1. Add your addresses

Pick one of the tabs:

- **Upload File** - drag and drop a CSV, TSV or Excel file (or click to browse). You can also paste the link to a Google Sheet: in Google Sheets click Share, set General access to "Anyone with the link", copy the link while the tab with your addresses is open, paste it in and click Load. Private sheets cannot be read; download them as CSV or Excel and upload the file instead.
- **Manual Entry** - type addresses one at a time.
- **Return Address** - fill in one address to get a full sheet of identical labels, optionally with an icon, emoji or your own image (SVG, PNG or JPG). The image keeps its own shape, can be resized with a slider and dragged into place, and is remembered for next time.

Uploaded addresses appear in a review list where each can be edited or deleted. Addresses that look incomplete (no street, no ZIP...) are flagged, and so are duplicates, with a one-click "Remove". "How your columns were read" shows which column was used for each part of the address; if the app had to guess, it opens automatically so you can correct it.

### 2. Choose your labels

Choose the paper size and label template. Each address is centered across its label as a block (its lines still line up on the left), which leaves the most room if a printer prints slightly off. "More options" can centre each line or put the address at the left edge instead, make the text smaller or larger, and also holds the font and Skip Labels, which leaves the first few positions blank so a partly used sheet can be finished; a small picture shows which positions will be skipped.

#### Label printers

The template list has a second group, "Label printers (one label per page)", for printers that take a roll of labels instead of a sheet. Each label becomes its own page, sized to the label:

| Printer | Labels |
| --- | --- |
| DYMO LabelWriter | 30252 Address (3.5" × 1.125"), 30321 Large Address (3.5" × 1.4"), 30323 Shipping (4" × 2.125"), 30857 Name Badge / Shipping (4" × 2.25"), 30256 Large Shipping (4" × 2.3125"), 30330 Return Address (2" × 0.75") |
| Brother QL | DK-1201 (3.54" × 1.14"), DK-1208 (3.54" × 1.5"), DK-1209 (2.44" × 1.14"), DK-1202 (3.94" × 2.44") |
| Thermal (Zebra, Rollo, DYMO 4XL/5XL...) | 4" × 6", 4" × 3", 4" × 2", 2.25" × 1.25" |
| Anything else | "Custom size": type the width and height in inches or mm |

"Copies of each label" replaces Skip Labels and "fill the sheet". When printing, choose the label as the paper size in the print dialog and print at 100%. If the text comes out sideways, switch between portrait and landscape there. These sizes were checked against the PDF, not on the printers themselves.

Your template, font, text position and text size are remembered in your browser for next time.

### 3. Check and download

A preview shows each page exactly as the PDF lays it out, and updates as you change anything above. Before you have added any addresses, **Show a test sheet** fills the chosen template with sample addresses, so you can see the layout or print it on plain paper to check the alignment. Click **Download PDF**, then print at 100% scale. Your list stays in place, so you can change the template or font and download again.

## File Format

Your CSV, TSV or Excel file should have this format (for Excel, the first sheet is read and its first row is the header):

```csv
Fullname,Address,City State Zip Code
John Smith,123 Main St,New York NY 10001
Jane Doe,456 Oak Ave,Boston MA 02101
```

Or with separate columns:

```csv
Fullname,Address,City,State,Zip
John Smith,123 Main St,New York,NY,10001
Jane Doe,456 Oak Ave,Boston,MA,02101
```

Columns are matched by their headings, so they can be in any order and extra columns are ignored. Recognised headings include First Name, Last Name, Fullname/Name, Address 1, Address 2, City, State (or County/Region), Zip/Postal Code/Postcode and Country. Files with unrecognised headings are read by column position, as shown above. Comma, tab and semicolon separated files all work.

## About Avery 8160

Avery 8160 labels are standard mailing labels with these specifications:
- **Label size:** 1" × 2⅝"
- **Labels per sheet:** 30 (3 columns × 10 rows)
- **Sheet size:** 8.5" × 11" (standard letter)

## Technical Details

Built with:
- Pure HTML, CSS, and JavaScript
- [jsPDF](https://github.com/parallax/jsPDF) library for PDF generation
- [DejaVu Fonts](https://dejavu-fonts.github.io/), embedded only when an address needs characters the built-in PDF fonts lack (Chinese, Japanese, Korean, Arabic and Hebrew are not supported)
- Exact Avery 8160 specifications (0.5" top margin, 0.19" side margins, 2.75" horizontal pitch)
- No backend required - fully static

## Security and privacy

- **Nothing is loaded from other servers unless you ask.** The one exception is the Google Sheets link box: when you paste a link and click Load, that sheet is downloaded from Google straight to your browser (no cookies are sent, and nothing is uploaded). jsPDF, SheetJS, the emoji picker and the fonts are all in the `vendor/` folder (versions and sources are listed in [vendor/README.md](vendor/README.md)), so the app also works offline.
- A Content-Security-Policy in `index.html` only allows files from the site itself (plus downloads from Google Sheets) and blocks inline scripts.
- Text from uploaded files is escaped before it is shown on the page.
- Addresses you enter are remembered in your browser's local storage so they are there next time. The "Forget saved addresses" link at the bottom of the page removes them.

## Search engines and AI assistants

The page carries a description, sharing tags and schema.org `WebApplication` data, and [llms.txt](llms.txt) describes the tool in plain text for AI assistants: what it does and cannot do, the file format, the templates and the steps to make labels. Keep `llms.txt` in step with the app when templates or input methods change (a test checks the template list).

`sitemap.xml` lists the site's one page, for submitting in Google Search Console. The "Questions and answers" section at the bottom of the page is there partly so search engines have real text to match. `favicon.svg` is the site icon; `node tools/make-favicon.mjs` regenerates the PNG versions from it.

`og-image.png` is the picture shown when the site's link is shared. Its source is `tools/og-image.html`; after editing that, regenerate the picture with `node tools/make-og-image.mjs`.

A `robots.txt` in this repository would have no effect, because crawlers only read it from the root of `blondfrogs.github.io`.

## Local Development

Simply open `index.html` in any modern web browser. No build process or dependencies to install!

When the page is opened straight from disk, browsers will not load the emoji picker, so a plain "type or paste an emoji" box is shown instead, and the Google Sheets link box is hidden because Google refuses downloads to local files. To get the full picker, serve the folder:

```bash
python3 -m http.server 8000
```

### Code layout

The app's JavaScript is in `js/`, one file per feature, loaded as plain scripts in the order listed at the bottom of `index.html`:

| File | What it holds |
| --- | --- |
| `core.js` | Shared state, page elements and small helpers (loaded first) |
| `label-printers.js` | Label-printer templates: one label per page, copies, custom size |
| `parsing.js` | Reading CSV/TSV, spreadsheets and Google Sheets links; column matching; address formatting |
| `settings.js` | Step 2: paper size, template, Skip Labels, font |
| `return-icons.js` | Return Address tab: icons, emoji, custom image |
| `return-preview.js` | Return Address tab: the form and single-label preview |
| `return-icon-memory.js` | Remembering the return-label icon, image, size and position between visits |
| `duplicates.js` | Finding, flagging and removing duplicate addresses |
| `address-lists.js` | Review-list rows, the add/edit form and CSV export shared by Upload and Manual |
| `upload.js` | Upload File tab: loading files and sheets, the column panel, the review list |
| `manual.js` | Manual Entry tab |
| `examples.js` | Sample addresses, example downloads, file-format help |
| `pdf.js` | Building and downloading the PDF |
| `sheet-preview.js` | Step 3: the page preview |
| `main.js` | Button wiring, tabs and start-up (loaded last) |

New features go in the file for their area, or a new file added to that list.

### Tests

The browser tests use [Playwright](https://playwright.dev/) and run on every pull request.

```bash
npm install
npx playwright install chromium   # or skip this and run: PW_CHANNEL=chrome npm test
npm test
```

## Docker

To run in a Docker container:

```bash
# Build the image
docker build -t label-maker .

# Run the container
docker run -p 8080:8080 label-maker
```

Then open http://localhost:8080 in your browser.

## Printing Instructions

**Important:** For perfect alignment:
- Print at **100% scale** (Actual Size) - NOT "Fit to Page"
- Use **US Letter** (8.5" × 11") paper size
- **Test first** - Print one page on regular paper and hold it up to your label sheet to verify alignment
- Do not override margins in printer settings

## License

MIT License - Completely free to use, modify, and distribute! See [LICENSE](LICENSE) file for details.

This tool is provided as-is with no warranty. Use at your own risk.

## Contributing

Issues and pull requests are welcome! This is an open-source project maintained by the community.

## Credits

- Built with [jsPDF](https://github.com/parallax/jsPDF) for PDF generation
- [SheetJS](https://sheetjs.com/) for reading and writing Excel files
- [emoji-picker-element](https://github.com/nolanlawson/emoji-picker-element) for the emoji picker
- [DejaVu Fonts](https://dejavu-fonts.github.io/) for international characters
- Avery is a registered trademark of Avery Dennison Corporation
- This is an independent tool not affiliated with Avery
