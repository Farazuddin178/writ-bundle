# Writ Bundle

Turns a writ petition (.docx) and its material papers into print-ready High Court bundles.

**Live:** https://writ-bundle.replyhall-site.workers.dev

1. **Writ.** Choose the Word file. The real pages show beside the form, with every blank in yellow.
2. **Blanks.** Fill a blank in the form or press it on the page. One answer fills every place it belongs. Anything skipped stays blank.
3. **Papers.** Add photos, scans and PDFs together, in any order. Each page is read on this computer, turned upright, and placed with its exhibit. Doubtful ones are tagged to check. If the papers go in by hand, give the number of pages.
4. **Print.** Makes one PDF per bundle, the filled Word file and a print plan, after checking the numbers, index and layout.

On opening, the writ is corrected if a prayer is split into paras, respondents are out of line, or respondents and grounds have no space between them.

## Privacy

Everything runs in the browser. The writ and papers are never uploaded, and the site's content policy blocks requests to any other server. Do not commit client files to this repository.

## What goes in each bundle

R = number of respondents. Set in `plan()` in `public/js/bundles.js`.

| Bundle | Order and copies |
|---|---|
| Main | Check list, index, service certificate, court fee, writ petition with main prayer, half docket (empty), Annexure I & II, affidavit till verification, material, respondent address, batta, vakalath, half docket with main prayer |
| IA and notice | Court fee 1, take notice R, IA prayer R, IA docket R, IA half docket prayer 1, envelopes R, acknowledgment R |
| Misc | Court fee 1, rule nisi R, affidavit R, envelopes R, half docket with main prayer 1 |
| GP / Department | Index, writ petition, half docket, affidavit, material, IA with interim prayer, IA docket, IA half docket prayer, half docket with main prayer |
| Office | As GP, without the material unless asked. The index is the full index of the main bundle |
| Division Bench | Index, writ petition, half docket, affidavit, material, half docket with main prayer |

Page 1 is the service certificate. The check list, index, dockets and batta carry no page number.

## Code

| File | Does |
|---|---|
| `public/js/docx.js` | Finds and fills the empty places in the Word file without touching the layout |
| `public/js/engine.js` | Word to PDF in the browser |
| `public/js/pages.js` | Recognises each part from the finished pages, finds page and para numbers |
| `public/js/bundles.js` | Page numbers, copies, envelopes, print order |
| `public/js/build.js` | Page numbers, index, chronology, checks, finished files |
| `public/js/viewer.js` | The live pages and the marks on them |
| `public/js/reader.js` | Reads added pages and matches them to exhibits |
| `public/js/app.js` | Screens |

Plain HTML, CSS and JavaScript. No build step.

## Run and deploy

```
npx wrangler dev      # try it on this computer
npx wrangler deploy   # publish to Cloudflare
```

Opening `index.html` as a file does not work: the converter needs the headers in `public/_headers`.

## Third-party parts

- LibreOffice compiled to WebAssembly, from [@matbee/libreoffice-converter](https://www.npmjs.com/package/@matbee/libreoffice-converter) 2.7.2 (MPL-2.0). The two large files are gzipped and split to fit Cloudflare's 25 MiB file limit.
- Tesseract.js 7 with English data (Apache-2.0), in `public/reader`
- pdf-lib (MIT), PDF.js (Apache-2.0), JSZip (MIT), Schibsted Grotesk font (OFL-1.1)

Century Gothic is not included. It is read from the uploaded Word file, or from the user's own computer.
