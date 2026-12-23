# Writ Bundle

Turns a writ petition (.docx) and its material papers into print-ready High Court bundles.

**Live:** https://writ-bundle.replyhall-site.workers.dev

1. Upload the writ in the office format.
2. Fill a short form: filing date (today by default), the date of the representation or complaint, the posting and delivery dates, Speed Post numbers, and any missing age or occupation. One answer fills every place it belongs. Anything skipped stays blank.
3. Add all the papers together. A file named P1, P2 or like the index goes to its exhibit. One PDF holding every exhibit can be split.
4. Make the files. It numbers the papers, fills the index, chronology and check list, checks the layout, and gives one PDF per bundle plus the filled Word file and a print plan.

## Privacy

Everything runs in the browser. The writ and papers are never uploaded, and the site's content policy blocks requests to any other server. Do not commit client files to this repository.

## What goes in each bundle

R = number of respondents. Set in `plan()` in `public/js/bundles.js`.

| Bundle | Order and copies |
|---|---|
| Main | Check list, index, service certificate, court fee, writ petition with main prayer, half docket (empty), Annexure I & II, affidavit till verification, material, respondent address, batta, vakalath, half docket with main prayer |
| IA and notice | Court fee 1, take notice R, IA prayer R, IA docket R, IA half docket prayer 1, envelopes R, acknowledgment R |
| Misc | Court fee 1, rule nisi R, affidavit R, envelopes R, half docket with main prayer 1 |
| GP / Department, Office | Index, writ petition, half docket, affidavit, material, IA with interim prayer, IA docket, IA half docket prayer, half docket with main prayer |
| Division Bench | Index, writ petition, half docket, affidavit, material, half docket with main prayer |

Page 1 is the service certificate. The check list, index, dockets and batta carry no page number.

## Code

| File | Does |
|---|---|
| `public/js/docx.js` | Finds and fills the empty places in the Word file without touching the layout |
| `public/js/engine.js` | Word to PDF in the browser |
| `public/js/pages.js` | Recognises each part from the finished pages, finds page and para numbers |
| `public/js/bundles.js` | Page numbers, copies, envelopes, print order |
| `public/js/app.js` | Screens and checks |

Plain HTML, CSS and JavaScript. No build step.

## Run and deploy

```
npx wrangler dev      # try it on this computer
npx wrangler deploy   # publish to Cloudflare
```

Opening `index.html` as a file does not work: the converter needs the headers in `public/_headers`.

## Third-party parts

- LibreOffice compiled to WebAssembly, from [@matbee/libreoffice-converter](https://www.npmjs.com/package/@matbee/libreoffice-converter) 2.7.2 (MPL-2.0). The two large files are gzipped and split to fit Cloudflare's 25 MiB file limit.
- pdf-lib (MIT), PDF.js (Apache-2.0), JSZip (MIT), Anek Latin font (OFL-1.1)

Century Gothic is not included. It is read from the uploaded Word file, or from the user's own computer.
