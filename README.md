# Writ Bundle

Turns a writ petition (.docx) and its material papers into print-ready High Court bundles.

**Live:** https://writ-bundle.replyhall-site.workers.dev

1. Upload the writ in the office format.
2. Tick what to build: Main bundle, IA and notice set, Misc set (rule nisi), GP / Department, Division Bench, Office copy.
3. Fill the empty places it finds (filing date, representation dates, posting and delivery, Speed Post numbers, ages, W.P. number). Each is asked once.
4. Add the material papers for each exhibit (PDF, photo or Word) and the vakalath.
5. Build. It numbers the papers, fills the index, chronology and check list, checks the layout, and gives one PDF per bundle plus the filled Word file and a print plan.

## Privacy

Everything runs in the browser. The writ and papers are never uploaded, and the site's content policy blocks requests to any other server. Do not commit client files to this repository.

## What goes in each bundle

R = number of respondents. Set in `plan()` in `public/js/bundles.js`.

| Bundle | Order and copies |
|---|---|
| Main | Check list, index, service certificate, court fee, writ petition with main prayer, half docket (empty), Annexure I & II, affidavit till verification, material, respondent address, batta, vakalath, half docket with main prayer |
| IA and notice | Court fee 1, take notice R, IA prayer R, IA docket R, IA half docket prayer 1, envelopes R, acknowledgment R |
| Misc | Court fee 1, rule nisi R, affidavit R, envelopes R, half docket with main prayer 1 |
| GP, Division Bench, Office | Index, writ petition, half docket, affidavit, material, half docket with main prayer |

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
- pdf-lib (MIT), PDF.js (Apache-2.0), JSZip (MIT), Geist fonts (OFL-1.1)

Century Gothic is not included. It is read from the uploaded Word file, or from the user's own computer.
