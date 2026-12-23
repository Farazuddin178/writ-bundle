// Reads the finished PDF back: which page is which part, and where each fact is pleaded.
import * as pdfjs from '../vendor/pdf.js';
import { norm } from './docx.js';
pdfjs.GlobalWorkerOptions.workerSrc = new URL('../vendor/pdf.worker.js', import.meta.url).href;
const FONTS = new URL('../vendor/standard_fonts/', import.meta.url).href;
export const openPdf = (bytes, password) => pdfjs.getDocument({ data: bytes.slice(), standardFontDataUrl: FONTS, password, isEvalSupported: false }).promise;

export const PARTS = [
  ['checklist', 'Check list'], ['index', 'Index'], ['service', 'Service certificate'], ['courtfee', 'Court fee'],
  ['petition', 'Writ petition with main prayer'], ['wpdocket', 'Writ half docket (empty)'], ['chronology', 'Annexure I & II (chronology)'],
  ['affidavit', 'Affidavit till verification'], ['ia', 'IA with interim prayer'], ['iadocket', 'IA docket (empty)'], ['iaprayer', 'IA half docket with interim prayer'],
  ['address', 'Respondent address'], ['batta', 'Batta'], ['notice', 'Take notice'], ['nisi', 'Rule nisi'], ['prayerdocket', 'Half docket with main prayer'],
];
export const PART = Object.fromEntries(PARTS);

export async function readPages(bytes) {
  const doc = await openPdf(bytes); const out = [];
  for (let i = 1; i <= doc.numPages; i++) {
    const pg = await doc.getPage(i); const tc = await pg.getTextContent(); const rows = [];
    for (const it of tc.items) {
      if (!it.str) continue; const x = it.transform[4], y = it.transform[5];
      let r = rows.find(r => Math.abs(r.y - y) < 3); if (!r) rows.push(r = { y, it: [] }); r.it.push([x, it.str]);
    }
    rows.sort((a, b) => b.y - a.y);
    const lines = rows.map(r => { r.it.sort((a, b) => a[0] - b[0]); return { x: (r.it.find(z => z[1].trim()) || r.it[0])[0], y: r.y, text: r.it.map(z => z[1]).join(' ').replace(/\s+/g, ' ').trim() }; }).filter(l => l.text);
    out.push({ lines, n: norm(lines.map(l => l.text).join('')), v: pg.view });
  }
  await doc.destroy(); return out;
}

export function mapParts(pages) {
  const out = []; let cur = '';
  const seen = p => out.includes(p);
  for (const { n } of pages) {
    const head = n.slice(0, 700), start = s => n.startsWith(s);
    if (n.includes('CHECKLISTFORWRIT')) cur = 'checklist';
    else if (start('SERVICECERTIFICATE')) cur = 'service';
    else if (n.length < 260 && n.includes('COURTFEE')) cur = 'courtfee';
    else if (n.includes('RUNNINGINDEX') && !seen('petition')) cur = 'index';
    else if (start('MEMORANDUMOFWRITPETITION')) cur = 'petition';
    else if (n.includes('RUNNINGINDEX') || (head.includes('CHRONOLOGY') && seen('petition') && !seen('affidavit'))) cur = 'chronology';
    else if (start('RESPONDENTADDRESS')) cur = 'address';
    else if (start('BATTA')) cur = 'batta';
    else if (start('WRITOFCOURTORDERS') || head.includes('WRITOFCOURTORDERS')) cur = 'nisi';
    else if (start('INTERLOCUTORYAPPLICATION')) cur = n.includes('TAKENOTICE') ? 'notice' : 'ia';
    else if (head.includes('INTERLOCUTORYAPPLICATION') && n.includes('DATEOFFILING')) cur = 'iaprayer';
    else if (start('DISTRICT') && n.length < 520) cur = /IANO/.test(n) ? 'iadocket' : 'wpdocket';
    else if (n.includes('DATEOFPRESENTATION') && head.includes('WRITPETITION')) cur = 'prayerdocket';
    else if (['wpdocket', 'chronology'].includes(cur) && head.includes('BETWEEN') && /^(INTHE)?HIGHCOURT/.test(n)) cur = 'affidavit';
    out.push(cur || 'checklist');
  }
  return out;
}
export const pagesOf = (map, part) => map.flatMap((p, i) => (p === part ? [i] : []));

/* ---------- where in the affidavit is it said? ---------- */
export function affidavitLines(pages, map) {
  const o = []; let on = false, para = 0;
  for (const i of pagesOf(map, 'affidavit')) for (const l of pages[i].lines) {
    if (!on) { if (/^AFFIDAVIT$/.test(norm(l.text))) on = true; continue; }
    if (/^(MAINPRAYER|INTERIMPRAYER|SWORNANDSIGNED|VERIFICATION)/.test(norm(l.text))) para = 0;
    const m = l.text.match(/^(\d{1,2})\s?\.\s+\S/); if (m && +m[1] === (para || o.reduce((a, b) => Math.max(a, b.para), 0)) + 1) para = +m[1];
    o.push({ page: i, para, text: l.text });
  }
  return o;
}
const STOP = new Set('the and for with from that this under dated were was his her their have has not nos sri smt and'.split(' '));
const words = s => [...new Set(s.toLowerCase().replace(/[^a-z0-9]+/g, ' ').split(' ').filter(w => w.length > 2 && !STOP.has(w)))];
export function findPleading(aff, desc, dated) {
  const ds = [...dated.matchAll(/(\d{1,2})[.\-/](\d{1,2})[.\-/](\d{4})/g)].map(m => `${m[1].padStart(2, '0')}.${m[2].padStart(2, '0')}.${m[3]}`);
  const W = words(desc); let best = null;
  aff.forEach((l, i) => {
    if (!l.para) return;
    const win = aff.slice(Math.max(0, i - 2), i + 5).filter(x => x.para === l.para).map(x => x.text).join(' ').toLowerCase();
    const has = ds.length && ds.some(d => l.text.replace(/[-/]/g, '.').includes(d));
    if (ds.length && !has) return;
    const score = W.filter(w => win.includes(w)).length / Math.max(W.length, 1) - (l.para === 2 ? 0.12 : 0);
    if (!best || score > best.score + 0.001) best = { page: l.page, para: l.para, score, dated: !!has };
  });
  if (!best) return null;
  if (!best.dated && best.score < 0.45) return null;
  return { ...best, sure: best.dated ? best.score > 0.25 : best.score > 0.6 };
}
export function findAverments(aff) {
  const at = re => { for (let i = 0; i < aff.length; i++) { if (!aff[i].para) continue; const s = aff[i].text + ' ' + (aff[i + 1]?.text || ''); const m = s.match(re); if (m && m.index < aff[i].text.length) return aff[i]; } return null; };
  return [at(/not filed any (?:other|similar)|no other (?:writ|proceeding)|not filed any/i), at(/no (?:other )?(?:speedy|efficacious|alternative|alternate|equally)|(?:alternative|alternate) (?:and )?(?:efficacious )?remed|other speedy|efficacious/i)];
}
export async function thumb(doc, i, width) {
  const pg = await doc.getPage(i + 1); const v0 = pg.getViewport({ scale: 1 }); const v = pg.getViewport({ scale: width / v0.width * (devicePixelRatio || 1) });
  const c = document.createElement('canvas'); c.width = v.width; c.height = v.height; await pg.render({ canvasContext: c.getContext('2d'), viewport: v }).promise; return c;
}
export async function rasterise(bytes, dpi = 200, only = null) {
  const doc = await openPdf(bytes); const o = [];
  for (let i = 1; i <= doc.numPages; i++) {
    if (only && !only.has(i - 1)) { o.push(null); continue; }
    const pg = await doc.getPage(i); const v = pg.getViewport({ scale: dpi / 72 }); const c = document.createElement('canvas'); c.width = v.width; c.height = v.height;
    const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); await pg.render({ canvasContext: g, viewport: v }).promise;
    const b = await new Promise(r => c.toBlob(r, 'image/jpeg', 0.88)); o.push({ jpg: new Uint8Array(await b.arrayBuffer()), pt: [v.width * 72 / dpi, v.height * 72 / dpi] }); c.width = 0;
  }
  await doc.destroy(); return o;
}
