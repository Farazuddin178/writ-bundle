// Reads the added pages (photos, scans, PDFs) on this computer, turns them upright, and finds which exhibit each belongs to.
import { openPdf } from './pages.js';
const at = f => new URL(`../reader/${f}`, import.meta.url).href;
let pool = null;
async function readers() {
  pool ??= (async () => {
    const { createWorker } = await import('../reader/tesseract.esm.min.js').then(m => m.default || m);
    const n = Math.min(3, Math.max(1, (navigator.hardwareConcurrency || 2) - 1));
    const one = () => createWorker('eng', 1, { workerPath: at('worker.min.js'), corePath: at('').replace(/\/$/, ''), langPath: at('').replace(/\/$/, ''), workerBlobURL: false, gzip: true });
    const first = await one(); const list = [first]; const rest = Array.from({ length: n - 1 }, () => one().then(w => { list.push(w); free.push(w); next(); }).catch(() => {}));
    const free = [first], wait = []; const next = () => { while (free.length && wait.length) wait.shift()(free.pop()); };
    return { take: () => new Promise(r => { wait.push(r); next(); }), give: w => { free.push(w); next(); }, rest };
  })();
  pool.catch(() => { pool = null; }); return pool;
}
async function picture(g, side = 1500) {
  let src, w, h, end = () => {};
  if (g.jpg) { src = await createImageBitmap(new Blob([g.jpg], { type: 'image/jpeg' })); w = src.width; h = src.height; end = () => src.close(); const k = Math.min(2, side / Math.max(w, h)); const c = document.createElement('canvas'); c.width = Math.round(w * k); c.height = Math.round(h * k); const x = c.getContext('2d'); x.imageSmoothingQuality = 'high'; x.drawImage(src, 0, 0, c.width, c.height); end(); return c; }
  const d = await openPdf(g.pdf), p = await d.getPage(g.i + 1), v0 = p.getViewport({ scale: 1 }), v = p.getViewport({ scale: side / Math.max(v0.width, v0.height) }); const c = document.createElement('canvas'); c.width = v.width; c.height = v.height; const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); await p.render({ canvasContext: x, viewport: v }).promise; await d.destroy(); return c;
}
const turned = (c, deg) => { if (!deg) return c; const o = document.createElement('canvas'), s = deg % 180; o.width = s ? c.height : c.width; o.height = s ? c.width : c.height; const g = o.getContext('2d'); g.translate(o.width / 2, o.height / 2); g.rotate(deg * Math.PI / 180); g.drawImage(c, -c.width / 2, -c.height / 2); return o; };
const good = t => (t.match(/\b[A-Za-z]{3,}\b/g) || []).filter(w => /[aeiouy]/i.test(w) && !/(.)\1\1/.test(w)).length;
/* the words on one page; a sideways photo is turned upright as well */
export async function readPage(g) {
  if (g.pdf) { const d = await openPdf(g.pdf); const t = (await (await d.getPage(g.i + 1)).getTextContent()).items.map(x => x.str).join(' '); await d.destroy(); if (good(t) > 12) return { text: t, turn: null }; }
  const p = await readers(), w = await p.take();
  try {
    let c = await picture(g); const go = async deg => { const { data } = await w.recognize(turned(c, deg)); return { text: data.text, n: good(data.text) * (data.confidence / 100), turn: deg }; };
    let best = await go(0); if (best.n < 45) { const small = await picture(g, 1300), quick = async deg => { const { data } = await w.recognize(turned(small, deg)); return good(data.text) * data.confidence / 100; }; let top = await quick(0), at = 0; for (const deg of [90, 270, 180]) { const n = await quick(deg); if (n > top * 1.35 + 3) { top = n; at = deg; } if (top > 60) break; } if (at) { const r = await go(at); if (r.n > best.n) best = r; } }
    if (best.n < 45) { c = await picture(g, 2600); const r = await go(best.n > 14 ? best.turn : 0); if (r.n > best.n || best.n < 14) best = r; }   // small or faint print: once more, larger
    const wide = best.turn % 180 && c.height >= c.width;   // a sheet printed sideways stays full size, as it is bound
    return { text: best.text, turn: best.n > 14 && !wide ? best.turn : 0 };
  } finally { p.give(w); }
}

export const inOrder = files => [...files].sort((a, b) => a.name.replace(/\.\w+$/, '').localeCompare(b.name.replace(/\.\w+$/, ''), undefined, { numeric: true }));

/* ---------- which exhibit is it? ---------- */
const MON = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];
const flat = s => s.toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
const SKIP = new Set('the and for with from that this under dated were was his her their have has not nos no sri smt mr mrs of in on to by at as is are out all any said into copy copies paper papers document documents hon ble court petitioner petitioners respondent respondents rs per'.split(' '));
const words = s => [...new Set(flat(s).split(' ').filter(w => w.length > 2 && !SKIP.has(w)))];
const LETTER = /letter|representation|reply|complaint|application|request/i, LETTERLY = /respected\s+sir|dear\s+sir|thanking\s+you|yours\s+(?:faithfully|sincerely)|\bsub(?:ject)?\s*[:;]/i;
const dates = s => [...s.matchAll(/(\d{1,2})[.\-/](\d{1,2})[.\-/](\d{4})/g)].map(m => [+m[1], +m[2], +m[3]]).filter(d => d[1] >= 1 && d[1] <= 12);
const like = (a, b) => a === b || (a.length > 5 && b.length > 5 && (a.startsWith(b.slice(0, -1)) || b.startsWith(a.slice(0, -1))));
function hasDate(t, [d, m, y]) {      // 22-09-2021, 2021-09-22, 1/12/26, 22nd day of September 2021, July 26, 2022
  const D = `0?${d}`, M = `0?${m}`, Y = `(?:${y}|${y % 100})`, N = `${MON[m - 1].slice(0, 3)}[a-z]*`;
  return new RegExp(`(?<!\\d)(?:${D}\\s?[./|\\- ]\\s?${M}\\s?[./|\\- ]\\s?${Y}|${y}\\s?[./\\-]\\s?${M}\\s?[./\\-]\\s?${D}|${D}\\s?(?:st|nd|rd|th|")?\\s*(?:day\\s+of\\s+)?${N}[,.\\s]+${y}|${N}\\s+${D}(?:st|nd|rd|th)?[,.\\s]+${y})(?!\\d)`, 'i').test(t);
}
/* ex: [{id, desc, paper}], events: chronology [{desc, dated}], pages: [{text, file, name}] in the order added → [{ex, sure}] */
export function sortPages(ex, events, pages) {
  if (!ex.length) return pages.map(() => ({ ex: null, sure: true }));
  const prof = ex.map(x => {
    const ds = dates(x.paper), ev = events.filter(e => dates(e.dated).some(d => ds.some(z => z.join() === d.join()))); const own = words(x.desc), W = new Map(); own.forEach(w => W.set(w, 3)); ev.forEach(e => words(e.desc).forEach(w => W.has(w) || W.set(w, 1)));
    return { ds, W, own, nums: [...new Set((x.desc + ' ' + ev.map(e => e.desc).join(' ')).match(/\d{3,}(?:\/\d{2,4})?/g) || [])] };
  });
  const df = w => prof.filter(p => [...p.W.keys()].some(k => like(k, w))).length, N = ex.length;
  const score = pages.map(pg => {
    const raw = pg.text || '', f = flat(raw), set = new Set(f.split(' ')), arr = [...set]; const head = flat(raw.split('\n').filter(l => l.trim()).slice(0, 14).join(' ')); const title = flat(raw.split('\n').map(l => l.trim()).filter(l => l.length < 48 && l.replace(/[^A-Z]/g, '').length > l.replace(/[^a-z]/g, '').length * 2 && /[A-Z]{5}/.test(l)).join(' ')), isNotice = /^\W*NOTICE\W*$/m.test(raw); const caps = flat((raw.match(/\b[A-Z][A-Z .&-]{5,}\b/g) || []).join(' ')); const m = (pg.name || '').match(/(?:^|[^a-z0-9])p[\s_.-]?(\d{1,2})(?![\d])/i);
    return prof.map((p, k) => {
      if (m && ex[k].id === `P${+m[1]}`) return 99;
      let s = 0, got = 0, ev = 0; for (const [w, v] of p.W) { const hit = set.has(w) || (w.length > 5 && arr.some(a => like(a, w))); if (!hit) continue; const rare = Math.log(1 + N / df(w)); if (v === 1) { ev += rare * 0.5; continue; } s += 1.5 * rare; { got++; if (title.split(' ').some(a => like(a, w))) s += 1.8 * rare; else if (caps.includes(w)) s += 1.1 * rare; else if (head.includes(w)) s += 0.5 * rare; } }
      s += Math.min(3, ev); if (LETTER.test(ex[k].desc) && LETTERLY.test(raw) && !isNotice) s += 3; if (isNotice && /notice/i.test(ex[k].desc)) s += 5;
      if (p.own.length > 1 && got === p.own.length) s += 2.5; if (words(pg.name || '').some(w => p.own.some(o => like(o, w)))) s += 5;
      const phrase = flat(ex[k].desc).replace(/\b(the|of|no|\d+)\b/g, ' ').replace(/\s+/g, ' ').trim(); if (phrase.length > 8 && f.replace(/\b(the|of|no|\d+)\b/g, ' ').replace(/\s+/g, ' ').includes(phrase)) s += 4;
      if (p.ds.some(d => hasDate(raw, d))) s += 3.2; if (p.ds.some(d => hasDate(raw.slice(0, Math.max(500, raw.length * 0.45)), d))) s += 2.4; for (const n of p.nums) if (n.includes('/') ? raw.replace(/\s/g, '').includes(n) : new RegExp(`(?<!\\d)${n}(?!\\d)`).test(raw)) s += n.includes('/') || +n > 2100 ? 2.2 : 0.7;
      return s;
    });
  });
  // best path through the pages: a page usually belongs with the page before it, most of all inside one file
  const letter = i => i > 0 && /(?:respected|dear)\s+sir|^\W*From\b[\s\S]{20,500}^\W*To\b/im.test(pages[i - 1].text || '') && !/thanking\s+you|yours\s+faith/i.test(pages[i - 1].text || '') && /thanking\s+you|yours\s+faith/i.test(pages[i].text || '') && !/(?:respected|dear)\s+sir/i.test(pages[i].text || '');
  const follows = pages.map((_, i) => letter(i)); follows.forEach((f, i) => { if (f && score[i].every(x => x < 99)) score[i] = score[i].map(() => 0); });   // page 2 of a letter goes with page 1, whatever it talks about
  const files = [...new Set(pages.map(p => p.file))], even = files.length === N; const V = [], B = [];
  pages.forEach((pg, i) => { const stay = i && pages[i - 1].file === pg.file ? 4.5 : follows[i] ? 30 : 1.6; V[i] = []; B[i] = []; for (let k = 0; k < N; k++) { const s = score[i][k] + (even && files.indexOf(pg.file) === k ? 1.5 : 0); if (!i) { V[i][k] = s; B[i][k] = -1; continue; } let b = 0, bv = -1e9; for (let j = 0; j < N; j++) { const v = V[i - 1][j] + (j === k ? stay : pages[i - 1].file === pg.file && k === j + 1 ? 1 : 0); if (v > bv) { bv = v; b = j; } } V[i][k] = bv + s; B[i][k] = b; } });
  const out = []; let k = pages.length ? V.at(-1).indexOf(Math.max(...V.at(-1))) : 0; for (let i = pages.length - 1; i >= 0; i--) { out[i] = k; k = B[i][k]; }
  return pages.map((pg, i) => { const s = score[i], me = s[out[i]], other = Math.max(...s.filter((_, j) => j !== out[i]), 0); if (/vakalat/i.test((pg.text || '').slice(0, 600)) || /vakal/i.test(pg.name || '')) return { ex: 'V', sure: true }; const kept = follows[i] && out[i] === out[i - 1]; return { ex: ex[out[i]].id, sure: !!kept || (me >= 4 && me > other * 1.12), score: s.map(x => +x.toFixed(1)) }; });
}
