// Numbers the papers and puts every bundle together in the office's print order.
import { PDFDocument, StandardFonts, rgb, degrees, PDFName, PDFDict } from '../vendor/pdf-lib.js';
import { rasterise, openPdf } from './pages.js';
export const A4 = [595.28, 841.89];

/* ---------- papers ---------- */
// Every uploaded paper becomes A4 pages: {embed-ready} list of {doc bytes, index} or {jpg}
export async function readPaper(file, toPdf) {
  const name = file.name.toLowerCase(); const buf = new Uint8Array(await file.arrayBuffer());
  if (/\.(jpe?g|png|webp|bmp|gif|heic|heif)$/.test(name) || /^image\//.test(file.type)) {
    let bmp; try { bmp = await createImageBitmap(file, { imageOrientation: 'from-image' }); } catch { throw new Error(`${file.name}: this photo type cannot be opened. Save it as JPG or PDF.`); }
    const k = Math.min(1, 2600 / Math.max(bmp.width, bmp.height)); const c = document.createElement('canvas'); c.width = Math.round(bmp.width * k); c.height = Math.round(bmp.height * k);
    const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.drawImage(bmp, 0, 0, c.width, c.height);
    const b = await new Promise(r => c.toBlob(r, 'image/jpeg', 0.9)); return { name: file.name, pages: [{ jpg: new Uint8Array(await b.arrayBuffer()) }] };
  }
  if (/\.docx$/.test(name)) return readPdfBytes(file.name, await toPdf(buf, 'paper.docx'));
  if (/\.pdf$/.test(name) || (buf[0] === 0x25 && buf[1] === 0x50)) return readPdfBytes(file.name, buf);
  throw new Error(`${file.name}: use a PDF, a photo (JPG or PNG) or a Word .docx file.`);
}
async function readPdfBytes(name, buf) {
  let count; try { const t = await openPdf(buf); count = t.numPages; await t.destroy(); } catch (e) { throw new Error(/password/i.test(e.message + e.name) ? `${name}: this PDF is locked with a password. Open it, print it to PDF, and add that copy.` : `${name}: this PDF is damaged and cannot be opened.`); }
  let doc = null; try { doc = await PDFDocument.load(buf); if (doc.getPageCount() !== count) doc = null; } catch { doc = null; }
  if (!doc) return { name, pages: await rasterise(buf) };
  const flat = new Set();   // stamps, signatures and form entries are drawn into the page so they are not lost
  doc.getPages().forEach((p, i) => {
    const an = p.node.Annots(); if (!p.node.Contents()) { flat.add(i); return; } if (!an) return;
    for (let j = 0; j < an.size(); j++) { const a = an.lookup(j); if (a instanceof PDFDict && String(a.get(PDFName.of('Subtype'))) !== '/Link') { flat.add(i); break; } }
  });
  const r = flat.size ? await rasterise(buf, 200, flat) : [];
  return { name, pages: Array.from({ length: count }, (_, i) => r[i] || { pdf: buf, i }) };
}

/* ---------- drawing ---------- */
class Maker {
  static async make(title) { const m = new Maker(); m.d = await PDFDocument.create(); m.d.setTitle(title); m.d.setProducer('Writ Bundle'); m.d.setCreator('Writ Bundle'); m.b = await m.d.embedFont(StandardFonts.HelveticaBold); m.r = await m.d.embedFont(StandardFonts.Helvetica); m.src = new Map(); m.em = new Map(); return m; }
  async warm(list) {     // embed each page once, however many copies are printed
    const by = new Map(); const uniq = new Set(list.filter(Boolean));
    for (const s of uniq) { if (this.em.has(s)) continue; if (s.pdf) { if (!by.has(s.pdf)) by.set(s.pdf, []); by.get(s.pdf).push(s); } else if (s.jpg) this.em.set(s, await this.d.embedJpg(s.jpg)); }
    for (const [buf, ss] of by) {
      let d = this.src.get(buf); if (!d) { d = await PDFDocument.load(buf); this.src.set(buf, d); }
      const pg = ss.map(s => d.getPage(s.i)); const box = pg.map(p => { const c = p.getCropBox(); return { left: c.x, bottom: c.y, right: c.x + c.width, top: c.y + c.height }; });
      const e = await this.d.embedPages(pg, box); ss.forEach((s, k) => { e[k].rot = ((pg[k].getRotation().angle % 360) + 360) % 360; this.em.set(s, e[k]); });
    }
  }
  page(s, no) {
    const p = this.d.addPage(A4); const [PW, PH] = A4; const e = this.em.get(s);
    if (s.own) p.drawPage(e, { x: 0, y: 0, width: PW, height: PH });
    else {
      const r0 = ((e.rot || 0) + (s.turn || 0)) % 360; let w = s.pt?.[0] || e.width, h = s.pt?.[1] || e.height; let vw = r0 % 180 ? h : w, vh = r0 % 180 ? w : h; let rot = r0;
      if (vw > vh * 1.05 && !s.turn) { rot = (rot + 270) % 360; [vw, vh] = [vh, vw]; }       // wide papers are turned to sit upright in the bundle
      const near = Math.abs(vw - PW) < 12 && Math.abs(vh - PH) < 12; const mx = near ? 0 : 24, my = near ? 0 : 34;
      const k = Math.min((PW - 2 * mx) / vw, (PH - 2 * my) / vh, s.jpg && !s.pt ? 9 : 1.35); const dw = vw * k, dh = vh * k; const x = (PW - dw) / 2, y = (PH - dh) / 2; const W = w * k, H = h * k;
      const o = { width: W, height: H, rotate: degrees(-rot) };
      if (rot === 0) Object.assign(o, { x, y }); else if (rot === 90) Object.assign(o, { x, y: y + W }); else if (rot === 180) Object.assign(o, { x: x + W, y: y + H }); else Object.assign(o, { x: x + H, y });
      s.jpg ? p.drawImage(e, o) : p.drawPage(e, o);
    }
    if (no != null) { const t = String(no), z = 13, w = this.b.widthOfTextAtSize(t, z); p.drawRectangle({ x: PW - 34 - w - 5, y: PH - 38, width: w + 10, height: 18, color: rgb(1, 1, 1) }); p.drawText(t, { x: PW - 34 - w, y: PH - 34, size: z, font: this.b }); }
    return p;
  }
  save() { return this.d.save({ useObjectStreams: true }); }
}
const clean = s => String(s).replace(/[‘’]/g, "'").replace(/[“”]/g, '"').replace(/[–—]/g, '-').replace(/…/g, '...').replace(/\t/g, ' ').replace(/[^\x20-\x7e\xa0-\xff]/g, '');
function wrap(f, t, z, w) { const o = []; let l = ''; for (const x of clean(t).split(/\s+/)) { const n = l ? l + ' ' + x : x; if (f.widthOfTextAtSize(n, z) > w && l) { o.push(l); l = x; } else l = n; } if (l) o.push(l); return o; }
function block(p, f, t, x, y, z, w, lead = 1.38) { for (const l of wrap(f, t, z, w)) { p.drawText(l, { x, y, size: z, font: f }); y -= z * lead; } return y; }

function envelope(m, k, to, c) {
  const size = c.envSize === 'a4' ? A4 : c.envSize === '9x4' ? [648, 288] : [720, 324];
  const p = m.d.addPage(size); const W = size[0]; const H = c.envSize === 'a4' ? 324 : size[1]; const top = size[1];
  if (c.envSize === 'a4') p.drawRectangle({ x: 18, y: top - H, width: W - 36, height: H - 18, borderColor: rgb(0, 0, 0), borderWidth: 0.7 });
  const L = 34; let y = top - 42; p.drawText(c.wp, { x: L, y, size: 11, font: m.b }); const t = 'BY REGISTERED / SPEED POST WITH ACK. DUE'; p.drawText(t, { x: W - 34 - m.b.widthOfTextAtSize(t, 9), y, size: 9, font: m.b });
  y = top - H * 0.34; const X = W * 0.42; p.drawText('To', { x: X, y, size: 12, font: m.b }); y -= 18; y = block(p, m.b, `Respondent No. ${k + 1}`, X, y, 11, W - X - 40); block(p, m.r, to, X, y, 12.5, W - X - 44);
  let z = top - H + 84; p.drawText('From', { x: L, y: z, size: 10, font: m.b }); z -= 14; for (const l of c.from.split('\n')) z = block(p, m.r, l, L, z, 9.5, X - L - 24, 1.3);
}
function ackSlip(m, k, to, c) {
  const p = m.d.addPage(A4); const [W, H] = A4; const L = 56; let y = H - 70; const mid = (t, f, z) => { p.drawText(t, { x: (W - f.widthOfTextAtSize(t, z)) / 2, y, size: z, font: f }); y -= z * 1.9; };
  mid('ACKNOWLEDGMENT', m.b, 15); mid('IN THE HIGH COURT FOR THE STATE OF TELANGANA AT HYDERABAD', m.b, 11); mid(c.wp, m.b, 11.5); y -= 6;
  y = block(p, m.r, `Between: ${c.petitioner}${c.petitioner ? ' ... Petitioner(s)' : ''}`, L, y, 11, W - 2 * L); y = block(p, m.r, `And: ${c.r1} and others ... Respondents`, L, y - 4, 11, W - 2 * L); y -= 14;
  p.drawText(`Addressee: Respondent No. ${k + 1}`, { x: L, y, size: 11.5, font: m.b }); y -= 18; y = block(p, m.r, to, L, y, 11.5, W - 2 * L); y -= 16;
  y = block(p, m.r, 'Received the notice along with copies of the interlocutory application in the above matter.', L, y, 11.5, W - 2 * L); y -= 34;
  for (const s of ['Signature of the recipient', 'Name and designation', 'Date and time', 'Office seal']) { p.drawText(s, { x: L, y, size: 11, font: m.r }); p.drawLine({ start: { x: L + 170, y: y - 3 }, end: { x: W - L, y: y - 3 }, thickness: 0.6 }); y -= 38; }
  y -= 6; p.drawText('Return to', { x: L, y, size: 10.5, font: m.b }); y -= 15; for (const l of c.from.split('\n')) y = block(p, m.r, l, L, y, 10.5, W - 2 * L);
}

/* ---------- the plan: what goes where, how many ---------- */
export function plan(kind, R, opt) {
  const P = (part, copies = 1, note = '') => ({ part, copies, note });
  if (kind === 'main') return [P('checklist'), P('index'), P('service'), P('courtfee'), P('petition'), P('wpdocket'), P('chronology'), P('affidavit'), P('material'), P('address'), P('batta'), P('vakalath'), P('prayerdocket')];
  if (kind === 'ia') return [P('courtfee'), P('notice', R), P('ia', R), P('iadocket', R), P('iaprayer'), ...(opt.env ? [P('envelope', R)] : []), ...(opt.ack ? [P('ack', R)] : [])];
  if (kind === 'misc') return [P('courtfee'), P('nisi', R), P('affidavit', R), ...(opt.env ? [P('envelope', R)] : []), P('prayerdocket')];
  const ia = kind === 'gp' || kind === 'office' ? [P('ia'), P('iadocket'), P('iaprayer')] : [];   // GP and office copies carry the IA
  const papers = kind === 'office' && !opt.officePapers ? [] : [P('material')];   // the office copy keeps the main index without the papers behind it
  return [P('index'), P('petition'), P('wpdocket'), P('affidavit'), ...papers, ...ia, P('prayerdocket')];
}
export const KIND = { main: 'Main bundle', ia: 'IA and notice set', misc: 'Misc set (rule nisi)', gp: 'GP / Department copy', db: 'Division Bench copy', office: 'Office copy' };

/* s: {writ bytes, pages count, map, numbers[], material:[{id,pages,hand}], vakalath:{pages,hand}, R, resp, ctx} */
export async function buildBundle(kind, s, opt, say) {
  const m = await Maker.make(`${KIND[kind]} - ${s.ctx.petitioner}`); s.own ??= s.map.map((_, i) => ({ pdf: s.pdf, i, own: true })); const own = s.own;
  const items = plan(kind, s.R, opt); const rows = [];
  const need = items.flatMap(it => it.part === 'material' ? s.material.flatMap(x => x.pages) : it.part === 'vakalath' ? s.vakalath.pages : own.filter((_, i) => s.map[i] === it.part)); await m.warm(need);
  const put = it => {
    if (it.part === 'material') { let n = 0, hand = []; for (const x of s.material) { x.pages.forEach((g, i) => m.page(g, x.from + i)); n += x.pages.length; if (x.hand) hand.push(`${x.id}: ${x.hand} page${x.hand > 1 ? 's' : ''} (${range(x.from, x.from + x.hand - 1)})`); } return { n, hand }; }
    if (it.part === 'vakalath') { s.vakalath.pages.forEach((g, i) => m.page(g, s.vakalath.from + i)); return { n: s.vakalath.pages.length, hand: s.vakalath.hand ? [`Vakalath: ${s.vakalath.hand} page${s.vakalath.hand > 1 ? 's' : ''} (${range(s.vakalath.from, s.vakalath.from + s.vakalath.hand - 1)})`] : [] }; }
    const ix = s.map.flatMap((p, i) => (p === it.part ? [i] : [])); const numbered = ['main', 'gp', 'db', 'office'].includes(kind); ix.forEach(i => m.page(own[i], numbered ? s.numbers[i] ?? null : null)); return { n: ix.length, hand: [] };
  };
  if (opt.perResp && (kind === 'ia' || kind === 'misc')) {
    const once = items.filter(i => i.copies === 1), many = items.filter(i => i.copies !== 1); const first = once.filter(i => i.part === 'courtfee'), last = once.filter(i => i.part !== 'courtfee'); const cnt = new Map();
    first.forEach(i => cnt.set(i, put(i).n));
    for (let k = 0; k < s.R; k++) for (const i of many) { if (i.part === 'envelope') { envelope(m, k, s.resp[k] || '', s.ctx); cnt.set(i, 1); } else if (i.part === 'ack') { ackSlip(m, k, s.resp[k] || '', s.ctx); cnt.set(i, 1); } else cnt.set(i, put(i).n); }
    last.forEach(i => cnt.set(i, put(i).n));
    items.forEach(i => rows.push({ part: i.part, copies: i.copies, pages: cnt.get(i), hand: [] }));
  } else for (const it of items) {
    let r = { n: 0, hand: [] };
    for (let c = 0; c < it.copies; c++) { if (it.part === 'envelope') { envelope(m, c, s.resp[c] || '', s.ctx); r.n = 1; } else if (it.part === 'ack') { ackSlip(m, c, s.resp[c] || '', s.ctx); r.n = 1; } else r = put(it); }
    rows.push({ part: it.part, copies: it.copies, pages: r.n, hand: r.hand });
  }
  say?.(KIND[kind]); return { kind, name: KIND[kind], bytes: await m.save(), rows, sheets: m.d.getPageCount() };
}
export const range = (a, b) => (b > a ? `${a}-${b}` : `${a}`);

export async function printPlan(list, names, s, checks) {
  const m = await Maker.make('Print plan'); let p = m.d.addPage(A4), y = 790; const L = 48; const nl = h => { y -= h; if (y < 60) { p = m.d.addPage(A4); y = 790; } };
  p.drawText('PRINT PLAN', { x: L, y, size: 17, font: m.b }); nl(20); y = block(p, m.r, `${s.ctx.wp}   ${s.ctx.petitioner}   Respondents: ${s.R}`, L, y, 10.5, 500); nl(6); y = block(p, m.r, 'A4, single side, 100% size ("Actual size", not "Fit"). Bind each bundle separately.', L, y, 10, 500); nl(10);
  for (const b of list) {
    if (y < 150) { p = m.d.addPage(A4); y = 790; }
    p.drawText(clean(`${b.name}  -  ${b.sheets} sheets`), { x: L, y, size: 12, font: m.b }); nl(17);
    for (const r of b.rows) { p.drawText(clean(names[r.part]), { x: L + 12, y, size: 10, font: m.r }); p.drawText(!r.pages && r.hand.length ? 'by hand' : `${r.pages} page${r.pages === 1 ? '' : 's'}`, { x: 330, y, size: 10, font: m.r }); p.drawText(`x ${r.copies}`, { x: 410, y, size: 10, font: m.b }); nl(14.5); for (const h of r.hand) { p.drawText(clean(`Put in by hand - ${h}`), { x: L + 24, y, size: 9.5, font: m.b }); nl(14); } }
    nl(9);
  }
  if (checks.length) { if (y < 120) { p = m.d.addPage(A4); y = 790; } p.drawText('Before filing', { x: L, y, size: 12, font: m.b }); nl(16); for (const c of checks) { if (y < 70) { p = m.d.addPage(A4); y = 790; } y = block(p, m.r, '- ' + c, L + 12, y, 10, 485); nl(3); } }
  return m.save();
}
