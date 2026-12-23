// The live view: the real pages of the chosen bundle, in the order they are bound, with every blank marked on the page.
import { openPdf } from './pages.js';
import { unshade } from './docx.js';
import { A4 } from './bundles.js';
export const h = (tag, a = {}, ...c) => {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(a || {})) { if (v == null || v === false) continue; if (k.startsWith('on')) e.addEventListener(k.slice(2), v); else if (k === 'class') e.className = v; else if (k === 'value') e.value = v; else if (k === 'checked') e.checked = v; else e.setAttribute(k, v === true ? '' : v); }
  e.append(...c.flat(9).filter(x => x != null && x !== false)); return e;
};
const dpr = () => Math.min(2, devicePixelRatio || 1);
/* one queue for drawing, so a long bundle never blocks typing */
let line = Promise.resolve(); const turn = f => { const r = line.then(f, f); line = r.catch(() => {}); return r; };
const books = new Map();   // open copies of the added PDFs
const book = b => { if (!books.has(b)) books.set(b, openPdf(b)); return books.get(b); };

/* a paper on an A4 sheet, placed exactly as the finished file places it */
export async function drawPaper(g, width) {
  const [PW, PH] = A4, k = width / PW, c = document.createElement('canvas'); c.width = Math.round(PW * k); c.height = Math.round(PH * k); const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height);
  let src, w, H, base = 0;
  if (g.jpg) { src = await createImageBitmap(new Blob([g.jpg], { type: 'image/jpeg' })); [w, H] = g.pt || [src.width, src.height]; }
  else { const p = await (await book(g.pdf)).getPage(g.i + 1); base = p.rotate; const v = p.getViewport({ scale: 1, rotation: 0 }); w = v.width; H = v.height; const s = Math.min(3, 1.5 * width / Math.min(w, H)); const vp = p.getViewport({ scale: s, rotation: 0 }); src = document.createElement('canvas'); src.width = vp.width; src.height = vp.height; const q = src.getContext('2d'); q.fillStyle = '#fff'; q.fillRect(0, 0, src.width, src.height); await p.render({ canvasContext: q, viewport: vp }).promise; }
  let rot = (base + (g.turn || 0)) % 360, vw = rot % 180 ? H : w, vh = rot % 180 ? w : H; if (vw > vh * 1.05 && !g.turn) { rot = (rot + 270) % 360; [vw, vh] = [vh, vw]; }
  const near = Math.abs(vw - PW) < 12 && Math.abs(vh - PH) < 12, mx = near ? 0 : 24, my = near ? 0 : 34, z = Math.min((PW - 2 * mx) / vw, (PH - 2 * my) / vh, g.jpg && !g.pt ? 9 : 1.35) * k;
  x.translate(c.width / 2, c.height / 2); x.rotate(rot * Math.PI / 180); x.imageSmoothingQuality = 'high'; x.drawImage(src, -w * z / 2, -H * z / 2, w * z, H * z); src.close?.(); return c;
}
async function drawOwn(doc, i, width) { const p = await doc.getPage(i + 1), v = p.getViewport({ scale: width / p.getViewport({ scale: 1 }).width }), c = document.createElement('canvas'); c.width = v.width; c.height = v.height; await p.render({ canvasContext: c.getContext('2d', { willReadFrequently: false }), viewport: v }).promise; return c; }

/* finds every marked blank on the drawn pages: id → [{page, x, y, w, h}], as parts of the page */
export async function findMarks(doc, stop) {
  const out = new Map();
  for (let i = 0; i < doc.numPages; i++) {
    if (stop()) return null;
    await turn(async () => {
      const p = await doc.getPage(i + 1), v = p.getViewport({ scale: 1.3 }), c = document.createElement('canvas'); c.width = v.width; c.height = v.height; const g = c.getContext('2d', { willReadFrequently: true }); await p.render({ canvasContext: g, viewport: v }).promise;
      const W = c.width, H = c.height, d = g.getImageData(0, 0, W, H).data, seen = new Map();
      for (let y = 0; y < H; y++) for (let x = 0, q = y * W * 4; x < W; x++, q += 4) { if (d[q + 2] < 124 || d[q] < 200 || d[q + 2] === d[q]) continue; const id = unshade(d[q], d[q + 1], d[q + 2]); if (id < 0) continue; let s = seen.get(id); if (!s) seen.set(id, s = []); let b = s.at(-1); if (!b || y > b.y1 + 2) s.push(b = { x0: x, x1: x, y0: y, y1: y, n: 0 }); b.x0 = Math.min(b.x0, x); b.x1 = Math.max(b.x1, x); b.y1 = y; b.n++; }
      for (const [id, s] of seen) { const b = s.sort((a, z) => z.n - a.n)[0]; if (b.n < 12) continue; if (!out.has(id)) out.set(id, []); out.get(id).push({ page: i, x: b.x0 / W, y: b.y0 / H, w: (b.x1 - b.x0 + 1) / W, h: (b.y1 - b.y0 + 1) / H }); }
      c.width = 0;
    });
    await new Promise(r => setTimeout(r));
  }
  return out;
}

export class Viewer {
  constructor(el, on) { this.el = el; this.on = on; this.items = []; this.cards = new Map(); this.ver = 0; this.doc = null; this.marks = new Map(); this.box = h('div', { class: 'pages' }); el.append(this.box);
    this.io = new IntersectionObserver(es => es.forEach(e => { e.target.near = e.isIntersecting; if (e.isIntersecting) this.paint(e.target); }), { root: el, rootMargin: '900px 0px' });
    let t; new ResizeObserver(() => { clearTimeout(t); t = setTimeout(() => { this.ver++; this.repaint(); }, 250); }).observe(el);
    el.addEventListener('scroll', () => { if (this.tick) return; this.tick = requestAnimationFrame(() => { this.tick = 0; this.where(); }); }, { passive: true });
  }
  where() { const top = this.el.getBoundingClientRect().top + this.el.clientHeight * 0.35; let cur = null; for (const it of this.items) { const c = this.cards.get(it.key); if (c && c.getBoundingClientRect().top <= top) cur = it; } if (cur && cur !== this.cur) { this.cur = cur; this.on.page?.(cur); } }
  setDoc(doc) { this.doc?.destroy(); this.doc = doc; this.ver++; this.repaint(); }
  /* items: {key, own | paper, no, head, copies, tag} */
  setItems(items) {
    this.items = items; const keep = new Set(items.map(i => i.key)); for (const [k, c] of this.cards) if (!keep.has(k)) { this.io.unobserve(c); c.remove(); this.cards.delete(k); }
    let at = this.box.firstChild; const heads = new Map(); this.box.querySelectorAll('.part').forEach(x => x.remove()); at = this.box.firstChild;
    for (const it of items) {
      let c = this.cards.get(it.key); if (!c) { c = h('div', { class: 'sheet' }, h('div', { class: 'ink' })); this.cards.set(it.key, c); this.io.observe(c); }
      c.it = it; let n = c.querySelector('.no'); if (it.no != null) { if (!n) c.append(n = h('span', { class: 'no' })); n.textContent = it.no; } else n?.remove();
      if (it.head) this.box.insertBefore(h('p', { class: 'part' }, it.head, it.copies > 1 && h('b', {}, `${it.copies} copies`)), at);
      if (c === at) at = at.nextSibling; else this.box.insertBefore(c, at); const sig = it.own != null ? `d${this.ver}` : `${it.paper.turn || 0}`; if (c.near && c.sig !== sig) this.paint(c);
    }
    this.overlay();
  }
  repaint() { for (const c of this.cards.values()) if (c.near) this.paint(c); }
  paint(c) {
    const it = c.it, w = Math.round(c.clientWidth * dpr()); if (!w) return; const sig = it.own != null ? `d${this.ver}` : `${it.paper.turn || 0}`; if (c.sig === sig && c.w === w || c.busy === sig + w) return; c.busy = sig + w;
    turn(async () => { if (!c.isConnected || c.busy !== sig + w) return; if (it.own != null && !this.doc) { c.busy = ''; return; } const doc = this.doc; let k; try { k = it.own != null ? await drawOwn(doc, it.own, w) : await drawPaper(it.paper, w); } catch { c.busy = ''; return; } if (c.busy !== sig + w) return; c.busy = ''; c.querySelector('canvas')?.remove(); c.prepend(k); c.sig = sig; c.w = w; });
  }
  /* blanks on the pages: live words over the page until the page itself is drawn again */
  overlay() {
    for (const c of this.cards.values()) c.querySelector('.ink').replaceChildren(); this.spots = new Map();
    for (const [id, list] of this.marks) for (const m of list) {
      const c = this.cards.get(`own:${m.page}`); if (!c) continue; const i = this.on.spot(id); if (!i) continue;
      const b = h('button', { type: 'button', class: `blank${i.now ? ' done' : ''}${i.live ? ' typed' : ''}`, tabindex: -1, title: i.label, 'aria-label': i.label, style: `left:${m.x * 100}%;top:${m.y * 100}%;${i.live ? 'min-' : ''}width:${m.w * 100}%;height:${m.h * 100}%`, onclick: () => this.on.press(id) }, i.live ? h('span', {}, i.now || ' ') : null);
      c.querySelector('.ink').append(b); if (!this.spots.has(id)) this.spots.set(id, []); this.spots.get(id).push(b);
    }
  }
  light(ids, n = 0, move = true) { this.box.querySelectorAll('.blank.on').forEach(b => b.classList.remove('on', 'here')); const all = ids.flatMap(i => this.spots?.get(i) || []); all.sort((a, b) => (a.compareDocumentPosition(b) & 4 ? -1 : 1)); all.forEach(b => b.classList.add('on')); const b = all[n]; if (b) { b.classList.add('here'); if (move) this.to(b); } return all.length; }
  to(b, block = 0.4) { const r = b.getBoundingClientRect(), e = this.el.getBoundingClientRect(); const y = this.el.scrollTop + r.top - e.top - this.el.clientHeight * block, x = this.el.scrollLeft + r.left - e.left - this.el.clientWidth * 0.3, far = Math.abs(y - this.el.scrollTop) > this.el.clientHeight * 3; this.el.scrollTo({ top: y, left: x, behavior: far || matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth' }); }
  toItem(key) { const c = this.cards.get(key); if (c) this.to(c, 0.06); }
}
