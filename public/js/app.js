import { Writ, dmy, isoDate, norm } from './docx.js';
import { loadEngine, onEngineProgress, toPdf } from './engine.js';
import { PARTS, PART, readPages, mapParts, pagesOf, affidavitLines, findPleading, findAverments, thumb, openPdf } from './pages.js';
import { readPaper, buildBundle, printPlan, plan, KIND, range } from './bundles.js';

const $ = (s, r = document) => r.querySelector(s);
const h = (tag, a = {}, ...c) => {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(a || {})) { if (v == null || v === false) continue; if (k.startsWith('on')) e.addEventListener(k.slice(2), v); else if (k === 'class') e.className = v; else if (k === 'value') e.value = v; else if (k === 'checked') e.checked = v; else e.setAttribute(k, v === true ? '' : v); }
  e.append(...c.flat(9).filter(x => x != null && x !== false)); return e;
};
const plural = (n, w, p = w + 's') => `${n} ${n === 1 ? w : p}`;
const NAMES = { ...PART, material: 'Material papers', vakalath: 'Vakalath', envelope: 'Envelopes', ack: 'Acknowledgment' };
const SHORT = { main: 'Main bundle', ia: 'IA and notices', misc: 'Misc (rule nisi)', gp: 'GP / Department', db: 'Division Bench', office: 'Office copy' };
const S = {};
const today = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };
const fresh = () => Object.assign(S, { w: null, kinds: new Set(Object.keys(KIND)), view: 'main', R: 0, resp: [], from: '', filing: today(), wpno: '', iano: '', fee: '', iaFee: '', ex: [], vak: { files: [], hand: 1 }, opt: { env: true, ack: true, envSize: 'a4', perResp: false }, partFix: {}, chronFix: {}, avFix: [{}, {}], out: null, show: false, stale: false, error: '', busy: false, open: {} });
fresh();
const F = k => S.w.fields.get(k);
const askOf = f => S.w.asks.find(a => a.id === f.ask);
const open = () => [...S.w.fields.values()].filter(f => !f.value);
const needPapers = () => ['main', 'gp', 'db', 'office'].some(k => S.kinds.has(k));
const dirty = () => { if (S.out && !S.stale) { S.stale = true; const n = $('#stale'); if (n) n.hidden = false; } stack(); };
const title = s => s.replace(/\b[A-Z]{3,}\b/g, x => (x === 'AND' ? 'and' : x[0] + x.slice(1).toLowerCase()));

/* ---------- theme ---------- */
{
  const b = $('#theme'), night = () => document.documentElement.dataset.theme === 'night';
  const on = () => { b.textContent = night() ? 'Light' : 'Dark'; b.setAttribute('aria-label', `Switch to ${night() ? 'light' : 'dark'} colours`); };
  on(); b.onclick = () => { const t = night() ? 'day' : 'night'; document.documentElement.dataset.theme = t; try { localStorage.setItem('wb-theme', t); } catch { /* private window */ } on(); };
}
addEventListener('beforeunload', e => { if (S.w) e.preventDefault(); });
['dragover', 'drop'].forEach(t => addEventListener(t, e => e.preventDefault()));
const pick = (accept, multiple, cb) => { const i = h('input', { type: 'file', accept, multiple }); i.onchange = () => i.files.length && cb([...i.files]); i.click(); };
const dropper = (el, cb) => { el.addEventListener('dragover', e => { e.preventDefault(); e.stopPropagation(); el.classList.add('over'); }); el.addEventListener('dragleave', () => el.classList.remove('over')); el.addEventListener('drop', e => { e.preventDefault(); e.stopPropagation(); el.classList.remove('over'); if (e.dataTransfer.files.length) cb([...e.dataTransfer.files]); }); return el; };
const fold = (key, name, ...body) => { const d = h('details', { open: !!S.open[key] }, h('summary', {}, name), ...body); d.addEventListener('toggle', () => { S.open[key] = d.open; }); return d; };
const link = (t, on) => h('button', { type: 'button', class: 'link', onclick: on }, t);

/* ---------- the writ ---------- */
async function loadWrit(files) {
  const f = files[0]; fresh();
  try {
    if (!/\.docx$/i.test(f.name)) throw new Error('Choose the writ as a Word .docx file. A PDF cannot be filled.');
    const w = await Writ.open(new Uint8Array(await f.arrayBuffer()), f.name);
    if (!w.ok.petition || !w.ok.affidavit) throw new Error('This does not look like a writ in your office format. I could not find the "Memorandum of Writ Petition" and "Affidavit" headings.');
    S.w = w; S.resp = w.respondents.slice(); S.R = S.resp.length || w.nisiCount; S.ex = w.exhibits.map(x => ({ ...x, desc0: x.desc, paper0: x.paper, files: [], hand: 0 }));
    S.from = 'MD FASI UDDIN (19272), Advocate\n16-2-836/2A/1, Madhava Nagar, Saidabad, Hyderabad - 500 059\nPh: 6301142050 / 8142550969';
    setFiling(S.filing); loadEngine().catch(() => {});
  } catch (e) { S.error = e.message; S.w = null; }
  draw(); scrollTo({ top: 0 });
}
async function localFont() {
  try {
    if (!window.queryLocalFonts) throw new Error('Use Chrome or Edge on the computer that has Word.');
    const l = (await window.queryLocalFonts()).filter(x => /^Century ?Gothic/i.test(x.family)); const get = async re => { const x = l.find(y => re.test(y.style)); return x && new Uint8Array(await (await x.blob()).arrayBuffer()); };
    const o = { Regular: await get(/^regular$/i), Bold: await get(/^bold$/i), Italic: await get(/^italic$/i) }; if (!o.Regular || !o.Bold) throw new Error('Century Gothic is not installed on this computer.');
    S.w.fonts = o; S.w.fontInside = true; S.error = ''; dirty();
  } catch (e) { S.error = e.message; } draw();
}

/* ---------- the short form: one question for each real fact ---------- */
function setFiling(v) { S.filing = v; const a = F('filing'), s = F('sworn'); if (a) a.value = v; if (s && !s.own) s.value = v; dirty(); }
function setAsk(a, v, auto) {
  a.value = v; a.auto = !!auto; for (const k of a.keys) { const f = F(k); if (!f.own) f.value = v; }
  if (a.kind === 'date' && !auto && !['sent', 'delivered'].includes(a.id)) {   // papers usually go out the same day: offer that date, open to change
    const p = S.w.asks.find(x => x.id === 'sent'); if (p && (!p.value || p.auto)) { setAsk(p, v, true); const i = $('[data-ask="sent"]'); if (i) i.value = v; }
  }
  dirty();
}
function setNumbers(a, text) {
  a.raw = text; a.found = (text.toUpperCase().match(/\b[A-Z]{2}(?:\s?\d){9}\s?IN\b/g) || []).map(x => x.replace(/\s/g, ''));
  a.keys.forEach((k, i) => { const f = F(k); if (!f.own) f.value = a.found[i] || ''; }); dirty();
}
function question(a) {
  if (a.kind === 'article') {
    const who = a.keys.map((k, i) => (F(k).who || '').match(/Respondent No\. ?\d+/)?.[0] || `No. ${i + 1}`); const hint = h('small', {});
    const say = () => { hint.textContent = a.found?.length ? `${a.found.length} of ${a.keys.length} found` : a.keys.length > 1 ? `Paste them in this order: ${who.join(', ')}` : 'From the postal receipt'; };
    const t = h('textarea', { rows: a.keys.length > 1 ? 3 : 1, placeholder: 'EN123456789IN', oninput: e => { setNumbers(a, e.target.value); say(); } }, a.raw || ''); say(); return h('label', { class: 'f wide' }, a.label, t, hint);
  }
  const f = F(a.keys[0]), odd = a.label === 'Writ petition number'; const ctx = a.about || (odd ? `${f.before.trim().slice(-46)} ____ ${f.after.trim().slice(0, 26)}` : '');
  const label = /^Missing words/.test(a.label) ? a.label : a.label.replace(/ – date of the paper$/, ', date of the paper').replace(/\b(?!RTI)[A-Z]{3,}\b/g, x => x[0] + x.slice(1).toLowerCase());
  return h('label', { class: 'f' }, label, h('input', { type: a.kind === 'date' ? 'date' : 'text', inputmode: a.kind === 'age' ? 'numeric' : null, 'data-ask': a.id, value: a.value, oninput: e => setAsk(a, e.target.value.trim()) }), h('small', { title: ctx }, ctx ? (ctx.length > 70 ? ctx.slice(0, 70) + '…' : ctx) : a.places > 1 ? `Fills ${a.places} places` : ''));
}
function form() {
  const w = S.w, first = w.asks.filter(a => !a.opt || a.id === 'delivered'), rest = w.asks.filter(a => !first.includes(a));
  const txt = (label, key, small, ph) => h('label', { class: 'f' }, label, h('input', { type: 'text', value: S[key], placeholder: ph, oninput: e => { S[key] = e.target.value.trim(); dirty(); } }), h('small', {}, small));
  const each = [...w.fields.values()].filter(f => f.kind === 'date' && f.ask && askOf(f).keys.length > 1);
  return h('section', { class: 'sec' }, h('h2', {}, 'Fill these'), h('p', { class: 'sub' }, 'Skip anything you do not have. It stays blank, to write by hand.'),
    h('div', { class: 'grid' }, h('label', { class: 'f' }, 'Date of filing', h('input', { type: 'date', value: S.filing, oninput: e => setFiling(e.target.value) }), h('small', {}, 'Used in the index, affidavit and signatures')), first.map(question)),
    rest.length > 0 && fold('rest', `Other blanks in the writ (${rest.length})`, h('div', { class: 'grid' }, rest.map(question))),
    fold('more', 'Case numbers, court fee, and dates that differ', h('div', { class: 'grid' }, txt('W.P. number', 'wpno', 'If the Registry has given it'), w.ok.ia && txt('I.A. number', 'iano', 'If the Registry has given it'), w.feeLine && txt('Court fee on the writ (Rs.)', 'fee', 'Printed on the check list'), w.iaFeeLine && txt('Court fee on the IA (Rs.)', 'iaFee', 'The check list already shows 10', '10'),
      F('sworn') && h('label', { class: 'f' }, 'Affidavit sworn on', h('input', { type: 'date', value: F('sworn').value, oninput: e => { const f = F('sworn'); f.value = e.target.value; f.own = !!e.target.value; dirty(); } }), h('small', {}, 'Only if it is not the filing date'))),
      each.length > 0 && [h('p', { class: 'sub gap' }, 'To change a date in one place only:'), each.map(f => h('div', { class: 'one' }, h('p', {}, h('b', {}, askOf(f).label), f.who ? ` to ${f.who.slice(0, 60)}` : '', h('br'), `${f.before.length > 70 ? '…' : ''}${f.before.slice(-70)}`, h('mark', {}, 'date'), f.after.slice(0, 50)), h('input', { type: 'date', value: f.value, 'aria-label': `${askOf(f).label}, this place only`, oninput: e => { f.value = e.target.value; f.own = !!e.target.value; dirty(); } })))]));
}
async function look(f) {
  const box = h('div', { class: 'thumbs big' }), d = h('dialog', {}, h('form', { method: 'dialog' }, h('b', { style: 'margin-right:auto' }, f.name), h('button', { class: 'btn sm' }, 'Done')), box); document.body.append(d); d.onclose = () => d.remove(); d.showModal();
  const docs = new Map();
  for (const [i, p] of f.pages.entries()) {
    let c; if (p.jpg) { c = h('img', { src: URL.createObjectURL(new Blob([p.jpg], { type: 'image/jpeg' })), alt: '' }); } else { if (!docs.has(p.pdf)) docs.set(p.pdf, await openPdf(p.pdf)); c = await thumb(docs.get(p.pdf), p.i, 240); }
    if (!d.open) break; const set = () => { c.style.transform = `rotate(${p.turn || 0}deg)`; }; set();
    box.append(h('figure', {}, h('div', { class: 'pv' }, c), h('figcaption', {}, `Page ${i + 1} `, h('button', { type: 'button', class: 'link', onclick: () => { p.turn = ((p.turn || 0) + 90) % 360; set(); dirty(); } }, 'Turn'))));
  }
  docs.forEach(x => x.destroy());
}
const count = s => s.files.reduce((a, f) => a + f.pages.length, 0) + (s.files.length ? 0 : +s.hand || 0);
const bits = s => s.toLowerCase().replace(/[^a-z0-9]+/g, ' ').split(' ').filter(x => x.length > 2 && !/^(the|and|for|pdf|jpg|png|copy|scan|dated|img|doc|docx)$/.test(x));
function slotFor(name, taken) {      // the P number in the file name, then matching words, then the next empty exhibit
  const m = name.match(/(?:^|[^a-z])p[\s_.-]?(\d{1,2})(?!\d)/i); if (m) { const x = S.ex.find(e => e.id === `P${+m[1]}`); if (x) return x; }
  if (/vakal/i.test(name)) return S.vak;
  const w = bits(name); let best = null, top = 1; for (const x of S.ex) { const d = bits(x.desc); const n = w.filter(a => d.some(b => b === a || (a.length > 4 && b.startsWith(a.slice(0, 5))))).length; if (n > top) { top = n; best = x; } }
  return best || S.ex.find(x => !x.files.length && !x.busy && !taken.has(x)) || S.ex.at(-1) || S.vak;
}
async function addPapers(files, slot) {
  const taken = new Set(); const jobs = files.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true })).map(f => { const s = slot || slotFor(f.name, taken); taken.add(s); s.busy = (s.busy || 0) + 1; s.err = ''; return [f, s]; }); draw();
  for (const [f, s] of jobs) { try { const r = await readPaper(f, toPdf); if (!r.pages.length) throw new Error(`${f.name}: no pages inside.`); s.files.push(r); s.hand = 0; } catch (e) { s.err = e.message; } s.busy--; dirty(); draw(); }
}
function splitAll(s, text) {
  const file = s.files[0], n = file.pages.length, at = text.split(/\D+/).filter(Boolean).map(Number);
  if (at.length !== S.ex.length || at.some((v, i) => v < 1 || v > n || (i && v <= at[i - 1]))) { s.err = `Write ${S.ex.length} page numbers, going up, between 1 and ${n}.`; return; }
  s.err = ''; s.files = []; S.ex.forEach((x, i) => { const end = (at[i + 1] || n + 1) - 1; x.files = [{ name: `${file.name}, ${range(at[i], end)}`, pages: file.pages.slice(at[i] - 1, end) }]; x.hand = 0; });
}
function paperRow(s, id, what) {
  const all = [...S.ex.map(x => x.id), 'V']; const move = (f, i) => h('select', { 'aria-label': `Where ${f.name} goes`, onchange: e => { s.files.splice(i, 1); (e.target.value === 'V' ? S.vak : S.ex.find(x => x.id === e.target.value)).files.push(f); dirty(); draw(); } }, all.map(v => h('option', { value: v, selected: v === id }, v === 'V' ? 'Vakalath' : v)));
  const whole = s !== S.vak && s.files.length === 1 && S.ex.length > 1 && s.files[0].pages.length >= S.ex.length && S.ex.every(x => x === s || !x.files.length); const at = whole && h('input', { type: 'text', placeholder: S.ex.map((_, i) => i * 3 + 1).join(', ') });
  return dropper(h('div', { class: `paper${count(s) ? ' has' : ''}` }, h('b', {}, id === 'V' ? '' : id), h('div', { class: 'what' }, what,
    s.files.map((f, i) => h('span', { class: 'file' }, h('button', { type: 'button', class: 'nm', title: 'Look at the pages, or turn them', onclick: () => look(f) }, f.name), plural(f.pages.length, 'page'), move(f, i), h('button', { type: 'button', class: 'x', 'aria-label': `Remove ${f.name}`, onclick: () => { s.files.splice(i, 1); dirty(); draw(); } }, '×'))),
    s.busy > 0 && h('span', { class: 'dim' }, 'Reading…'), s.err && h('p', { class: 'note bad', role: 'alert' }, s.err),
    whole && h('div', { class: 'split' }, h('label', { class: 'f' }, `If this one PDF holds all ${S.ex.length} exhibits, write the page where each one starts`, at), h('button', { type: 'button', class: 'btn sm', onclick: () => { splitAll(s, at.value); dirty(); draw(); } }, 'Split it'))),
  h('div', { class: 'end' }, !s.files.length && !s.busy && !(s.hand || s.byHand) && link('By hand', () => { s.byHand = true; draw(); $(`#h${id}`).focus(); }), !s.files.length && !s.busy && (s.hand > 0 || s.byHand) && h('label', { class: 'hand' }, h('input', { class: 'num', id: `h${id}`, type: 'number', min: 0, max: 999, value: s.hand || '', oninput: e => { s.hand = Math.max(0, Math.floor(+e.target.value) || 0); dirty(); } }), 'pages by hand'), h('button', { type: 'button', class: 'btn sm', onclick: () => pick('.pdf,.docx,image/*', true, f => addPapers(f, s)) }, s.files.length ? 'Add more' : 'Add'))), f => addPapers(f, s));
}
function papers() {
  if (!needPapers()) return h('section', { class: 'sec' }, h('h2', {}, 'Add the papers'), h('p', { class: 'sub' }, 'The bundles you ticked do not need papers.'));
  const name = x => x.edit ? h('div', { class: 'two' }, h('input', { value: x.desc, 'aria-label': `${x.id} name in the index`, placeholder: 'Name in the index', oninput: e => { x.desc = e.target.value; dirty(); } }), h('input', { value: /_{2}/.test(x.paper) ? '' : x.paper, 'aria-label': `${x.id} date of the paper`, placeholder: 'Date of the paper', oninput: e => { x.paper = e.target.value || x.paper0; dirty(); } })) : h('p', { class: 'ix' }, x.desc, ' ', link('Edit', () => { x.edit = true; draw(); }));
  return h('section', { class: 'sec' }, h('h2', {}, 'Add the papers'), h('p', { class: 'sub' }, `${S.ex.filter(x => count(x)).length} of ${S.ex.length} added. The page numbers and index are worked out for you.`),
    dropper(h('button', { type: 'button', class: 'drop thin', onclick: () => pick('.pdf,.docx,image/*', true, f => addPapers(f)) }, h('b', {}, 'Add all the papers together'), h('span', {}, 'PDF, photo or Word. A file named P1 or P2, or named like the index, goes to its place.')), f => addPapers(f)),
    h('div', { class: 'papers' }, S.ex.map(x => paperRow(x, x.id, name(x))), S.kinds.has('main') && paperRow(S.vak, 'V', h('p', {}, 'Signed vakalath'))),
    h('p', { class: 'acts' }, link('Add an exhibit to the index', () => { const n = Math.max(0, ...S.ex.map(x => +x.id.slice(1) || 0)) + 1; S.ex.push({ id: `P${n}`, added: true, edit: true, desc: '', paper: '', paper0: '', files: [], hand: 0 }); dirty(); draw(); }), S.ex.at(-1)?.added && link(`Remove ${S.ex.at(-1).id}`, () => { S.ex.pop(); dirty(); draw(); })));
}

/* ---------- which bundles ---------- */
function choose() {
  const env = S.kinds.has('ia') || S.kinds.has('misc'), tick = (k, t) => h('label', { class: 'check' }, h('input', { type: 'checkbox', checked: S.opt[k], onchange: e => { S.opt[k] = e.target.checked; dirty(); } }), t);
  return h('section', { class: 'sec' }, h('h2', {}, 'Bundles to print'), h('div', { class: 'chips' }, Object.keys(KIND).map(k => h('label', { class: 'chip' }, h('input', { type: 'checkbox', checked: S.kinds.has(k), onchange: e => { if (e.target.checked) { S.kinds.add(k); S.view = k; } else { S.kinds.delete(k); if (S.view === k) S.view = [...S.kinds][0] || 'main'; } dirty(); draw(); } }), SHORT[k]))),
    env && fold('env', 'Envelopes and copies for respondents', h('p', { class: 'sub' }, `${plural(S.R, 'copy', 'copies')} of each notice, one for each respondent.`), tick('env', 'Print the envelopes'), tick('ack', 'Print the acknowledgment sheets'), tick('perResp', 'Keep one full set together for each respondent'),
      h('div', { class: 'grid gap' }, h('label', { class: 'f' }, 'Envelope size', h('select', { onchange: e => { S.opt.envSize = e.target.value; dirty(); } }, [['a4', 'On A4, to cut and paste'], ['10x4.5', '10 x 4.5 inch'], ['9x4', '9 x 4 inch']].map(([v, t]) => h('option', { value: v, selected: S.opt.envSize === v }, t)))), h('label', { class: 'f wide' }, 'From', h('textarea', { rows: 3, oninput: e => { S.from = e.target.value; dirty(); } }, S.from)), S.resp.map((t, i) => h('label', { class: 'f wide' }, `Respondent No. ${i + 1}`, h('textarea', { rows: 2, oninput: e => { S.resp[i] = e.target.value; dirty(); } }, t))))));
}

/* ---------- the tied bundle at the side ---------- */
function stack() {
  const el = $('#stack'); if (!el) return; const w = S.w, o = S.out && !S.stale ? S.out : null, kind = S.view, rows = [], nos = ['main', 'gp', 'db', 'office'].includes(kind);
  for (const it of plan(kind, S.R || 1, S.opt)) {
    if (it.part === 'material') { if (!w) rows.push({ t: 'Material papers', m: 1 }); else for (const x of S.ex) rows.push({ t: `${x.id}  ${x.desc}`, m: 1, none: !count(x), no: o && count(x) ? range(x.from, x.from + count(x) - 1) : count(x) ? plural(count(x), 'page') : '' }); continue; }
    if (it.part === 'vakalath') { rows.push({ t: 'Vakalath', no: o && count(S.vak) ? range(S.vak.from, S.vak.from + count(S.vak) - 1) : '' }); continue; }
    const r = { t: NAMES[it.part], c: it.copies }; if (o) { const ix = o.map.flatMap((p, i) => (p === it.part ? [i] : [])); if (ix.length) { r.at = ix[0]; const n = ix.map(i => o.num[i]).filter(Boolean); if (n.length && nos) r.no = range(n[0], n.at(-1)); } } rows.push(r);
  }
  const b = o?.list.find(x => x.kind === kind);
  el.replaceChildren(h('label', { class: 'which' }, h('span', { class: 'sr' }, 'Bundle shown'), h('select', { onchange: e => { S.view = e.target.value; stack(); } }, Object.keys(KIND).map(k => h('option', { value: k, selected: k === kind }, KIND[k])))),
    h('div', { class: 'tied' }, h('i', { class: 'tape', 'aria-hidden': 'true' }), h('ol', {}, rows.map(r => { const body = [h('span', {}, r.t), r.c > 1 && h('em', { class: 'x' }, `× ${r.c}`), r.no && h('em', {}, r.no)]; return h('li', { class: [r.m && 'm', r.none && 'none'].filter(Boolean).join(' ') || null }, r.at != null ? h('button', { type: 'button', title: 'Look at this page', onclick: () => zoom(r.at) }, body) : h('div', {}, body)); }))),
    h('p', { class: 'dim' }, b ? `${plural(b.sheets, 'sheet')}. Press a part to look at it.` : 'In the order it is bound'));
}

/* ---------- making the files ---------- */
const ONE = { index: 'Index', service: 'Service certificate', courtfee: 'Court fee', wpdocket: 'Writ half docket', chronology: 'Annexure I & II', iadocket: 'IA docket', iaprayer: 'IA half docket', notice: 'Take notice', nisi: 'Rule nisi', prayerdocket: 'Main prayer half docket' };
const same = (a, b) => a && a.length === b.length && a.every((x, i) => x === b[i]);
async function build(say) {
  const w = S.w; const filing = isoDate(S.filing); const fields = new Map([...w.fields.values()].filter(f => f.value).map(f => [f.key, f.value]));
  const av0 = n => ({ page: '', para: '', ...n });
  const v = { fields, filing, wpno: S.wpno, iano: S.iano, fee: S.fee, iaFee: S.iaFee, rows: [], added: [], chron: [], averments: [], swap: true };
  const edits = S.ex.filter(x => !x.added).map(x => ({ ri: x.ri, desc: x.desc !== x.desc0 ? x.desc : null, paper: x.paper !== x.paper0 ? x.paper : null }));
  let map = null, pages, pdf, num, chron, av, L, rowsOut = [];
  v.rows = edits.filter(e => e.desc != null || e.paper != null); v.added = S.ex.filter(x => x.added).map(x => ({ id: x.id, desc: x.desc, paper: x.paper, filing: filing ? dmy(filing) : '___-__-____', page: '88-88' }));
  for (let round = 0; round < 4; round++) {
    say(round ? 'Checking the numbers after filling the index' : 'Laying out the writ', 0.12 + round * 0.2);
    pdf = await toPdf(await w.fill(v, true)); pages = await readPages(pdf); const m = mapParts(pages); const fix = Object.entries(S.partFix); if (S.fixPages === pages.length) fix.forEach(([i, p]) => { m[i] = p; });
    const prev = JSON.stringify([v.rows, v.chron, v.averments, v.added]); map = m;
    // running numbers, in the order the main bundle is bound
    num = Array(pages.length).fill(null); let n = 1; const span = {}; const run = p => { const ix = pagesOf(map, p); if (!ix.length) return; span[p] = range(n, n + ix.length - 1); ix.forEach(i => { num[i] = n++; }); };
    ['service', 'courtfee', 'petition', 'chronology', 'affidavit'].forEach(run);
    for (const x of S.ex) { const c = count(x); x.from = n; span[x.id] = c ? range(n, n + c - 1) : ''; n += c; } run('address'); S.vak.from = n; const vc = count(S.vak); span.vak = vc ? range(n, n + vc - 1) : ''; n += vc; L = n - 1;
    // index
    const key = r => { const d = norm(r.desc); if (/^P\d+/.test(r.ex.replace('-', ''))) return r.ex.toUpperCase().replace('-', ''); return d.startsWith('SERVICE') ? 'service' : d.startsWith('COURTFEE') ? 'courtfee' : d.startsWith('WRITPETITION') ? 'petition' : d.startsWith('ANNEXURE') ? 'chronology' : d.startsWith('AFFIDAVIT') ? 'affidavit' : d.startsWith('VAKAL') ? 'vak' : d.startsWith('RESPONDENTADD') ? 'address' : null; };
    rowsOut = w.indexRows.filter(r => r.desc).map(r => { const k = key(r); const e = edits.find(x => x.ri === r.ri) || {}; return { ri: r.ri, k, name: e.desc ?? r.desc, desc: e.desc ?? null, paper: e.paper ?? null, page: k ? span[k] ?? '' : '' }; });
    v.rows = rowsOut.map(({ ri, desc, paper, page }) => ({ ri, desc, paper, page })); v.added = v.added.map(a => ({ ...a, page: span[a.id] ?? '' }));
    // chronology and averments
    const aff = affidavitLines(pages, map);
    chron = w.chronology.map(r => { const dated = r.keys.reduce((t, k) => { const f = w.fields.get(k); return f?.value && isoDate(f.value) ? t.replace(/_{2,}[-.\/](?:_{2,}|\d{2})[-.\/](?:_{2,}|20\d\d)/, dmy(isoDate(f.value), '.')) : t; }, r.dated); const hit = findPleading(aff, r.desc, dated); const x = S.chronFix[r.ri] || {}; return { ...r, page: x.page ?? (hit ? String(num[hit.page]) : ''), para: x.para ?? (hit ? String(hit.para) : ''), sure: x.page != null || x.para != null || !!hit?.sure }; });
    v.chron = chron.map(({ ri, page, para }) => ({ ri, page, para }));
    const a = findAverments(aff); av = [0, 1].map(i => av0({ page: S.avFix[i].page ?? (a[i] ? String(num[a[i].page]) : ''), para: S.avFix[i].para ?? (a[i] ? String(a[i].para) : '') })); v.averments = av;
    if (JSON.stringify([v.rows, v.chron, v.averments, v.added]) === prev) break;
  }
  const wp = `W.P. No. ${S.wpno || '________'} of ${filing ? filing.getFullYear() : w.year}`;
  const s = { pdf, map, numbers: num, R: S.R, resp: S.resp, material: S.ex.map(x => ({ id: x.id, pages: x.files.flatMap(f => f.pages), hand: x.files.length ? 0 : x.hand, from: x.from })), vakalath: { pages: S.vak.files.flatMap(f => f.pages), hand: S.vak.files.length ? 0 : S.vak.hand, from: S.vak.from }, ctx: { petitioner: w.petitioner, r1: (S.resp[0] || '').split(',')[0], wp, from: S.from } };
  const checks = verify({ map, pages, num, rowsOut, chron, av }); const list = []; const ks = Object.keys(KIND).filter(k => S.kinds.has(k));
  for (const [i, k] of ks.entries()) { say(`Putting together: ${KIND[k]}`, 0.6 + 0.3 * i / ks.length); list.push(await buildBundle(k, s, S.opt)); }
  say('Saving the Word file', 0.93); const docx = await w.fill(v, false);
  const pl = await printPlan(list, NAMES, s, checks.filter(c => c[0] !== 'ok').map(c => c[1])); if (S.out?.doc) S.out.doc.destroy();
  return { list, docx, plan: pl, map, pages, num, rowsOut, added: v.added, chron, av, checks, doc: await openPdf(pdf), last: L };
}
function verify({ map, pages, num, rowsOut, chron, av }) {
  const c = []; const ok = t => c.push(['ok', t]), warn = t => c.push(['warn', t]), bad = t => c.push(['bad', t]); const has = p => map.includes(p); const need = new Set();
  const U = { main: ['checklist', 'index', 'service', 'courtfee', 'petition', 'wpdocket', 'chronology', 'affidavit', 'address', 'batta', 'prayerdocket'], ia: ['courtfee', 'notice', 'ia', 'iadocket', 'iaprayer'], misc: ['courtfee', 'nisi', 'affidavit', 'prayerdocket'], gp: ['index', 'petition', 'wpdocket', 'affidavit', 'prayerdocket'] }; U.db = U.gp; U.gp = U.office = [...U.gp, 'ia', 'iadocket', 'iaprayer'];
  S.kinds.forEach(k => U[k].forEach(p => need.add(p))); const miss = [...need].filter(p => !has(p)); miss.length ? bad(`Not found in the writ: ${miss.map(p => PART[p]).join(', ')}. If a page is wrongly named, correct it in the page list below.`) : ok('Every part the ticked bundles need was found');
  const split = Object.keys(ONE).filter(p => pagesOf(map, p).length > 1); split.length ? bad(`Spills to a second page: ${split.map(p => ONE[p]).join(', ')}`) : ok('Every one-page part sits on one page');
  const pr = pagesOf(map, 'petition').find(i => pages[i].n.includes('MAINPRAYER')); if (pr != null) /COUNSELFORPETITIONER/.test(pages[pr].n.slice(pages[pr].n.indexOf('MAINPRAYER'))) ? ok('The main prayer, date and signature are on one page') : bad('The main prayer runs on to another page');
  S.w.splitPrayers ? bad(`${plural(S.w.splitPrayers, 'prayer is', 'prayers are')} split into separate paras. Each prayer must be one running para. Correct the writ in Word.`) : ok('Each prayer is one single para');
  const af = pagesOf(map, 'affidavit').at(-1); if (af != null) /DEPONENT/.test(pages[af].n) && /VERIF/.test(pages[af].n) ? ok('The affidavit ends with the verification and deponent together') : warn('Look at the last page of the affidavit: the verification may have split');
  const left = open(); if (left.length) { const n = {}; left.forEach(f => { const l = askOf(f)?.label || f.label || 'Other blank'; n[l] = (n[l] || 0) + f.count; }); warn(`Left blank, write by hand: ${Object.entries(n).map(([l, k]) => l + (k > 1 ? ` (${k} places)` : '')).join('; ')}`); } else ok('No blank is left');
  if (!S.filing) bad('The date of filing is empty');
  for (const a of S.w.asks) if (a.kind === 'date' && a.value && a.places > 3 && !['sent', 'delivered'].includes(a.id)) ok(`${a.label}, ${dmy(isoDate(a.value))}, is used in ${a.places} places`);
  const fd = isoDate(S.filing); if (fd) { const late = [...S.w.fields.values()].filter(f => f.kind === 'date' && f.value && !['filing', 'sworn'].includes(f.key) && isoDate(f.value) > fd); if (late.length) bad(`${plural(late.length, 'date is', 'dates are')} later than the filing date: ${late.map(f => dmy(isoDate(f.value))).join(', ')}`); const sw = F('sworn'); if (sw?.value && isoDate(sw.value) > fd) bad('The affidavit is sworn after the filing date'); }
  for (const f of S.w.fields.values()) { if (f.kind === 'article' && f.value && !/^[A-Z]{2}\d{9}IN$/.test(f.value)) bad(`Speed Post number ${f.value} is not right. It should be 2 letters, 9 digits and IN.`); if (f.kind === 'age' && f.value && !(+f.value >= 18 && +f.value < 110)) bad(`${f.label}: "${f.value}" does not look right`); }
  const sent = {}; for (const f of S.w.fields.values()) if (f.kind === 'date' && f.value && (f.noun === 'sent' || f.noun === 'delivered')) (sent[f.pi] ??= {})[f.noun] = f.value; if (Object.values(sent).some(x => x.sent && x.delivered && x.delivered < x.sent)) bad('One paper is shown as delivered before it was sent');
  if (needPapers()) {
    const e = S.ex.filter(x => !count(x)); e.length ? bad(`No paper added for ${e.map(x => x.id).join(', ')}`) : ok(S.ex.length === 1 ? 'The exhibit has its paper and page number' : `All ${S.ex.length} exhibits have papers and page numbers`); const hd = S.ex.filter(x => !x.files.length && x.hand); if (hd.length) warn(`Put in by hand and write the page numbers: ${hd.map(x => `${x.id} (${range(x.from, x.from + x.hand - 1)})`).join(', ')}`);
    const blankRows = rowsOut.filter(r => !r.page).map(r => r.name); if (blankRows.length && !e.length) warn(`No page number in the index for: ${blankRows.join(', ')}`); if (S.ex.some(x => x.added && !x.desc.trim())) bad('An added exhibit has no description for the index'); if (S.ex.some(x => x.added)) warn('An exhibit was added to the index. Make sure the affidavit mentions it too.');
    ok('The index follows the order in which the bundle is bound');
  }
  if (S.kinds.has('main') && !S.vak.files.length) warn(`Put the signed vakalath in by hand${S.vak.hand ? ` at page ${range(S.vak.from, S.vak.from + S.vak.hand - 1)}` : ''}, and check how many counsel names it has`);
  const uns = chron.filter(r => !r.page || !r.para); if (uns.length && S.kinds.has('main')) warn(`Chronology: fill the page and para for row ${uns.map(r => r.no || r.ri).join(', ')} in the table below`); const un = chron.filter(r => r.page && r.para && !r.sure); if (un.length && S.kinds.has('main')) warn(`Chronology: check the page and para for row ${un.map(r => r.no || r.ri).join(', ')}`);
  if (S.kinds.has('main')) ['that no other writ or proceeding was filed', 'that there is no alternative remedy'].forEach((t, i) => { if (!av[i].page || !av[i].para) bad(`The affidavit does not seem to say ${t}, and the check list asks for its page and para. Add that para to the writ, or fill the page and para below if it is there in other words.`); });
  if (S.w.nisiCount && S.w.nisiCount !== S.R) bad(`The rule nisi says Respondent Nos. 1 to ${S.w.nisiCount}, but ${S.R} addresses were found`); if (S.w.usesCG && !S.w.fontInside) warn('Century Gothic is not inside the Word file. Use the button near the top to take it from this computer.');
  if (pages.some(p => Math.abs(p.v[2] - p.v[0] - 595.3) > 3 || Math.abs(p.v[3] - p.v[1] - 841.9) > 3)) warn('The writ is not set to A4 paper');
  return c.sort((a, b) => ({ bad: 0, warn: 1, ok: 2 }[a[0]] - { bad: 0, warn: 1, ok: 2 }[b[0]]));
}
const safe = s => s.replace(/[^\p{L}\p{N} ._-]+/gu, ' ').replace(/\s+/g, ' ').trim();
const who = () => safe((S.w.petitioner || 'Writ').toLowerCase().replace(/(^|\s)\S/g, x => x.toUpperCase())).slice(0, 50);
const urls = new Map(); const blobUrl = (b, t) => { if (!urls.has(b)) urls.set(b, URL.createObjectURL(new Blob([b], { type: t }))); return urls.get(b); };
const PDFT = 'application/pdf', DOCT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const outFiles = () => [...S.out.list.map(b => [`${Object.keys(KIND).indexOf(b.kind) + 1} ${safe(b.name.replace('/', ' '))} - ${who()}.pdf`, b.bytes, PDFT]), [`Print plan - ${who()}.pdf`, S.out.plan, PDFT], [`${safe(S.w.name.replace(/\.docx$/i, ''))} - filled.docx`, S.out.docx, DOCT]];
async function zipAll(btn) { btn.disabled = true; btn.textContent = 'Packing…'; const z = new JSZip(); outFiles().forEach(([n, b]) => z.file(n, b)); const b = await z.generateAsync({ type: 'blob', compression: 'STORE' }); const a = h('a', { href: URL.createObjectURL(b), download: `Bundles - ${who()}.zip` }); document.body.append(a); a.click(); a.remove(); btn.disabled = false; btn.textContent = 'Download everything'; }
async function run() {
  if (S.busy) return; S.busy = true; S.error = ''; S.show = false; draw(); $('#make').scrollIntoView({ block: 'center' }); const bar = $('#bar i'), msg = $('#msg'); let base = 0;
  const say = (t, p) => { msg.textContent = t; bar.style.width = `${Math.round(p * 100)}%`; };
  const off = onEngineProgress(s => { if (s.phase === 'download' && !base) { const mb = x => Math.round(x / 1e6); say(`First time only: getting the page-layout engine, ${mb(s.done)} of ${mb(s.total)} MB`, Math.min(0.99, s.done / s.total)); } });
  try { await loadEngine(); base = 1; urls.forEach(u => URL.revokeObjectURL(u)); urls.clear(); S.out = await build(say); S.fixPages = S.out.pages.length; S.stale = false; S.show = true; } catch (e) { console.error(e); S.error = e.message; }
  off(); S.busy = false; draw(); if (S.show) scrollTo({ top: 0 });
}
function zoom(i) { const d = h('dialog', {}, h('form', { method: 'dialog' }, h('button', { class: 'btn sm' }, 'Close'))); document.body.append(d); d.onclose = () => d.remove(); d.onclick = e => { if (e.target === d) d.close(); }; d.showModal(); thumb(S.out.doc, i, 820).then(c => d.append(c)); }
function make() {
  if (S.busy) return h('section', { class: 'sec make', id: 'make' }, h('div', { class: 'bar', id: 'bar' }, h('i')), h('p', { id: 'msg', role: 'status' }, 'Starting'));
  return h('section', { class: 'sec make', id: 'make' }, S.error && h('p', { class: 'note bad', role: 'alert' }, S.error), h('button', { type: 'button', class: 'btn go', disabled: !S.kinds.size, onclick: run }, S.out ? 'Make the files again' : 'Make the files'), S.out && link('See the last files', () => { S.show = true; draw(); scrollTo({ top: 0 }); }));
}
function results() {
  const o = S.out, files = outFiles(), bad = o.checks.some(c => c[0] === 'bad'), good = o.checks.filter(c => c[0] === 'ok'), todo = o.checks.filter(c => c[0] !== 'ok'); const items = l => h('ul', { class: 'list' }, l.map(([k, t]) => h('li', { class: k }, h('span', {}, t))));
  const cell = (obj, k, get, label) => h('input', { class: 'num', value: get, 'aria-label': label, oninput: e => { obj[k] = e.target.value.trim(); dirty(); } });
  const grid = h('div', { class: 'thumbs' }, o.map.map((p, i) => h('figure', { 'data-i': i }, h('button', { type: 'button', 'aria-label': `Look at page ${i + 1}`, onclick: () => zoom(i) }), h('figcaption', {}, o.num[i] ? `Page ${o.num[i]}` : 'Not numbered'), h('select', { 'aria-label': `Name of sheet ${i + 1}`, onchange: e => { S.partFix[i] = e.target.value; dirty(); } }, PARTS.map(([v, t]) => h('option', { value: v, selected: v === p }, t))))));
  const pages = fold('pages', `Pages of the writ (${o.map.length})`, h('p', { class: 'sub' }, 'If a page is named wrongly, change its name and make the files again.'), grid); let drawn = false;
  const paint = async () => { if (!pages.open || drawn) return; drawn = true; for (const f of grid.children) { const c = await thumb(o.doc, +f.dataset.i, 160).catch(() => null); if (c) $('button', f).append(c); } }; pages.addEventListener('toggle', paint); paint();
  return [h('section', { class: 'sec' }, h('h2', {}, bad ? 'Files made, but check this first' : 'Your files are ready'), h('p', { class: 'sub' }, `${plural(o.list.reduce((a, b) => a + b.sheets, 0), 'sheet')} in ${plural(o.list.length, 'bundle')}. Print on A4, one side, at actual size.`),
    h('div', { id: 'stale', class: 'note warn', hidden: !S.stale }, 'You changed something after these were made. ', link('Make them again', run)), todo.length > 0 && items(todo),
    h('ul', { class: 'files' }, files.map(([n, b, t], i) => { const x = o.list[i]; return h('li', {}, h('div', {}, h('b', {}, x ? x.name : t === PDFT ? 'Print plan' : 'Filled writ in Word'), h('span', {}, x ? plural(x.sheets, 'sheet') : t === PDFT ? 'What to print and how many' : 'To keep or correct')), t === PDFT && h('a', { class: 'btn sm', href: blobUrl(b, t), target: '_blank' }, 'Print'), h('a', { class: 'btn sm', href: blobUrl(b, t), download: n }, 'Save')); })),
    h('p', { class: 'acts' }, h('button', { type: 'button', class: 'btn go', onclick: e => zipAll(e.target) }, 'Save all'), h('button', { type: 'button', class: 'btn', onclick: () => { S.show = false; draw(); scrollTo({ top: 0 }); } }, 'Change details'))),
  h('section', { class: 'sec' }, fold('ok', `What was checked (${good.length} fine)`, items(good)),
    S.kinds.has('main') && fold('chron', 'Chronology and check list: page and para', h('p', { class: 'sub' }, 'Found by matching each event to the affidavit. Correct any that should point elsewhere, then make the files again.'), h('div', { class: 'scroll' }, h('table', {}, h('tr', {}, h('th', {}, 'Event'), h('th', {}, 'Page'), h('th', {}, 'Para')),
      o.chron.map(r => { const x = S.chronFix[r.ri] ??= {}; return h('tr', {}, h('td', {}, `${r.no ? r.no + '. ' : ''}${r.desc} `, (!r.sure || !r.page) && h('span', { class: 'tag' }, r.page ? 'Check' : 'Not found')), h('td', {}, cell(x, 'page', r.page, `Page for ${r.desc}`)), h('td', {}, cell(x, 'para', r.para, `Para for ${r.desc}`))); }),
      ['No other writ filed', 'No other remedy'].map((t, i) => h('tr', {}, h('td', {}, `Check list: ${t}`), h('td', {}, cell(S.avFix[i], 'page', o.av[i].page, `${t}, page`)), h('td', {}, cell(S.avFix[i], 'para', o.av[i].para, `${t}, para`))))))), pages)];
}

/* ---------- the page ---------- */
function draw() {
  const w = S.w, L = $('#left');
  if (!w) L.replaceChildren(h('section', { class: 'start' }, h('h1', {}, 'One writ in. Six bundles out.'), h('p', { class: 'lead' }, 'Give the Word file and the papers. The index, page numbers, copies and envelopes are done for you.'), dropper(h('button', { type: 'button', class: 'drop', onclick: () => pick('.docx', false, loadWrit) }, h('b', {}, 'Choose the writ'), h('span', {}, 'Word file (.docx), or drop it here')), loadWrit), S.error && h('p', { class: 'note bad', role: 'alert' }, S.error)));
  else L.replaceChildren(...[h('header', { class: 'case' }, h('div', {}, h('h1', {}, title(w.petitioner)), h('p', {}, `against ${plural(S.R, 'respondent')}${w.district ? `, ${title(w.district)} District` : ''}`)), link('Change writ', () => pick('.docx', false, loadWrit))),
    w.nisiCount > 0 && w.nisiCount !== w.respondents.length && h('p', { class: 'note warn' }, `The rule nisi says Respondent Nos. 1 to ${w.nisiCount}, but the address page lists ${w.respondents.length}. Correct the writ before filing.`),
    w.usesCG && !w.fontInside && h('div', { class: 'note warn' }, h('p', {}, 'Century Gothic is not saved inside this Word file, so lines could break differently from your Word.'), h('button', { type: 'button', class: 'btn sm', onclick: localFont }, 'Use Century Gothic from this computer'), S.error && h('p', {}, S.error)),
    ...(S.out && S.show ? results() : [form(), papers(), choose(), make()])].filter(Boolean));
  stack();
}
draw();
