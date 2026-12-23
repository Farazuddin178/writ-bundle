import { Writ, dmy, isoDate, render } from './docx.js';
import { loadEngine, onEngineProgress, toPdf } from './engine.js';
import { openPdf } from './pages.js';
import { readPaper, plan, KIND } from './bundles.js';
import { readPage, sortPages, inOrder } from './reader.js';
import { NAMES, plural, pagesFor, count, allByHand, lay, finish, numbers } from './build.js';
import { Viewer, h, drawPaper, findMarks } from './viewer.js';

const $ = (s, r = document) => r.querySelector(s);
const SHORT = { main: 'Main bundle', ia: 'IA and notices', misc: 'Misc (rule nisi)', gp: 'GP / Department', db: 'Division Bench', office: 'Office copy' };
const S = {}; let V = null;
const today = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };
const fresh = () => Object.assign(S, { w: null, tab: 'blanks', kinds: new Set(Object.keys(KIND)), view: 'main', R: 0, resp: [], from: '', filing: today(), wpno: '', iano: '', fee: '', iaFee: '', ex: [], pages: [], handAll: 0, vak: { id: 'V', hand: 1 }, opt: { env: true, ack: true, envSize: 'a4', perResp: false, officePapers: false }, chronFix: {}, avFix: [{}, {}], out: null, stale: false, error: '', busy: '', open: {}, live: null, sel: null, at: null, reading: 0, read: 0 });
fresh();
const F = k => S.w.fields.get(k), askOf = f => S.w.asks.find(a => a.id === f.ask);
const title = s => s.replace(/\b[A-Z]{3,}\b/g, x => (x === 'AND' ? 'and' : x[0] + x.slice(1).toLowerCase()));

/* ---------- small things ---------- */
{ const b = $('#theme'), dark = () => document.documentElement.dataset.theme === 'dark', on = () => { b.textContent = dark() ? 'Light' : 'Dark'; }; on(); b.onclick = () => { const t = dark() ? 'light' : 'dark'; document.documentElement.dataset.theme = t; try { localStorage.setItem('wb-theme', t); } catch { /* private window */ } on(); }; }
addEventListener('beforeunload', e => { if (S.w) e.preventDefault(); });
['dragover', 'drop'].forEach(t => addEventListener(t, e => e.preventDefault()));
const pick = (accept, multiple, cb) => { const i = h('input', { type: 'file', accept, multiple }); i.onchange = () => i.files.length && cb([...i.files]); i.click(); };
const dropper = (el, cb) => { el.addEventListener('dragover', e => { e.preventDefault(); e.stopPropagation(); el.classList.add('over'); }); el.addEventListener('dragleave', () => el.classList.remove('over')); el.addEventListener('drop', e => { e.preventDefault(); e.stopPropagation(); el.classList.remove('over'); if (e.dataTransfer.files.length) cb([...e.dataTransfer.files]); }); return el; };
const fold = (key, name, ...body) => { const d = h('details', { open: !!S.open[key] }, h('summary', {}, name), ...body); d.addEventListener('toggle', () => { S.open[key] = d.open; }); return d; };
const link = (t, on) => h('button', { type: 'button', class: 'link', onclick: on }, t);
const PAPERS = '.pdf,.docx,image/*';

/* ---------- the live page ---------- */
let timer = 0, running = false, again = false, gen = 0;
function changed(soon = 900) { if (S.out) { S.stale = true; const n = $('#stale'); if (n) n.hidden = false; } V?.overlay(); relight(false); clearTimeout(timer); timer = setTimeout(refresh, soon); }
async function refresh() {
  if (!S.w || S.busy) return; if (running) { again = true; return; } running = true; const me = ++gen, w = S.w; status(S.live ? 'Updating the page' : 'Laying out the writ');
  try {
    await lay(S, { marks: true, rounds: S.live ? 2 : 3, start: S.live, each: async r => {
      if (w !== S.w) throw new Error('changed'); const old = S.live; r.doc = await openPdf(r.pdf); if (w !== S.w) { r.doc.destroy(); throw new Error('changed'); }
      r.shown = new Map(r.v.fields); S.live = r; V.setDoc(r.doc); if (!old) $('#wait')?.remove(); show();
      const m = await findMarks(r.doc, () => S.live !== r || w !== S.w || again); if (m && S.live === r) { V.marks = m; V.overlay(); if (!old && S.tab === 'blanks') first(); else relight(false); }
    } });
    status('');
  } catch (e) { if (e.message !== 'changed') { console.error(e); status(''); note(e.message); } }
  running = false; if (again) { again = false; refresh(); }
}
const status = t => { const e = $('#live'); if (e) { e.textContent = t; e.hidden = !t; } };
const note = t => { const e = $('#wait'); if (e) e.replaceChildren(h('p', {}, t), h('button', { type: 'button', class: 'btn', onclick: () => refresh() }, 'Try again')); else { S.error = t; panel(); } };
/* the pages of the bundle in view, in binding order */
function show() {
  if (!V || !S.live) return; const L = S.live, items = [], N = numbers(S, L.map), numbered = ['main', 'gp', 'db', 'office'].includes(S.view), parts = [];
  for (const it of plan(S.view, S.R || 1, S.opt)) {
    let first = true; const add = (key, o, name) => { items.push({ key, ...o, head: first ? name : null, copies: it.copies, part: it.part }); if (first) parts.push([key, name]); first = false; };
    if (it.part === 'material') S.ex.forEach(x => pagesFor(S, x.id).forEach((p, i) => { first = !i; add(`p${p.id}`, { paper: p.g, no: numbered ? x.from + i : null, page: p }, `${x.id}  ${title(x.desc)}`); }));
    else if (it.part === 'vakalath') pagesFor(S, 'V').forEach((p, i) => add(`p${p.id}`, { paper: p.g, no: S.vak.from + i, page: p }, 'Vakalath'));
    else L.map.forEach((m, i) => { if (m === it.part) add(`own:${i}`, { own: i, no: numbered ? N.num[i] : null }, NAMES[it.part]); });
  }
  V.setItems(items); const s = $('#jump'); if (s) s.replaceChildren(...parts.map(([k, n]) => h('option', { value: k }, n))); if (V.cur) HOOKS.page(V.items.find(x => x.key === V.cur.key) || V.items[0]);
}
const sitesOf = a => S.w.sites.flatMap((s, i) => (a.keys.includes(s.key) ? [i] : []));
function relight(move = true) { const a = S.at; if (!a || !V) return; const n = V.light(sitesOf(a), S.nth, move); const st = $('#step'); if (st) { st.hidden = n < 2; $('b', st).textContent = `${Math.min(S.nth, n - 1) + 1} of ${n}`; S.places = n; } }
function look(a, n = 0) {     // shows where this answer goes
  S.at = a; S.nth = n; document.querySelectorAll('.f.cur').forEach(x => x.classList.remove('cur')); $(`.f[data-ask="${CSS.escape(a.id)}"]`)?.classList.add('cur');
  const ids = sitesOf(a), here = () => ids.some(i => V?.spots?.has(i)); if (V && S.live && !here()) for (const k of ['main', 'ia', 'misc']) { if (k === S.view) continue; const was = S.view; S.view = k; show(); if (here()) { $('#which').value = k; break; } S.view = was; show(); }
  relight();
}
const first = () => { const a = S.w.asks.find(x => !x.value) || FILING; look(a); if (matchMedia('(min-width: 901px)').matches) $(`.f[data-ask="${CSS.escape(a.id)}"] input, .f[data-ask="${CSS.escape(a.id)}"] textarea`)?.focus({ preventScroll: true }); };
const FILING = { id: 'filing', keys: ['filing', 'sworn'], label: 'Date of filing', value: 'x' };
const HOOKS = {
  spot(id) { const s = S.w.sites[id], f = s && F(s.key); if (!f) return null; const now = f.value ? render(s, f, f.value) : '', was = S.live?.shown.get(s.key) || ''; return { now, live: f.value !== was, label: f.ask ? askOf(f).label : f.label }; },
  press(id) { const f = F(S.w.sites[id].key), a = f.ask ? askOf(f) : FILING; if (S.tab !== 'blanks') { S.tab = 'blanks'; panel(); } const e = $(`.f[data-ask="${CSS.escape(a.id)}"]`); e?.closest('details')?.setAttribute('open', ''); const all = sitesOf(a).filter(i => V.spots.has(i)); look(a, Math.max(0, all.indexOf(id))); const i = e && $('input,textarea', e); if (i) { i.focus({ preventScroll: true }); e.scrollIntoView({ block: 'nearest' }); } },
  page(it) { const s = $('#jump'); if (s) { const at = V.items.slice(0, V.items.indexOf(it) + 1).findLast(x => x.head); if (at) s.value = at.key; } },
};

/* ---------- the writ ---------- */
async function loadWrit(files) {
  const f = files[0]; fresh(); V = null; gen++; clearTimeout(timer);
  try {
    if (!/\.docx$/i.test(f.name)) throw new Error('Choose the writ as a Word .docx file. A PDF cannot be filled.');
    const w = await Writ.open(new Uint8Array(await f.arrayBuffer()), f.name);
    if (!w.ok.petition || !w.ok.affidavit) throw new Error('This does not look like a writ in your office format. The "Memorandum of Writ Petition" and "Affidavit" headings were not found.');
    S.w = w; S.resp = w.respondents.slice(); S.R = S.resp.length || w.nisiCount; S.ex = w.exhibits.map(x => ({ ...x, desc0: x.desc, paper0: x.paper, hand: 0 }));
    S.from = 'MD FASI UDDIN (19272), Advocate\n16-2-836/2A/1, Madhava Nagar, Saidabad, Hyderabad - 500 059\nPh: 6301142050 / 8142550969';
    ['filing', 'sworn'].forEach(k => { if (F(k)) F(k).value = S.filing; });
  } catch (e) { S.error = e.message; S.w = null; }
  draw(); if (S.w) refresh();
}

/* ---------- 1. blanks ---------- */
function setFiling(v) { S.filing = v; const a = F('filing'), s = F('sworn'); if (a) a.value = v; if (s && !s.own) s.value = v; changed(); }
function setAsk(a, v, auto) {
  a.value = v; a.auto = !!auto; for (const k of a.keys) { const f = F(k); if (!f.own) f.value = v; }
  if (a.kind === 'date' && !auto && !['sent', 'delivered'].includes(a.id)) { const p = S.w.asks.find(x => x.id === 'sent'); if (p && (!p.value || p.auto)) { setAsk(p, v, true); const i = $('.f[data-ask="sent"] input'); if (i) i.value = v; } }   // papers usually go out the same day
  changed(); left();
}
function setNumbers(a, text) { a.raw = text; a.found = (text.toUpperCase().match(/\b[A-Z]{2}(?:\s?\d){9}\s?IN\b/g) || []).map(x => x.replace(/\s/g, '')); a.value = a.found.length >= a.keys.length ? 'x' : ''; a.keys.forEach((k, i) => { const f = F(k); if (!f.own) f.value = a.found[i] || ''; }); changed(); left(); }
const nice = a => (/^“/.test(a.label) ? a.label : a.label.replace(/^(P\d+) – date of the paper$/, (_, p) => { const x = S.ex.find(e => e.id === p); return `Date of ${p}${x ? `, ${x.desc.toLowerCase()}` : ''}`; }).replace(/\b(?!RTI|GHMC|P\d)[A-Z]{3,}\b/g, x => x[0] + x.slice(1).toLowerCase()));
function question(a) {
  const box = (...c) => h('label', { class: `f${S.at === a ? ' cur' : ''}`, 'data-ask': a.id, onfocusin: () => { if (S.at !== a) look(a); } }, ...c);
  if (a.kind === 'article') {
    const who = a.keys.map((k, i) => (F(k).who || '').match(/Respondent No\. ?\d+/)?.[0] || `No. ${i + 1}`), hint = h('small', {}), say = () => { hint.textContent = a.found?.length ? `${a.found.length} of ${a.keys.length} found` : a.keys.length > 1 ? `Paste them in this order: ${who.join(', ')}` : 'From the postal receipt'; };
    const t = h('textarea', { rows: a.keys.length > 1 ? 3 : 1, placeholder: 'EN123456789IN', oninput: e => { setNumbers(a, e.target.value); say(); } }, a.raw || ''); say(); return box(a.label, t, hint);
  }
  return box(nice(a), h('input', { type: a.kind === 'date' ? 'date' : 'text', inputmode: a.kind === 'age' ? 'numeric' : null, value: a.value, oninput: e => setAsk(a, e.target.value.trim()) }), a.places > 1 && h('small', {}, `Fills ${a.places} places`));
}
const left = () => { const n = S.w.asks.filter(a => !a.value).length, e = $('#n-blanks'); if (e) { e.textContent = n || ''; } };
function blanks() {
  const w = S.w, txt = (label, key, ph) => h('label', { class: 'f' }, label, h('input', { type: 'text', value: S[key], placeholder: ph, oninput: e => { S[key] = e.target.value.trim(); changed(); } })), each = [...w.fields.values()].filter(f => f.kind === 'date' && f.ask && askOf(f).keys.length > 1);
  return [h('p', { class: 'sub' }, w.asks.length ? 'Each blank is yellow on the page. Fill it here, or press it on the page. Skip what you do not have.' : 'This writ has no blanks except the filing date.'),
    h('div', { class: 'fields' }, h('label', { class: `f${S.at === FILING ? ' cur' : ''}`, 'data-ask': 'filing', onfocusin: () => { if (S.at !== FILING) look(FILING); } }, 'Date of filing', h('input', { type: 'date', value: S.filing, oninput: e => setFiling(e.target.value) })), w.asks.map(question)),
    fold('more', 'Case number, court fee, a different date', h('div', { class: 'fields' }, txt('W.P. number', 'wpno'), w.ok.ia && txt('I.A. number', 'iano'), w.feeLine && txt('Court fee on the writ (Rs.)', 'fee'), w.iaFeeLine && txt('Court fee on the IA (Rs.)', 'iaFee', '10'),
      F('sworn') && h('label', { class: 'f' }, 'Affidavit sworn on, if not the filing date', h('input', { type: 'date', value: F('sworn').own ? F('sworn').value : '', oninput: e => { const f = F('sworn'); f.own = !!e.target.value; f.value = e.target.value || S.filing; changed(); } })),
      each.map(f => h('label', { class: 'f' }, `${askOf(f).label}, only here`, h('input', { type: 'date', value: f.own ? f.value : '', oninput: e => { f.own = !!e.target.value; f.value = e.target.value || askOf(f).value; changed(); } }), h('small', {}, `…${f.before.slice(-50)} `, h('mark', {}, 'date'), f.after.slice(0, 40)))))),
    h('div', { class: 'next' }, h('button', { type: 'button', class: 'btn go', onclick: () => tab('papers') }, 'Next: papers'))];
}

/* ---------- 2. papers ---------- */
let pid = 0;
async function addPapers(files) {
  S.error = ''; const list = inOrder(files); S.reading += list.length; panel(); const fresh = [];
  for (const f of list) { try { const r = await readPaper(f, toPdf); if (!r.pages.length) throw new Error(`${f.name}: no pages inside.`); r.pages.forEach(g => { const p = { id: ++pid, g, name: f.name, file: `${f.name}#${f.size}`, ex: null, sure: false, text: '', wait: true }; S.pages.push(p); fresh.push(p); }); } catch (e) { S.error = [S.error, e.message].filter(Boolean).join(' '); } S.reading--; panel(); }
  sort(); panel(); show(); changed(1500); const w = S.w;
  await Promise.all(fresh.map(async p => { try { const r = await readPage(p.g); p.text = r.text; if (r.turn && p.g.turn == null) p.g.turn = r.turn; } catch (e) { console.error(e); } p.wait = false; p.thumb = null; if (w === S.w) { sort(); reading(); } }));
  if (w !== S.w) return; sort(); panel(); show(); changed(200);
}
/* puts every page with its exhibit; a page moved by hand stays where it was put */
function sort() { const r = sortPages(S.ex, S.w.chronology, S.pages); S.pages.forEach((p, i) => { if (p.fixed) return; p.ex = r[i].ex || S.ex[0]?.id || 'V'; p.sure = r[i].sure || p.wait; }); }
const reading = () => { const e = $('#reading'), n = S.pages.filter(p => p.wait).length; if (e) { e.hidden = !n; e.textContent = `Reading the papers to put them in order. ${S.pages.length - n} of ${S.pages.length} done.`; } };
const ordered = () => [...S.ex, S.vak].flatMap(x => pagesFor(S, x.id));
function thumb(p) {
  const x = p.ex === 'V' ? S.vak : S.ex.find(e => e.id === p.ex), no = S.live ? x.from + pagesFor(S, p.ex).indexOf(p) : ''; const hold = h('span', { class: 'pic' });
  const b = h('button', { type: 'button', class: `thumb${S.sel === p ? ' sel' : ''}${!p.sure ? ' ask' : ''}`, 'aria-label': `${p.ex === 'V' ? 'Vakalath' : p.ex}, page ${no}`, onclick: () => { S.sel = S.sel === p ? null : p; panel(); if (S.view !== 'main') { S.view = 'main'; $('#which').value = 'main'; show(); } V?.toItem(`p${p.id}`); } }, hold, h('span', { class: 'cap' }, h('b', {}, p.ex === 'V' ? 'Vak.' : p.ex), !p.sure && ' check'));
  if (p.thumb && p.turned === (p.g.turn || 0)) hold.append(p.thumb); else drawPaper(p.g, 150).then(c => { p.thumb = c; p.turned = p.g.turn || 0; hold.replaceChildren(c); }).catch(() => {}); return b;
}
function moveBar(p) {
  const done = () => { p.fixed = true; p.sure = true; panel(); show(); changed(); }, step = d => { const g = pagesFor(S, p.ex), q = g[g.indexOf(p) + d]; if (!q) return; const a = S.pages.indexOf(p), b = S.pages.indexOf(q); [S.pages[a], S.pages[b]] = [q, p]; g.forEach(z => { z.fixed = true; }); done(); };
  return h('div', { class: 'movebar' }, h('label', { class: 'f' }, 'This page is part of', h('select', { onchange: e => { p.ex = e.target.value; done(); } }, S.ex.map(x => h('option', { value: x.id, selected: p.ex === x.id }, `${x.id}  ${title(x.desc)}`)), h('option', { value: 'V', selected: p.ex === 'V' }, 'Vakalath'))),
    h('div', { class: 'row' }, !p.sure && link('It is right', done), link('Turn', () => { p.g.turn = ((p.g.turn || 0) + 90) % 360 || 360; done(); }), link('Earlier', () => step(-1)), link('Later', () => step(1)), link('Remove', () => { S.pages.splice(S.pages.indexOf(p), 1); S.sel = null; panel(); show(); changed(); })));
}
function papers() {
  const list = ordered(), none = S.ex.filter(x => !pagesFor(S, x.id).length), num = (v, on, label) => h('input', { class: 'num', type: 'number', min: 0, max: 999, value: v || '', 'aria-label': label, oninput: e => { on(Math.max(0, Math.floor(+e.target.value) || 0)); changed(); } });
  const add = dropper(h('button', { type: 'button', class: `drop${list.length ? ' thin' : ''}`, onclick: () => pick(PAPERS, true, addPapers) }, h('b', {}, list.length ? 'Add more' : 'Add the papers'), h('span', {}, 'Photos, scans or PDFs, all together, in any order')), addPapers);
  return [add, S.error && h('p', { class: 'note bad', role: 'alert' }, S.error), S.reading > 0 && h('p', { class: 'note' }, `Opening ${plural(S.reading, 'file')}…`), h('p', { class: 'note', id: 'reading', hidden: true, role: 'status' }),
    list.length > 0 && h('div', { class: 'thumbs' }, list.map(p => [thumb(p), S.sel === p && moveBar(p)])),
    list.length > 0 && none.length > 0 && !S.pages.some(p => p.wait) && h('div', { class: 'missing' }, h('p', {}, h('b', {}, 'No page yet for')), none.map(x => h('label', { class: 'by' }, h('span', {}, `${x.id}  ${title(x.desc)}`), num(x.hand, v => { x.hand = v; }, `${x.id}, pages added by hand`), 'pages by hand'))),
    !list.length && S.ex.length > 0 && h('label', { class: 'by all' }, h('span', {}, 'Adding the papers by hand instead? How many pages in all'), num(S.handAll, v => { S.handAll = v; }, 'Pages of papers added by hand')),
    fold('names', 'Names and dates in the index', h('div', { class: 'fields' }, S.ex.map(x => h('div', { class: 'ixrow' }, h('b', {}, x.id), h('input', { type: 'text', value: x.desc, 'aria-label': `${x.id}, name in the index`, oninput: e => { x.desc = e.target.value; changed(); } }), h('input', { type: 'text', value: /_{2}/.test(x.paper) ? '' : x.paper, placeholder: 'date', 'aria-label': `${x.id}, date in the index`, oninput: e => { x.paper = e.target.value || x.paper0; changed(); } })))),
      h('p', { class: 'row' }, link('Add an exhibit', () => { const n = Math.max(0, ...S.ex.map(x => +x.id.slice(1) || 0)) + 1; S.ex.push({ id: `P${n}`, added: true, desc: '', paper: '', paper0: '', hand: 0 }); S.open.names = true; panel(); }), S.ex.at(-1)?.added && link(`Remove ${S.ex.at(-1).id}`, () => { const x = S.ex.pop(); S.pages.forEach(p => { if (p.ex === x.id) { p.fixed = false; } }); sort(); panel(); show(); changed(); }))),
    h('div', { class: 'next' }, h('button', { type: 'button', class: 'btn go', onclick: () => tab('print') }, 'Next: print'))];
}

/* ---------- 3. print ---------- */
const safe = s => s.replace(/[^\p{L}\p{N} ._-]+/gu, ' ').replace(/\s+/g, ' ').trim(), who = () => safe(title(S.w.petitioner || 'Writ')).slice(0, 50);
const urls = new Map(), PDFT = 'application/pdf', DOCT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'; const blobUrl = (b, t) => { if (!urls.has(b)) urls.set(b, URL.createObjectURL(new Blob([b], { type: t }))); return urls.get(b); };
const outFiles = () => [...S.out.list.map(b => [`${Object.keys(KIND).indexOf(b.kind) + 1} ${safe(b.name.replace('/', ' '))} - ${who()}.pdf`, b.bytes, PDFT, b]), [`Print plan - ${who()}.pdf`, S.out.plan, PDFT], [`${safe(S.w.name.replace(/\.docx$/i, ''))} - filled.docx`, S.out.docx, DOCT]];
async function zipAll(b) { b.disabled = true; const z = new JSZip(); outFiles().forEach(([n, x]) => z.file(n, x)); const f = await z.generateAsync({ type: 'blob', compression: 'STORE' }), a = h('a', { href: URL.createObjectURL(f), download: `Bundles - ${who()}.zip` }); document.body.append(a); a.click(); a.remove(); b.disabled = false; }
async function run() {
  if (S.busy) return; S.error = ''; S.busy = 'Starting'; panel(); clearTimeout(timer); const say = (t, p) => { S.busy = t; const m = $('#msg'), b = $('#bar i'); if (m) { m.textContent = t; b.style.width = `${Math.round(p * 100)}%`; } };
  try { while (running || S.pages.some(p => p.wait)) { say(running ? 'Finishing the page' : 'Reading the papers', 0.05); await new Promise(r => setTimeout(r, 200)); } urls.forEach(u => URL.revokeObjectURL(u)); urls.clear(); S.out = await finish(S, S.live, say); S.stale = false; } catch (e) { console.error(e); S.error = e.message; }
  S.busy = ''; panel(); changed(50); if (S.out) { S.stale = false; const n = $('#stale'); if (n) n.hidden = true; }
}
function print() {
  const tick = (k, t) => h('label', { class: 'check' }, h('input', { type: 'checkbox', checked: S.opt[k], onchange: e => { S.opt[k] = e.target.checked; show(); changed(); } }), t), o = S.out;
  const items = l => h('ul', { class: 'list' }, l.map(([k, t]) => h('li', { class: k }, h('span', {}, t)))), bad = o?.checks.some(c => c[0] === 'bad'), todo = o?.checks.filter(c => c[0] !== 'ok') || [], good = o?.checks.filter(c => c[0] === 'ok') || [];
  const cell = (obj, k, v, label) => h('input', { class: 'num', value: v, 'aria-label': label, oninput: e => { obj[k] = e.target.value.trim(); changed(); } });
  return [h('div', { class: 'kinds' }, Object.keys(KIND).map(k => h('div', { class: `kind${S.view === k ? ' on' : ''}` }, h('input', { type: 'checkbox', checked: S.kinds.has(k), 'aria-label': `Make the ${KIND[k]}`, onchange: e => { e.target.checked ? S.kinds.add(k) : S.kinds.delete(k); changed(); } }), h('button', { type: 'button', onclick: () => { view(k); panel(); } }, SHORT[k]), o && !S.stale && o.list.find(b => b.kind === k) && h('small', {}, plural(o.list.find(b => b.kind === k).sheets, 'sheet'))))),
    S.kinds.has('office') && tick('officePapers', 'Put the papers in the office copy too. Without this it has the full index only.'),
    (S.kinds.has('ia') || S.kinds.has('misc')) && fold('env', `Envelopes and copies for ${plural(S.R, 'respondent')}`, tick('env', 'Print the envelopes'), tick('ack', 'Print the acknowledgment sheets'), tick('perResp', 'Keep one full set together for each respondent'),
      h('div', { class: 'fields' }, h('label', { class: 'f' }, 'Envelope size', h('select', { onchange: e => { S.opt.envSize = e.target.value; changed(); } }, [['a4', 'On A4, to cut and paste'], ['10x4.5', '10 x 4.5 inch'], ['9x4', '9 x 4 inch']].map(([v, t]) => h('option', { value: v, selected: S.opt.envSize === v }, t)))), h('label', { class: 'f' }, 'From', h('textarea', { rows: 3, oninput: e => { S.from = e.target.value; changed(); } }, S.from)), S.resp.map((t, i) => h('label', { class: 'f' }, `Respondent No. ${i + 1}`, h('textarea', { rows: 2, oninput: e => { S.resp[i] = e.target.value; changed(); } }, t))))),
    S.error && h('p', { class: 'note bad', role: 'alert' }, S.error),
    S.busy ? h('div', { class: 'making' }, h('div', { class: 'bar', id: 'bar' }, h('i')), h('p', { id: 'msg', role: 'status' }, S.busy)) : h('div', { class: 'next' }, h('button', { type: 'button', class: `btn${o && !S.stale ? '' : ' go'}`, disabled: !S.kinds.size, onclick: run }, o ? 'Make the files again' : 'Make the files')),
    o && !S.busy && [h('h2', {}, bad ? 'Made, but check this first' : 'Your files are ready'), h('p', { class: 'note warn', id: 'stale', hidden: !S.stale }, 'You changed something after these were made. Make them again.'), todo.length > 0 && items(todo),
      h('ul', { class: 'files' }, outFiles().map(([n, b, t, x]) => h('li', {}, h('span', {}, h('b', {}, x ? x.name : t === PDFT ? 'Print plan' : 'Filled writ in Word'), x && ` ${plural(x.sheets, 'sheet')}`), t === PDFT && h('a', { class: 'link', href: blobUrl(b, t), target: '_blank' }, 'Print'), h('a', { class: 'link', href: blobUrl(b, t), download: n }, 'Save')))),
      h('div', { class: 'next' }, h('button', { type: 'button', class: `btn${S.stale ? '' : ' go'}`, onclick: e => zipAll(e.target) }, 'Save all')), h('p', { class: 'sub' }, 'Print on A4, one side, at actual size.'), fold('ok', `What was checked (${good.length} fine)`, items(good)),
      S.kinds.has('main') && fold('chron', 'Page and para in the chronology', h('p', { class: 'sub' }, 'Found by matching each event to the affidavit. Correct any that should point elsewhere.'), h('table', {}, h('tr', {}, h('th', {}, 'Event'), h('th', {}, 'Page'), h('th', {}, 'Para')), o.chron.map(r => { const x = S.chronFix[r.ri] ??= {}; return h('tr', { class: !r.sure || !r.page ? 'ask' : null }, h('td', {}, `${r.no ? r.no + '. ' : ''}${r.desc}`), h('td', {}, cell(x, 'page', r.page, `Page for ${r.desc}`)), h('td', {}, cell(x, 'para', r.para, `Para for ${r.desc}`))); }), ['No other writ filed', 'No other remedy'].map((t, i) => h('tr', {}, h('td', {}, `Check list: ${t}`), h('td', {}, cell(S.avFix[i], 'page', o.av[i].page, `${t}, page`)), h('td', {}, cell(S.avFix[i], 'para', o.av[i].para, `${t}, para`))))))]];
}
async function localFont() {
  try {
    if (!window.queryLocalFonts) throw new Error('Use Chrome or Edge on the computer that has Word.');
    const l = (await window.queryLocalFonts()).filter(x => /^Century ?Gothic/i.test(x.family)), get = async re => { const x = l.find(y => re.test(y.style)); return x && new Uint8Array(await (await x.blob()).arrayBuffer()); };
    const o = { Regular: await get(/^regular$/i), Bold: await get(/^bold$/i), Italic: await get(/^italic$/i) }; if (!o.Regular || !o.Bold) throw new Error('Century Gothic is not installed on this computer.');
    S.w.fonts = o; S.w.fontInside = true; S.error = ''; S.live = null; changed(0);
  } catch (e) { S.error = e.message; } panel();
}

/* ---------- the screen ---------- */
const TABS = [['blanks', 'Blanks'], ['papers', 'Papers'], ['print', 'Print']], BODY = { blanks, papers, print };
function tab(t) { S.tab = t; panel(); $('#panel').scrollTo?.({ top: 0 }); if (t === 'papers') { S.at = null; V?.light([]); $('#step').hidden = true; const i = V?.items.find(x => x.part === 'index'); if (i) V.toItem(i.key); } if (t === 'blanks' && S.at) look(S.at, S.nth); }
function view(k) { S.view = k; const s = $('#which'); if (s) s.value = k; show(); V.el.scrollTo({ top: 0 }); }
function panel() {
  if (!S.w) return; const w = S.w, p = $('#panel'), at = p.scrollTop, n = { blanks: w.asks.filter(a => !a.value).length || '', papers: S.pages.length || '', print: '' };
  $('#tabs').replaceChildren(...TABS.map(([k, t]) => h('button', { type: 'button', role: 'tab', 'aria-selected': String(S.tab === k), onclick: () => tab(k) }, t, h('i', { id: `n-${k}` }, String(n[k])))));
  p.replaceChildren(...[w.fixed.length > 0 && S.tab === 'blanks' && h('div', { class: 'note did' }, h('b', {}, 'Corrected in your writ'), w.fixed.map(t => h('p', {}, t))), w.nisiCount > 0 && w.nisiCount !== w.respondents.length && h('p', { class: 'note warn' }, `The rule nisi says Respondent Nos. 1 to ${w.nisiCount}, but the address page lists ${w.respondents.length}. Correct the writ before filing.`),
    w.usesCG && !w.fontInside && h('div', { class: 'note warn' }, h('p', {}, 'Century Gothic is not saved inside this Word file, so lines could break differently from your Word.'), link('Use Century Gothic from this computer', localFont)), ...BODY[S.tab]().flat(3)].filter(Boolean)); p.scrollTop = at; reading();
}
function draw() {
  const m = $('#main'); document.body.classList.toggle('work', !!S.w); $('#case').textContent = S.w ? title(S.w.petitioner) : ''; $('#other').hidden = !S.w;
  if (!S.w) { m.className = 'start'; m.replaceChildren(h('section', {}, h('h1', {}, 'Fill the writ on its own page.'), h('p', { class: 'lead' }, 'Every blank shows in yellow on the real page. Fill it, add the papers, and print all six bundles with the index done.'), dropper(h('button', { type: 'button', class: 'drop', onclick: () => pick('.docx', false, loadWrit) }, h('b', {}, 'Choose the writ'), h('span', {}, 'Word file (.docx), or drop it here')), loadWrit), S.error && h('p', { class: 'note bad', role: 'alert' }, S.error), h('p', { class: 'sub' }, 'Your writ and papers never leave this computer.')), sample()); return; }
  m.className = 'desk'; const el = h('div', { class: 'view', tabindex: 0, 'aria-label': 'Pages of the bundle' }, h('div', { class: 'wait', id: 'wait' }, h('div', { class: 'bar' }, h('i', { id: 'dl' })), h('p', { id: 'dlt', role: 'status' }, 'Laying out the writ')));
  m.replaceChildren(h('div', { class: 'side' }, h('div', { class: 'tabs', id: 'tabs', role: 'tablist' }), h('div', { class: 'panel', id: 'panel' })), h('div', { class: 'stage' }, h('div', { class: 'tools' }, h('select', { id: 'which', 'aria-label': 'Bundle shown', onchange: e => { view(e.target.value); if (S.tab === 'print') panel(); } }, Object.keys(KIND).map(k => h('option', { value: k, selected: k === S.view }, KIND[k]))), h('select', { id: 'jump', 'aria-label': 'Go to a part', onchange: e => V.toItem(e.target.value) }), h('span', { id: 'step', class: 'step', hidden: true }, h('button', { type: 'button', 'aria-label': 'Previous place', onclick: () => { S.nth = (S.nth - 1 + S.places) % S.places; relight(); } }, '‹'), h('span', {}, 'Place ', h('b', {})), h('button', { type: 'button', 'aria-label': 'Next place', onclick: () => { S.nth = (S.nth + 1) % S.places; relight(); } }, '›')), h('span', { id: 'live', class: 'live', role: 'status', hidden: true })), el));
  V = new Viewer(el, HOOKS); S.nth = 0; panel();
}
const sample = () => h('div', { class: 'sample', 'aria-hidden': 'true' }, h('p', { class: 'c' }, 'HIGH COURT FOR THE STATE OF TELANGANA AT HYDERABAD'), h('p', { class: 'c' }, 'W.P. No. ', h('span', { class: 'y' }), ' of 2026'), ...[92, 100, 96, 60].map(w => h('i', { style: `width:${w}%` })), h('p', {}, 'aged about ', h('span', { class: 'b' }, '45'), ' years, Occ: ', h('span', { class: 'y' })), ...[100, 94, 98, 100, 72].map(w => h('i', { style: `width:${w}%` })), h('p', {}, 'Hyderabad, Dt. ', h('span', { class: 'b' }, dmy(isoDate(today())))));
onEngineProgress(s => { const b = $('#dl'); if (!b) return; if (s.phase === 'download' && s.done < s.total) { b.style.width = `${Math.round(100 * s.done / s.total)}%`; $('#dlt').textContent = `First time only: getting the page engine, ${Math.round(s.done / 1e6)} of ${Math.round(s.total / 1e6)} MB. You can start filling now.`; } else if (s.phase === 'ready' || s.done >= s.total) { b.style.width = '100%'; $('#dlt').textContent = 'Laying out the writ'; } });
$('#other').onclick = () => pick('.docx', false, loadWrit);
draw(); if (navigator.connection?.saveData !== true) loadEngine().catch(() => {});
