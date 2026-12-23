import { Writ, dmy, isoDate, norm } from './docx.js';
import { loadEngine, onEngineProgress, toPdf } from './engine.js';
import { PARTS, PART, readPages, mapParts, pagesOf, affidavitLines, findPleading, findAverments, thumb, openPdf } from './pages.js';
import { readPaper, buildBundle, printPlan, KIND, range } from './bundles.js';

const $ = (s, r = document) => r.querySelector(s);
const h = (tag, a = {}, ...c) => {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(a || {})) { if (v == null || v === false) continue; if (k.startsWith('on')) e.addEventListener(k.slice(2), v); else if (k === 'class') e.className = v; else if (k === 'value') e.value = v; else if (k === 'checked') e.checked = v; else e.setAttribute(k, v === true ? '' : v); }
  e.append(...c.flat(9).filter(x => x != null && x !== false)); return e;
};
const plural = (n, w, p = w + 's') => `${n} ${n === 1 ? w : p}`;
const NAMES = { ...PART, material: 'Material papers', vakalath: 'Vakalath', envelope: 'Envelopes', ack: 'Acknowledgment' };
const STEPS = [['Writ', 'Upload the Word file'], ['Bundles', 'What to print'], ['Details', 'Fill the empty places'], ['Papers', 'Material and vakalath'], ['Print files', 'Check and download']];
const S = { step: 0, w: null };
const fresh = () => Object.assign(S, { w: null, step: 0, kinds: new Set(['main']), R: 0, resp: [], from: '', filing: '', wpno: '', iano: '', fee: '', iaFee: '', ex: [], vak: { files: [], hand: 1 }, opt: { env: true, ack: true, envSize: 'a4', perResp: false }, partFix: {}, chronFix: {}, avFix: [{}, {}], out: null, stale: false, error: '', confirmCopied: false });
fresh();
const F = k => S.w.fields.get(k);
const dirty = () => { if (S.out) S.stale = true; };

/* ---------- theme ---------- */
document.querySelectorAll('[data-t]').forEach(b => { const on = () => document.querySelectorAll('[data-t]').forEach(x => x.setAttribute('aria-pressed', x.dataset.t === document.documentElement.dataset.theme)); on(); b.onclick = () => { document.documentElement.dataset.theme = b.dataset.t; try { localStorage.setItem('wb-theme', b.dataset.t); } catch { /* private window */ } on(); }; });
addEventListener('beforeunload', e => { if (S.w) e.preventDefault(); });

/* ---------- steps ---------- */
const open = () => [...S.w.fields.values()].filter(f => !f.value && !f.skip);
function status(i) {
  if (!S.w) return i ? '' : STEPS[0][1];
  const f = S.w.fields.size, left = open().length;
  return [S.w.petitioner || S.w.name, plural(S.kinds.size, 'bundle'), left ? `${left} of ${f} empty` : 'All filled', needPapers() ? `${S.ex.filter(x => x.files.length || x.hand).length} of ${S.ex.length} papers` : 'Not needed', S.out ? (S.stale ? 'Changed, build again' : 'Ready') : 'Not built yet'][i];
}
const okStep = i => S.w && [true, S.kinds.size > 0, !open().length && S.filing, !needPapers() || S.ex.every(x => x.files.length || x.hand), S.out && !S.stale][i];
const needPapers = () => ['main', 'gp', 'db', 'office'].some(k => S.kinds.has(k));
function steps() {
  $('#steps').replaceChildren(...STEPS.map(([t], i) => h('button', { type: 'button', class: okStep(i) && i !== S.step ? 'ok' : '', 'aria-current': i === S.step ? 'step' : null, disabled: !S.w && i > 0, onclick: () => go(i) }, h('i', {}, okStep(i) && i !== S.step ? '✓' : String(i + 1)), h('b', {}, t), h('small', {}, status(i)))));
}
function go(i) { S.step = i; draw(); const y = $('.desk').getBoundingClientRect().top + scrollY - 14; if (scrollY > y) scrollTo({ top: y }); }
const nav = (next = 'Next', extra) => h('div', { class: 'nav' }, S.step > 0 && h('button', { type: 'button', class: 'btn', onclick: () => go(S.step - 1) }, 'Back'), extra, S.step < 4 && h('button', { type: 'button', class: 'btn go', onclick: () => go(S.step + 1) }, next));
const draw = () => { steps(); $('#panel').replaceChildren(...[sWrit, sKinds, sDetails, sPapers, sOut][S.step]().flat(5).filter(Boolean)); };
const pick = (accept, multiple, cb) => { const i = h('input', { type: 'file', accept, multiple }); i.onchange = () => i.files.length && cb([...i.files]); i.click(); };
const dropper = (el, cb) => { el.addEventListener('dragover', e => { e.preventDefault(); e.stopPropagation(); el.classList.add('over'); }); el.addEventListener('dragleave', () => el.classList.remove('over')); el.addEventListener('drop', e => { e.preventDefault(); e.stopPropagation(); el.classList.remove('over'); if (e.dataTransfer.files.length) cb([...e.dataTransfer.files]); }); return el; };
['dragover', 'drop'].forEach(t => addEventListener(t, e => e.preventDefault()));

/* ---------- 1 writ ---------- */
async function loadWrit(files) {
  const f = files[0]; fresh(); S.error = '';
  try {
    if (!/\.docx$/i.test(f.name)) throw new Error('Choose the writ as a Word .docx file. A PDF cannot be filled.');
    const w = await Writ.open(new Uint8Array(await f.arrayBuffer()), f.name); S.w = w;
    if (!w.ok.petition || !w.ok.affidavit) { S.w = null; throw new Error('This does not look like a writ in your office format. I could not find the "Memorandum of Writ Petition" and "Affidavit" headings.'); }
    S.resp = w.respondents.slice(); S.R = S.resp.length || w.nisiCount;
    S.ex = w.exhibits.map(x => ({ ...x, desc0: x.desc, paper0: x.paper, files: [], hand: 0 }));
    S.from = 'MD FASI UDDIN (19272), Advocate\n16-2-836/2A/1, Madhava Nagar, Saidabad, Hyderabad - 500 059\nPh: 6301142050 / 8142550969';
    loadEngine().catch(() => {});
  } catch (e) { S.error = e.message; S.w = null; }
  draw();
}
async function localFont() {
  try {
    if (!window.queryLocalFonts) throw new Error('Use Chrome or Edge on the computer that has Word.');
    const l = (await window.queryLocalFonts()).filter(x => /^Century ?Gothic/i.test(x.family)); const get = async re => { const x = l.find(y => re.test(y.style)); return x && new Uint8Array(await (await x.blob()).arrayBuffer()); };
    const o = { Regular: await get(/^regular$/i), Bold: await get(/^bold$/i), Italic: await get(/^italic$/i) }; if (!o.Regular || !o.Bold) throw new Error('Century Gothic is not installed on this computer.');
    S.w.fonts = o; S.w.fontInside = true; S.error = ''; dirty();
  } catch (e) { S.error = e.message; } draw();
}
function sWrit() {
  const w = S.w;
  const zone = dropper(h('button', { type: 'button', class: 'drop', onclick: () => pick('.docx', false, loadWrit) }, h('b', {}, w ? 'Use another writ' : 'Choose the writ (.docx)'), h('span', {}, w ? 'This clears what you have filled' : 'or drop the Word file here')), loadWrit);
  if (!w) return [h('h2', {}, 'Which writ?'), h('p', { class: 'sub' }, 'Give the Word file of the writ, in your office format.'), zone, S.error && h('p', { class: 'note bad', role: 'alert' }, S.error)];
  const miss = [['index', 'index table'], ['chronology', 'chronology table'], ['ia', 'interlocutory application']].filter(([k]) => !w.ok[k]).map(x => x[1]);
  return [h('h2', {}, w.petitioner || 'Writ read'), h('p', { class: 'sub' }, w.name),
    h('dl', { class: 'facts' }, [['Respondents', S.R || 'Not found'], ['Exhibits in the index', S.ex.length], ['Empty places to fill', w.fields.size], ['District', w.district || 'Not found']].map(([a, b]) => h('div', {}, h('dt', {}, a), h('dd', {}, String(b))))),
    miss.length > 0 && h('p', { class: 'note warn' }, `Not found in this file: ${miss.join(', ')}. Those parts will be missing from the bundles.`),
    w.nisiCount > 0 && w.nisiCount !== w.respondents.length && h('p', { class: 'note warn' }, `The rule nisi says Respondent Nos. 1 to ${w.nisiCount}, but the address page lists ${w.respondents.length}. Correct the writ before filing.`),
    w.usesCG && !w.fontInside && h('div', { class: 'note warn' }, h('p', {}, 'Century Gothic is not saved inside this Word file, so lines could break differently from your Word.'), h('button', { type: 'button', class: 'btn sm', onclick: localFont }, 'Use Century Gothic from this computer')),
    S.error && h('p', { class: 'note bad', role: 'alert' }, S.error), nav('Choose bundles', h('button', { type: 'button', class: 'link', onclick: () => pick('.docx', false, loadWrit) }, 'Use another writ (clears what you filled)'))];
}

/* ---------- 2 bundles ---------- */
const ABOUT = {
  main: 'Check list, index, service certificate, court fee, writ, half docket, annexure, affidavit, material, addresses, batta, vakalath, main prayer docket. 1 each.',
  ia: 'Court fee, take notice, IA prayer, docket, half docket prayer, envelopes and acknowledgment. For respondents only.',
  misc: 'Court fee, rule nisi, affidavit, envelopes and the half docket with the main prayer.',
  gp: 'Index, writ, docket, affidavit, material and prayer docket. 1 set.', db: 'Index, writ, docket, affidavit, material and prayer docket. 1 set.', office: 'Index, writ, docket, affidavit, material and prayer docket. 1 set.',
};
function sKinds() {
  const envs = S.kinds.has('ia') || S.kinds.has('misc'); const allOn = S.kinds.size === 6;
  return [h('h2', {}, 'What are we building?'), h('p', { class: 'sub' }, 'Tick one or more. Each comes out as its own PDF, in filing order.'),
    h('div', { class: 'kinds' }, Object.keys(KIND).map(k => h('label', { class: 'kind' }, h('input', { type: 'checkbox', checked: S.kinds.has(k), onchange: e => { e.target.checked ? S.kinds.add(k) : S.kinds.delete(k); dirty(); draw(); } }), h('b', {}, KIND[k]), h('span', {}, ABOUT[k])))),
    h('p', { style: 'margin-top:12px' }, h('button', { type: 'button', class: 'link', onclick: () => { S.kinds = new Set(allOn ? [] : Object.keys(KIND)); dirty(); draw(); } }, allOn ? 'Clear all' : 'Tick all six')),
    envs && [h('h3', {}, 'Copies for respondents'), h('p', { class: 'sub' }, `${plural(S.R, 'copy', 'copies')} each, one per respondent.`),
      h('label', { class: 'check' }, h('input', { type: 'checkbox', checked: S.opt.env, onchange: e => { S.opt.env = e.target.checked; dirty(); draw(); } }), 'Print the envelopes (addresses come from the writ)'),
      S.kinds.has('ia') && h('label', { class: 'check' }, h('input', { type: 'checkbox', checked: S.opt.ack, onchange: e => { S.opt.ack = e.target.checked; dirty(); } }), 'Print the acknowledgment sheets'),
      h('label', { class: 'check' }, h('input', { type: 'checkbox', checked: S.opt.perResp, onchange: e => { S.opt.perResp = e.target.checked; dirty(); } }), 'Arrange as one complete set per respondent, instead of all copies of each paper together'),
      S.opt.env && h('div', { class: 'row', style: 'margin-top:12px' }, h('label', { class: 'f' }, 'Envelope print size', h('select', { onchange: e => { S.opt.envSize = e.target.value; dirty(); } }, [['a4', 'On A4, to cut and paste'], ['10x4.5', 'Envelope 10 x 4.5 inch'], ['9x4', 'Envelope 9 x 4 inch']].map(([v, t]) => h('option', { value: v, selected: S.opt.envSize === v }, t))))),
      h('details', {}, h('summary', {}, `Addresses (${S.resp.length})`), h('label', { class: 'f', style: 'margin-bottom:14px' }, 'From', h('textarea', { rows: 3, oninput: e => { S.from = e.target.value; dirty(); } }, S.from)), S.resp.map((t, i) => h('label', { class: 'f', style: 'margin-bottom:12px' }, `Respondent No. ${i + 1}`, h('textarea', { rows: 2, oninput: e => { S.resp[i] = e.target.value; dirty(); } }, t))))],
    nav('Fill the details')];
}

/* ---------- 3 details ---------- */
function setField(f, v, el) {
  f.value = v; f.copied = false; dirty();
  if (f.kind === 'date' && f.noun1 && f.sec === 'dates' && v) for (const g of S.w.fields.values()) if (g !== f && g.kind === 'date' && g.noun1 === f.noun1 && g.noun1 !== 'date' && (g.sec === 'dates' || g.sec === 'exhibit') && g.pi !== f.pi && (!g.value || g.copied) && !g.skip && !g.own) { g.value = v; g.copied = true; }
  f.own = !!v; if (el) sync(el);
}
const LBL = { sent: 'Date it was sent', delivered: 'Date it was delivered', handover: 'Date of handover', rti: 'Date of the RTI application', complaint: 'Date of the complaint', application: 'Date of the application', representation: 'Date of the representation', reply: 'Date of the reply', notice: 'Date of the notice' };
let live = [];
function sync() { live.forEach(u => u()); steps(); }
function blankRow(f) {
  const inp = h('input', { class: 'in', type: f.kind === 'date' ? 'date' : 'text', inputmode: f.kind === 'age' ? 'numeric' : null, 'aria-label': f.label || `${f.before.slice(-60)} (blank) ${f.after.slice(0, 40)}`, placeholder: { article: 'EN123456789IN', age: 'Years', text: 'Type here' }[f.kind] || null });
  const tag = h('span', { class: 'tag', hidden: true }, 'Copied, please check'), skip = h('button', { type: 'button', class: 'link' }), row = h('div', { class: 'blank' }, h('div', {}, (f.label || LBL[f.noun]) && h('p', {}, h('b', {}, f.label || LBL[f.noun])), f.who && h('p', { class: 'meta' }, `To: ${f.who}`), f.head && h('p', { class: 'meta' }, f.head + (f.head.length > 88 ? '…' : '')), h('p', {}, f.before.length > 108 ? '…' : '', f.before, h('mark', {}, f.kind === 'date' ? 'date' : '____'), f.after, f.after.length > 78 ? '…' : ''), h('p', { class: 'meta' }, `${[...f.parts].join(', ')}${f.count > 1 ? `. Fills ${f.count} places.` : ''}`)), h('div', { class: 'side' }, inp, tag, skip));
  const paint = () => { if (document.activeElement !== inp) inp.value = f.value; tag.hidden = !f.copied; row.classList.toggle('skip', f.skip); skip.textContent = f.skip ? 'Fill it now' : 'Leave blank'; skip.hidden = !!f.value; inp.disabled = f.skip; };
  inp.oninput = () => { setField(f, inp.value.trim(), true); }; inp.onchange = () => { if (f.kind === 'article') { inp.value = f.value = inp.value.toUpperCase().replace(/\s/g, ''); } sync(); };
  tag.onclick = null; skip.onclick = () => { f.skip = !f.skip; dirty(); sync(); };
  live.push(paint); paint(); return row;
}
function setFiling(v) { S.filing = v; const a = F('filing'); if (a) a.value = v; const s = F('sworn'); if (s && !s.own) s.value = v; dirty(); }
function sDetails() {
  live = []; const L = [...S.w.fields.values()]; const by = s => L.filter(f => f.sec === s); const today = new Date();
  const iso = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  const txt = (label, key, small, ph) => h('label', { class: 'f' }, label, h('input', { type: 'text', value: S[key], placeholder: ph, oninput: e => { S[key] = e.target.value.trim(); dirty(); steps(); } }), small && h('small', {}, small));
  const fil = h('input', { type: 'date', value: S.filing, oninput: e => { setFiling(e.target.value); if (sw) sw.value = F('sworn').value; sync(); } }); let sw = null;
  if (F('sworn')) { sw = h('input', { type: 'date', value: F('sworn').value, oninput: e => { const f = F('sworn'); f.value = e.target.value; f.own = !!e.target.value; dirty(); sync(); } }); live.push(() => { if (document.activeElement !== sw) sw.value = F('sworn').value; }); }
  const n = F('filing')?.count || 0; const sec = (t, sub, l) => l.length > 0 && [h('h3', {}, t), sub && h('p', { class: 'sub', style: 'margin-bottom:6px' }, sub), l.map(blankRow)];
  return [h('h2', {}, 'Fill the empty places'), h('p', { class: 'sub' }, 'Each one is asked once and filled everywhere it appears.'),
    h('h3', {}, 'Filing'), h('div', { class: 'row' },
      h('label', { class: 'f' }, 'Date of filing', fil, h('small', {}, `Fills ${n} places in the index, certificates and sign-offs. `, h('button', { type: 'button', class: 'link', onclick: () => { fil.value = iso(today); setFiling(iso(today)); sync(); } }, 'Use today'))),
      sw && h('label', { class: 'f' }, 'Date the affidavit is sworn', sw, h('small', {}, 'Same as the filing date unless you change it.')),
      S.w.feeLine && txt('Court fee on the writ (Rs.)', 'fee', 'Printed on the check list.'), S.w.iaFeeLine && txt('Court fee on the IA (Rs.)', 'iaFee', 'The check list now shows 10.', '10'),
      txt('W.P. number', 'wpno', 'Leave empty if the Registry has not given it yet.'), S.w.ok.ia && txt('I.A. number', 'iano', 'Leave empty if not given yet.')),
    sec('Representations, posting and delivery', 'When you fill one date, places that look the same are filled too and marked for you to check.', by('dates')), sec('People', '', by('people')), sec('Other details', '', by('other')),
    h('div', { class: 'note' }, 'The hearing date, order date and similar gaps in the take notice, rule nisi and docket forms stay empty. They are written after the court gives them.'),
    nav('Add the papers')];
}

/* ---------- 4 papers ---------- */
async function addPapers(slot, files) {
  slot.busy = (slot.busy || 0) + files.length; slot.err = ''; draw();
  for (const f of files) { try { const r = await readPaper(f, toPdf); if (!r.pages.length) throw new Error(`${f.name}: no pages inside.`); slot.files.push(r); slot.hand = 0; } catch (e) { slot.err = e.message; } slot.busy--; dirty(); draw(); }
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
function slotRow(s, id, mid) {
  const add = files => addPapers(s, files); const hand = h('input', { class: 'in num', type: 'number', min: 0, max: 999, value: s.hand || '', 'aria-label': `${id}: number of pages to put in by hand`, oninput: e => { s.hand = Math.max(0, Math.floor(+e.target.value) || 0); dirty(); steps(); } });
  return dropper(h('div', { class: 'paper' }, h('b', {}, id), mid, h('div', { class: 'add' }, h('button', { type: 'button', class: 'btn sm', onclick: () => pick('.pdf,.docx,image/*', true, add) }, s.files.length ? 'Add more' : 'Add file')),
    h('div', { class: 'files' }, s.files.map((f, i) => h('span', { class: 'file' }, h('button', { type: 'button', class: 'nm', title: 'Look at the pages, or turn them', onclick: () => look(f) }, f.name), `${f.pages.length} p`, i > 0 && h('button', { type: 'button', 'aria-label': `Move ${f.name} earlier`, onclick: () => { s.files.splice(i - 1, 0, s.files.splice(i, 1)[0]); dirty(); draw(); } }, '‹'), h('button', { type: 'button', 'aria-label': `Remove ${f.name}`, onclick: () => { s.files.splice(i, 1); dirty(); draw(); } }, '×'))), s.busy > 0 && h('span', {}, 'Reading…'), !s.files.length && !s.busy && h('label', {}, 'or put in by hand: ', hand, ' pages'), s.err && h('span', { class: 'note bad', role: 'alert' }, s.err))), add);
}
function sPapers() {
  if (!needPapers()) return [h('h2', {}, 'No papers needed'), h('p', { class: 'sub' }, 'The bundles you ticked do not carry the material papers.'), nav('Build the print files')];
  live = [];
  const rows = S.ex.map(x => { const f = F('ex:' + x.id); const paper = f && x.paper === x.paper0 && f.kind === 'date' ? h('input', { class: 'in', type: 'date', value: f.value, 'aria-label': `${x.id} date of the paper`, oninput: e => { f.value = e.target.value; f.copied = false; f.own = !!f.value; dirty(); steps(); tg?.remove(); } }) : h('input', { class: 'in', value: f && !f.value && x.paper === x.paper0 ? '' : f?.value || x.paper, placeholder: 'Date of the paper', 'aria-label': `${x.id} date of the paper`, oninput: e => { if (f) { f.value = e.target.value; f.own = !!f.value; } else x.paper = e.target.value; dirty(); steps(); } }); const tg = f?.copied && h('span', { class: 'tag' }, 'Copied, please check');
    return slotRow(x, x.id, h('div', { class: 'two' }, h('input', { class: 'in', value: x.desc, 'aria-label': `${x.id} description in the index`, oninput: e => { x.desc = e.target.value; dirty(); } }), h('div', {}, paper, tg))); });
  let no = 0;
  return [h('h2', {}, 'Material papers'), h('p', { class: 'sub' }, 'Add each paper as PDF, photo or Word file. Page numbers and the index are worked out from these.'), rows,
    h('p', { style: 'margin:12px 0' }, h('button', { type: 'button', class: 'btn sm', onclick: () => { no = Math.max(0, ...S.ex.map(x => +x.id.slice(1) || 0)) + 1; S.ex.push({ id: 'P' + no, added: true, desc: '', paper: '', files: [], hand: 0 }); dirty(); draw(); } }, 'Add another exhibit'), S.ex.at(-1)?.added && h('button', { type: 'button', class: 'link', style: 'margin-left:16px', onclick: () => { S.ex.pop(); dirty(); draw(); } }, `Remove ${S.ex.at(-1).id}`)),
    S.kinds.has('main') && [h('h3', {}, 'Vakalath'), slotRow(S.vak, 'V', h('p', { style: 'padding-top:11px' }, 'Signed vakalath. Add the scan, or leave it as pages you put in by hand.'))], nav('Build the print files')];
}

/* ---------- 5 build ---------- */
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
  const U = { main: ['checklist', 'index', 'service', 'courtfee', 'petition', 'wpdocket', 'chronology', 'affidavit', 'address', 'batta', 'prayerdocket'], ia: ['courtfee', 'notice', 'ia', 'iadocket', 'iaprayer'], misc: ['courtfee', 'nisi', 'affidavit', 'prayerdocket'], gp: ['index', 'petition', 'wpdocket', 'affidavit', 'prayerdocket'] }; U.db = U.office = U.gp;
  S.kinds.forEach(k => U[k].forEach(p => need.add(p))); const miss = [...need].filter(p => !has(p)); miss.length ? bad(`Not found in the writ: ${miss.map(p => PART[p]).join(', ')}. Correct the page list below if a page is wrongly named.`) : ok('Every part the ticked bundles need was found');
  const split = Object.keys(ONE).filter(p => pagesOf(map, p).length > 1); split.length ? bad(`Spills to a second page: ${split.map(p => ONE[p]).join(', ')}`) : ok('Every one-page part sits on one page');
  const pr = pagesOf(map, 'petition').find(i => pages[i].n.includes('MAINPRAYER')); if (pr != null) /COUNSELFORPETITIONER/.test(pages[pr].n.slice(pages[pr].n.indexOf('MAINPRAYER'))) ? ok('The main prayer, date and signature are on one page') : bad('The main prayer runs on to another page');
  const af = pagesOf(map, 'affidavit').at(-1); if (af != null) /DEPONENT/.test(pages[af].n) && /VERIF/.test(pages[af].n) ? ok('The affidavit ends with the verification and deponent together') : warn('Look at the last page of the affidavit: the verification may have split');
  const left = open(); left.length ? bad(`${plural(left.length, 'place is', 'places are')} still empty. Go to Details${left.some(f => f.sec === 'exhibit') ? ' and Papers' : ''}, or mark them "Leave blank".`) : ok('No empty place is left unanswered'); if (!S.filing) bad('The date of filing is not filled');
  const sk = [...S.w.fields.values()].filter(f => f.skip && !f.value); if (sk.length) { const n = {}; sk.forEach(f => { const l = f.label || LBL[f.noun] || 'Missing detail'; n[l] = (n[l] || 0) + 1; }); warn(`Left blank on purpose, write by hand: ${Object.entries(n).map(([l, c]) => l + (c > 1 ? ` (${c} places)` : '')).join('; ')}`); }
  const cp = [...S.w.fields.values()].filter(f => f.copied); if (cp.length) warn(`${plural(cp.length, 'date was', 'dates were')} copied from a matching place. Check ${cp.length === 1 ? 'it' : 'them'} in Details.`);
  const fd = isoDate(S.filing); if (fd) { const late = [...S.w.fields.values()].filter(f => f.kind === 'date' && f.value && !['filing', 'sworn'].includes(f.key) && isoDate(f.value) > fd); if (late.length) bad(`${plural(late.length, 'date is', 'dates are')} later than the filing date: ${late.map(f => dmy(isoDate(f.value))).join(', ')}`); const sw = F('sworn'); if (sw?.value && isoDate(sw.value) > fd) bad('The affidavit is sworn after the filing date'); }
  for (const f of S.w.fields.values()) { if (f.kind === 'article' && f.value && !/^[A-Z]{2}\d{9}IN$/.test(f.value)) bad(`Speed Post number ${f.value} is not right. It should be 2 letters, 9 digits and IN.`); if (f.kind === 'age' && f.value && !(+f.value >= 18 && +f.value < 110)) bad(`${f.label}: "${f.value}" does not look right`); }
  const byNoun = {}; for (const f of S.w.fields.values()) if (f.kind === 'date' && f.value && f.noun1 && f.noun1 !== 'date' && f.noun1 !== 'sent') (byNoun[f.noun1] ??= new Set()).add(f.value);
  for (const [k, v] of Object.entries(byNoun)) if (v.size > 1) warn(`${(LBL[k.replace(/\d$/, '')] || 'Date').replace('Date of the', 'The')} has different dates in different places: ${[...v].map(x => dmy(isoDate(x))).join(' and ')}. Correct if they are two papers; otherwise fix it in Details.`);
  const sent = {}; for (const f of S.w.fields.values()) if (f.kind === 'date' && f.value && (f.noun === 'sent' || f.noun === 'delivered')) (sent[f.pi] ??= {})[f.noun] = f.value; if (Object.values(sent).some(x => x.sent && x.delivered && x.delivered < x.sent)) bad('One paper is shown as delivered before it was sent');
  if (needPapers()) {
    const e = S.ex.filter(x => !count(x)); e.length ? bad(`No paper added for ${e.map(x => x.id).join(', ')}`) : ok(S.ex.length === 1 ? 'The exhibit has its paper and page number' : `All ${S.ex.length} exhibits have papers and page numbers`); const hd = S.ex.filter(x => !x.files.length && x.hand); if (hd.length) warn(`Put in by hand and write the page numbers: ${hd.map(x => `${x.id} (${range(x.from, x.from + x.hand - 1)})`).join(', ')}`);
    const blankRows = rowsOut.filter(r => !r.page).map(r => r.name); if (blankRows.length && !e.length) warn(`No page number in the index for: ${blankRows.join(', ')}`); if (S.ex.some(x => x.added && !x.desc.trim())) bad('An added exhibit has no description for the index'); if (S.ex.some(x => x.added)) warn('An exhibit was added to the index. Make sure the affidavit mentions it too.');
    ok('The index follows the order in which the bundle is bound');
  }
  if (S.kinds.has('main') && !S.vak.files.length) warn(`Put the signed vakalath in by hand${S.vak.hand ? ` at page ${range(S.vak.from, S.vak.from + S.vak.hand - 1)}` : ''}, and check how many counsel names it has`);
  const uns = chron.filter(r => !r.page || !r.para); if (uns.length && S.kinds.has('main')) warn(`Chronology: fill the page and para for row ${uns.map(r => r.no || r.ri).join(', ')} in the table below`); const un = chron.filter(r => r.page && r.para && !r.sure); if (un.length && S.kinds.has('main')) warn(`Chronology: check the page and para for row ${un.map(r => r.no || r.ri).join(', ')}`);
  if (S.kinds.has('main')) ['that no other writ or proceeding was filed', 'that there is no alternative remedy'].forEach((t, i) => { if (!av[i].page || !av[i].para) bad(`The affidavit does not seem to say ${t}, and the check list asks for its page and para. Add that para to the writ, or fill the page and para below if it is there in other words.`); }); if (S.kinds.has('main') && S.w.feeLine && !S.fee) warn('Check list: the court fee amount is empty');
  if (S.w.nisiCount && S.w.nisiCount !== S.R) bad(`The rule nisi says Respondent Nos. 1 to ${S.w.nisiCount}, but ${S.R} addresses were found`); if (S.w.usesCG && !S.w.fontInside) warn('Century Gothic is not inside the Word file. Go to Writ and use the font from this computer.');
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
  if (S.busy) return; S.busy = true; S.error = ''; draw(); const bar = $('#bar i'), msg = $('#msg'); let base = 0;
  const say = (t, p) => { if (!msg.isConnected) return; msg.textContent = t; bar.style.width = `${Math.round(p * 100)}%`; };
  const off = onEngineProgress(s => { if (s.phase === 'download' && !base) { const mb = x => Math.round(x / 1e6); say(`First time only: getting the page-layout engine, ${mb(s.done)} of ${mb(s.total)} MB`, Math.min(0.99, s.done / s.total)); } });
  try { await loadEngine(); base = 1; const t = performance.now(); urls.forEach(u => URL.revokeObjectURL(u)); urls.clear(); S.out = await build(say); S.fixPages = S.out.pages.length; S.stale = false; S.took = performance.now() - t; } catch (e) { console.error(e); S.error = e.message; }
  off(); S.busy = false; if (S.step === 4) draw(); else steps();
}
function zoom(i) { const d = h('dialog', {}, h('form', { method: 'dialog' }, h('button', { class: 'btn sm' }, 'Close'))); document.body.append(d); d.onclose = () => d.remove(); d.onclick = e => { if (e.target === d) d.close(); }; d.showModal(); thumb(S.out.doc, i, 820).then(c => d.append(c)); }
function sOut() {
  const o = S.out; const head = [h('h2', {}, o && !S.stale ? 'Your print files' : 'Build the print files'), h('p', { class: 'sub' }, o && !S.stale ? `${plural(o.list.reduce((a, b) => a + b.sheets, 0), 'sheet')} in ${plural(o.list.length, 'bundle')}. Print on A4, single side, at actual size.` : 'The index is filled last, after every paper is numbered.')];
  if (S.busy) return [...head, h('div', { class: 'bar', id: 'bar' }, h('i')), h('p', { id: 'msg', role: 'status' }, 'Starting'), h('p', { class: 'meta', style: 'color:var(--ink3);margin-top:8px' }, 'Keep this tab open.')];
  const btn = h('button', { type: 'button', class: 'btn go', disabled: !S.kinds.size, onclick: run }, o ? 'Build again' : 'Build now'); const err = S.error && h('p', { class: 'note bad', role: 'alert' }, S.error);
  if (!o) return [...head, open().length > 0 && h('p', { class: 'note warn' }, `${plural(open().length, 'place is', 'places are')} still empty. You can build a trial now and finish later.`), !S.kinds.size && h('p', { class: 'note warn' }, 'Tick at least one bundle first.'), err, h('p', { style: 'margin-top:18px' }, btn), nav()];
  const cell = (obj, k, get, label) => h('input', { class: 'in num', value: get, 'aria-label': label, oninput: e => { obj[k] = e.target.value.trim(); dirty(); $('#stale').hidden = false; steps(); } });
  const files = outFiles();
  const grid = h('div', { class: 'thumbs' }, o.map.map((p, i) => { const b = h('button', { type: 'button', 'aria-label': `Look at page ${i + 1}`, onclick: () => zoom(i) }); return h('figure', { 'data-i': i }, b, h('figcaption', {}, o.num[i] ? `Bundle page ${o.num[i]}` : 'No page number'), h('select', { 'aria-label': `Name of sheet ${i + 1}`, onchange: e => { S.partFix[i] = e.target.value; dirty(); $('#stale').hidden = false; steps(); } }, PARTS.map(([v, t]) => h('option', { value: v, selected: v === p }, t)))); }));
  const det = h('details', {}, h('summary', {}, `Look at the pages of the writ (${o.map.length})`), h('p', { class: 'sub' }, 'If a page is named wrongly, change its name here and build again.'), grid);
  det.addEventListener('toggle', async () => { if (!det.open || det.done) return; det.done = true; for (const f of grid.children) { const c = await thumb(o.doc, +f.dataset.i, 160).catch(() => null); if (c) $('button', f).append(c); } });
  return [...head, h('div', { id: 'stale', class: 'note warn', hidden: !S.stale }, 'You changed something after this build. ', h('button', { type: 'button', class: 'link', onclick: run }, 'Build again')), err,
    h('ul', { class: 'list' }, o.checks.map(([k, t]) => h('li', { class: k }, h('span', {}, t)))),
    h('h3', {}, 'Bundles'), h('div', { class: 'out' }, files.map(([n, b, t], i) => { const x = o.list[i]; return h('div', { class: 'card' }, h('b', {}, x ? x.name : t === PDFT ? 'Print plan' : 'Filled writ (Word)'), h('span', {}, x ? plural(x.sheets, 'sheet') : t === PDFT ? 'What goes where, and how many copies' : 'To correct or keep'), h('div', {}, t === PDFT && h('a', { class: 'btn sm', href: blobUrl(b, t), target: '_blank' }, 'Open to print'), h('a', { class: 'btn sm', href: blobUrl(b, t), download: n }, 'Download'))); })),
    h('p', { style: 'margin-top:16px' }, h('button', { type: 'button', class: 'btn go', onclick: e => zipAll(e.target) }, 'Download everything')),
    needPapers() && h('details', {}, h('summary', {}, 'Index as printed'), h('div', { class: 'scroll' }, h('table', {}, h('tr', {}, h('th', {}, 'Paper'), h('th', {}, 'Pages')), [...o.rowsOut.filter(r => !['vak', 'address'].includes(r.k)).map(r => [`${/^P\d/.test(r.k || '') ? r.k + '  ' : ''}${r.name}`, r.page]), ...o.added.map(a => [`${a.id}  ${a.desc}`, a.page]), ...['address', 'vak'].map(k => o.rowsOut.find(r => r.k === k)).filter(Boolean).map(r => [r.name, r.page])].map(([a, b]) => h('tr', {}, h('td', {}, a), h('td', {}, b || '–')))))),
    S.kinds.has('main') && h('details', { open: o.chron.some(r => !r.sure || !r.page) }, h('summary', {}, 'Chronology and check list: page and para'), h('p', { class: 'sub' }, 'Worked out by finding each event in the affidavit. Correct any that should point elsewhere, then build again.'), h('div', { class: 'scroll' }, h('table', {}, h('tr', {}, h('th', {}, 'Event'), h('th', {}, 'Page'), h('th', {}, 'Para')),
      o.chron.map(r => { const x = S.chronFix[r.ri] ??= {}; return h('tr', {}, h('td', {}, `${r.no ? r.no + '. ' : ''}${r.desc} `, h('small', {}, r.dated), (!r.sure || !r.page) && h('span', { class: 'tag', style: 'margin-left:8px' }, r.page ? 'Check' : 'Not found')), h('td', {}, cell(x, 'page', r.page, `Page for ${r.desc}`)), h('td', {}, cell(x, 'para', r.para, `Para for ${r.desc}`))); }),
      ['Averment: previous proceedings', 'Averment: alternative relief'].map((t, i) => h('tr', {}, h('td', {}, t), h('td', {}, cell(S.avFix[i], 'page', o.av[i].page, `${t} page`)), h('td', {}, cell(S.avFix[i], 'para', o.av[i].para, `${t} para`))))))),
    det, nav('', btn)];
}
draw();
