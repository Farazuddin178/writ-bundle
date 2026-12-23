// Page numbers, index, chronology and checks. The same sums serve the live view and the finished files.
import { dmy, isoDate, norm } from './docx.js';
import { toPdf } from './engine.js';
import { PART, readPages, mapParts, pagesOf, affidavitLines, findPleading, findAverments } from './pages.js';
import { buildBundle, printPlan, KIND, range } from './bundles.js';

export const NAMES = { ...PART, material: 'Material papers', vakalath: 'Vakalath', envelope: 'Envelopes', ack: 'Acknowledgment' };
export const plural = (n, w, p = w + 's') => `${n} ${n === 1 ? w : p}`;
export const pagesFor = (S, id) => S.pages.filter(p => p.ex === id);
export const count = (S, x) => pagesFor(S, x.id).length || +x.hand || 0;
export const allByHand = S => !S.pages.some(p => p.ex !== 'V') && !S.ex.some(x => +x.hand) && +S.handAll > 0;
const ONE = { index: 'Index', service: 'Service certificate', courtfee: 'Court fee', wpdocket: 'Writ half docket', chronology: 'Annexure I & II', iadocket: 'IA docket', iaprayer: 'IA half docket', notice: 'Take notice', nisi: 'Rule nisi', prayerdocket: 'Main prayer half docket' };

/* running numbers, in the order the main bundle is bound */
export function numbers(S, map) {
  const num = Array(map.length).fill(null), span = {}; let n = 1;
  const run = p => { const ix = pagesOf(map, p); if (!ix.length) return; span[p] = range(n, n + ix.length - 1); ix.forEach(i => { num[i] = n++; }); };
  ['service', 'courtfee', 'petition', 'chronology', 'affidavit'].forEach(run); let together = '';
  if (allByHand(S)) { together = range(n, n + +S.handAll - 1); S.ex.forEach(x => { x.from = n; }); n += +S.handAll; }
  else for (const x of S.ex) { const c = count(S, x); x.from = n; span[x.id] = c ? range(n, n + c - 1) : ''; n += c; }
  run('address'); S.vak.from = n; const vc = count(S, S.vak); span.vak = vc ? range(n, n + vc - 1) : ''; n += vc;
  return { num, span, together, last: n - 1 };
}
const KEY = r => { const d = norm(r.desc); if (/^P\d+/.test(r.ex.replace('-', ''))) return r.ex.toUpperCase().replace('-', ''); return d.startsWith('SERVICE') ? 'service' : d.startsWith('COURTFEE') ? 'courtfee' : d.startsWith('WRITPETITION') ? 'petition' : d.startsWith('ANNEXURE') ? 'chronology' : d.startsWith('AFFIDAVIT') ? 'affidavit' : d.startsWith('VAKAL') ? 'vak' : d.startsWith('RESPONDENTADD') ? 'address' : null; };
function values(S, pages, map) {
  const w = S.w, filing = isoDate(S.filing), N = map ? numbers(S, map) : { num: [], span: {}, together: '' };
  const rowsOut = w.indexRows.filter(r => r.desc).map(r => { const k = KEY(r), x = S.ex.find(e => e.id === k && !e.added); return { ri: r.ri, k, name: x ? x.desc : r.desc, desc: x && x.desc !== x.desc0 ? x.desc : null, paper: x && x.paper !== x.paper0 ? x.paper : null, page: k ? N.span[k] ?? '' : '' }; });
  const v = { fields: new Map([...w.fields.values()].filter(f => f.value).map(f => [f.key, f.value])), filing, wpno: S.wpno, iano: S.iano, fee: S.fee, iaFee: S.iaFee, swap: true, together: N.together, chron: [], averments: [],
    rows: rowsOut.map(({ ri, desc, paper, page }) => ({ ri, desc, paper, page })), added: S.ex.filter(x => x.added).map(x => ({ id: x.id, desc: x.desc, paper: x.paper, filing: filing ? dmy(filing) : '___-__-____', page: N.span[x.id] ?? '' })) };
  let chron = [], av = [{ page: '', para: '' }, { page: '', para: '' }];
  if (map) {
    const aff = affidavitLines(pages, map);
    chron = w.chronology.map(r => { const dated = r.keys.reduce((t, k) => { const f = w.fields.get(k); return f?.value && isoDate(f.value) ? t.replace(/_{2,}[-.\/](?:_{2,}|\d{2})[-.\/](?:_{2,}|20\d\d)/, dmy(isoDate(f.value), '.')) : t; }, r.dated), hit = findPleading(aff, r.desc, dated), x = S.chronFix[r.ri] || {}; return { ...r, page: x.page ?? (hit ? String(N.num[hit.page]) : ''), para: x.para ?? (hit ? String(hit.para) : ''), sure: x.page != null || x.para != null || !!hit?.sure }; });
    v.chron = chron.map(({ ri, page, para }) => ({ ri, page, para })); const a = findAverments(aff);
    av = [0, 1].map(i => ({ page: S.avFix[i].page ?? (a[i] ? String(N.num[a[i].page]) : ''), para: S.avFix[i].para ?? (a[i] ? String(a[i].para) : '') })); v.averments = av;
  }
  return { v, rowsOut, chron, av, ...N };
}
const stamp = v => JSON.stringify([v.rows, v.added, v.chron, v.averments, v.together, [...v.fields], +v.filing, v.wpno, v.iano, v.fee, v.iaFee]);
/* lays the writ out until the numbers printed in it agree with the pages */
export async function lay(S, { marks = false, rounds = 4, start = null, each = null, say = null } = {}) {
  let cur = start ? values(S, start.pages, start.map) : values(S), r = null;
  for (let i = 0; i < rounds; i++) {
    say?.(i ? 'Checking the page numbers in the index' : 'Laying out the writ', 0.1 + i * 0.18);
    const pdf = await toPdf(await S.w.fill(cur.v, true, marks)), pages = await readPages(pdf), map = mapParts(pages); const next = values(S, pages, map), same = stamp(next.v) === stamp(cur.v);
    r = { pdf, pages, map, ...next, v: cur.v, same }; if (each) await each(r); if (same) break; cur = next;
  }
  return r;
}

export async function finish(S, start, say) {
  const w = S.w, L = await lay(S, { start, say }); const { pdf, map, pages, num } = L, filing = isoDate(S.filing);
  const wp = `W.P. No. ${S.wpno || '________'} of ${filing ? filing.getFullYear() : w.year}`, vp = pagesFor(S, 'V').map(p => p.g);
  const material = L.together ? [{ id: `P1 to ${S.ex.at(-1).id}`, pages: [], hand: +S.handAll, from: S.ex[0].from }] : S.ex.map(x => { const g = pagesFor(S, x.id).map(p => p.g); return { id: x.id, pages: g, hand: g.length ? 0 : +x.hand || 0, from: x.from }; });
  const s = { pdf, map, numbers: num, R: S.R, resp: S.resp, material, vakalath: { pages: vp, hand: vp.length ? 0 : +S.vak.hand || 0, from: S.vak.from }, ctx: { petitioner: w.petitioner, r1: (S.resp[0] || '').split(',')[0], wp, from: S.from } };
  const checks = verify(S, L), list = [], ks = Object.keys(KIND).filter(k => S.kinds.has(k));
  for (const [i, k] of ks.entries()) { say(`Putting together: ${KIND[k]}`, 0.55 + 0.35 * i / ks.length); list.push(await buildBundle(k, s, S.opt)); }
  say('Saving the Word file', 0.93); const docx = await w.fill(L.v, false);
  return { list, docx, plan: await printPlan(list, NAMES, s, checks.filter(c => c[0] !== 'ok' && c[0] !== 'did').map(c => c[1])), checks, ...L };
}

function verify(S, { map, pages, num, rowsOut, chron, av, together }) {
  const c = [], w = S.w, F = k => w.fields.get(k), ok = t => c.push(['ok', t]), warn = t => c.push(['warn', t]), bad = t => c.push(['bad', t]), has = p => map.includes(p), need = new Set(); const papers = ['main', 'gp', 'db', 'office'].some(k => S.kinds.has(k));
  w.fixed.forEach(t => c.push(['did', t]));
  const U = { main: ['checklist', 'index', 'service', 'courtfee', 'petition', 'wpdocket', 'chronology', 'affidavit', 'address', 'batta', 'prayerdocket'], ia: ['courtfee', 'notice', 'ia', 'iadocket', 'iaprayer'], misc: ['courtfee', 'nisi', 'affidavit', 'prayerdocket'], db: ['index', 'petition', 'wpdocket', 'affidavit', 'prayerdocket'] }; U.gp = U.office = [...U.db, 'ia', 'iadocket', 'iaprayer'];
  S.kinds.forEach(k => U[k].forEach(p => need.add(p))); const miss = [...need].filter(p => !has(p)); miss.length ? bad(`Not found in the writ: ${miss.map(p => PART[p]).join(', ')}`) : ok('Every part these bundles need is in the writ');
  const split = Object.keys(ONE).filter(p => pagesOf(map, p).length > 1); split.length ? bad(`Runs on to a second page: ${split.map(p => ONE[p]).join(', ')}`) : ok('Every one-page part sits on one page');
  const pr = pagesOf(map, 'petition').find(i => pages[i].n.includes('MAINPRAYER')); if (pr != null) /COUNSELFORPETITIONER/.test(pages[pr].n.slice(pages[pr].n.indexOf('MAINPRAYER'))) ? ok('The main prayer, date and signature are on one page') : bad('The main prayer runs on to another page');
  if (!w.splitPrayers) ok('Each prayer is one single para');
  const af = pagesOf(map, 'affidavit').at(-1); if (af != null) /DEPONENT/.test(pages[af].n) && /VERIF/.test(pages[af].n) ? ok('The affidavit ends with the verification and deponent together') : warn('Look at the last page of the affidavit: the verification may have split');
  const left = [...w.fields.values()].filter(f => !f.value); if (left.length) { const n = {}; left.forEach(f => { const l = w.asks.find(a => a.id === f.ask)?.label || f.label || 'Other blank'; n[l] = (n[l] || 0) + f.count; }); warn(`Still blank, to write by hand: ${Object.entries(n).map(([l, k]) => l + (k > 1 ? ` (${k} places)` : '')).join('; ')}`); } else ok('No blank is left');
  if (!S.filing) bad('The date of filing is empty');
  const fd = isoDate(S.filing); if (fd) { const late = [...w.fields.values()].filter(f => f.kind === 'date' && f.value && !['filing', 'sworn'].includes(f.key) && isoDate(f.value) > fd); if (late.length) bad(`${plural(late.length, 'date is', 'dates are')} later than the filing date: ${late.map(f => dmy(isoDate(f.value))).join(', ')}`); const sw = F('sworn'); if (sw?.value && isoDate(sw.value) > fd) bad('The affidavit is sworn after the filing date'); }
  for (const f of w.fields.values()) { if (f.kind === 'article' && f.value && !/^[A-Z]{2}\d{9}IN$/.test(f.value)) bad(`Speed Post number ${f.value} is not two letters, nine digits and IN`); if (f.kind === 'age' && f.value && !(+f.value >= 18 && +f.value <= 110)) bad(`${f.label}: ${f.value} does not look like an age`); }
  const sent = {}; for (const f of w.fields.values()) if (['sent', 'delivered'].includes(f.noun) && f.value) (sent[f.pi] ??= {})[f.noun] = f.value; if (Object.values(sent).some(x => x.sent && x.delivered && x.delivered < x.sent)) bad('One paper is shown as delivered before it was sent');
  if (papers) {
    if (together) warn(`Put the papers in by hand and write page numbers ${together} on them`);
    else {
      const e = S.ex.filter(x => !count(S, x)); e.length ? bad(`No paper added for ${e.map(x => x.id).join(', ')}, so the index has no page number there`) : ok(S.ex.length === 1 ? 'The exhibit has its paper and page number' : `All ${S.ex.length} exhibits have papers and page numbers`);
      const hd = S.ex.filter(x => !pagesFor(S, x.id).length && +x.hand); if (hd.length) warn(`Put in by hand and write the page numbers: ${hd.map(x => `${x.id} (${range(x.from, x.from + +x.hand - 1)})`).join(', ')}`);
      const un = S.pages.filter(p => !p.sure); if (un.length) warn(`Check that ${plural(un.length, 'paper is', 'papers are')} in the right place. Look for the yellow tag in Papers.`);
    }
    const other = rowsOut.filter(r => !r.page && !/^P\d/.test(r.k || '')).map(r => r.name); if (other.length) warn(`No page number in the index for: ${other.join(', ')}`); if (S.ex.some(x => x.added && !x.desc.trim())) bad('An added exhibit has no name for the index'); if (S.ex.some(x => x.added)) warn('An exhibit was added to the index. Make sure the affidavit mentions it too.');
  }
  if (S.kinds.has('main') && !pagesFor(S, 'V').length) warn(`Put the signed vakalath in by hand${S.vak.hand ? ` at page ${range(S.vak.from, S.vak.from + +S.vak.hand - 1)}` : ''}`);
  if (S.kinds.has('main')) {
    const uns = chron.filter(r => !r.page || !r.para); if (uns.length) warn(`Chronology: fill the page and para for row ${uns.map(r => r.no || r.ri).join(', ')}`); const un = chron.filter(r => r.page && r.para && !r.sure); if (un.length) warn(`Chronology: check the page and para for row ${un.map(r => r.no || r.ri).join(', ')}`);
    ['that no other writ or proceeding was filed', 'that there is no alternative remedy'].forEach((t, i) => { if (!av[i].page || !av[i].para) bad(`The affidavit does not seem to say ${t}, and the check list asks for its page and para. Add that para to the writ.`); });
  }
  if (w.nisiCount && w.nisiCount !== S.R) bad(`The rule nisi says Respondent Nos. 1 to ${w.nisiCount}, but ${S.R} addresses were found`); if (w.usesCG && !w.fontInside) warn('Century Gothic is not inside the Word file, so lines may break differently in Word');
  if (pages.some(p => Math.abs(p.v[2] - p.v[0] - 595.3) > 3 || Math.abs(p.v[3] - p.v[1] - 841.9) > 3)) warn('The writ is not set to A4 paper');
  const o = { bad: 0, warn: 1, did: 2, ok: 3 }; return c.sort((a, b) => o[a[0]] - o[b[0]]);
}
