// Reads the writ (.docx), finds every empty place, and fills it without touching the layout.
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const XML = 'http://www.w3.org/XML/1998/namespace';
const kids = (e, n) => [...e.childNodes].filter(c => c.nodeType === 1 && c.namespaceURI === W && (!n || c.localName === n));
const all = (e, n) => [...e.getElementsByTagNameNS(W, n)];
const val = (e, n) => e?.getAttributeNS(W, n);
export const norm = s => s.toUpperCase().replace(/[^A-Z0-9]/g, '');

function pieces(p) {            // text of a paragraph, with a pointer from every character to its <w:t>
  const out = [];
  const walk = e => { for (const c of e.childNodes) {
    if (c.nodeType !== 1) continue;
    if (c.namespaceURI === W) {
      if (c.localName === 't') { const s = c.textContent; for (let i = 0; i < s.length; i++) out.push([s[i], c, i]); continue; }
      if (c.localName === 'tab' && c.parentNode.localName === 'r') { out.push(['\t', null, 0, c]); continue; }
      if (c.localName === 'br' || c.localName === 'cr') { out.push(['\n', null, 0]); continue; }
      if (c.localName === 'pPr' || c.localName === 'p') continue;
    }
    walk(c);
  } };
  walk(p); return out;
}
export const ptext = p => pieces(p).map(x => x[0]).join('');
function setText(t, s) { t.textContent = s; t.setAttributeNS(XML, 'xml:space', 'preserve'); }
function replaceRange(p, a, b, s) {   // replace characters a..b; the new text takes the look of the first replaced character
  const m = pieces(p); const byT = new Map(); let first = null;
  for (let i = a; i < b; i++) { const [, t, k, tab] = m[i]; if (tab) tab.remove(); if (!t) continue; if (!first) first = [t, k]; if (!byT.has(t)) byT.set(t, new Set()); byT.get(t).add(k); }
  if (!first) { let i = a - 1; while (i >= 0 && !m[i][1]) i--; if (i < 0) return false; const [, t, k] = m[i]; const x = t.textContent; setText(t, x.slice(0, k + 1) + s + x.slice(k + 1)); return true; }
  for (const [t, set] of byT) {
    let o = ''; const src = t.textContent;
    for (let i = 0; i < src.length; i++) { if (t === first[0] && i === first[1]) o += s; if (!set.has(i)) o += src[i]; }
    setText(t, o);
  }
  return true;
}

/* ---------- marks for the live page: each blank gets its own shade, so it can be found on the drawn page ---------- */
export const shade = (id, done) => (done ? [200 + (id >> 7 & 7), 222 + (id >> 4 & 7), 240 + (id & 15)] : [248 + (id >> 7 & 7), 226 + (id >> 4 & 7), 124 + (id & 15)]);
export function unshade(r, g, b) {
  if (r >= 248 && g >= 226 && g < 234 && b >= 124 && b < 140) return (r - 248) << 7 | (g - 226) << 4 | (b - 124);
  if (r >= 200 && r < 208 && g >= 222 && g < 230 && b >= 240) return (r - 200) << 7 | (g - 222) << 4 | (b - 240);
  return -1;
}
const hex = c => c.map(x => x.toString(16).padStart(2, '0')).join('').toUpperCase();
function markRange(p, a, b, fill) {
  const runs = new Map(); pieces(p).slice(a, b).forEach(([, t, k, tab]) => { const n = t || tab; if (!n) return; const run = n.parentNode; if (run.localName !== 'r') return; if (!runs.has(run)) runs.set(run, new Map()); const m = runs.get(run); if (!m.has(n)) m.set(n, []); if (t) m.get(n).push(k); });
  for (const [run, m] of runs) {
    const d = run.ownerDocument, rp = kids(run, 'rPr')[0]; const make = () => { const x = d.createElementNS(W, 'w:r'); if (rp) x.appendChild(rp.cloneNode(true)); return x; };
    let cur = make(), on = false; const out = [cur]; const turn = v => { if (v !== on) { cur = make(); out.push(cur); on = v; if (v) { let q = kids(cur, 'rPr')[0]; if (!q) { q = d.createElementNS(W, 'w:rPr'); cur.insertBefore(q, cur.firstChild); } kids(q, 'shd').concat(kids(q, 'highlight')).forEach(z => z.remove()); const z = d.createElementNS(W, 'w:shd'); z.setAttributeNS(W, 'w:val', 'clear'); z.setAttributeNS(W, 'w:color', 'auto'); z.setAttributeNS(W, 'w:fill', fill); q.appendChild(z); } } };
    for (const c of [...run.childNodes]) {
      if (c === rp) continue; const ks = m.get(c);
      if (!ks) { turn(false); cur.appendChild(c); continue; }
      if (c.localName !== 't') { turn(true); cur.appendChild(c); continue; }
      const x = c.textContent, lo = Math.min(...ks), hi = Math.max(...ks) + 1;
      for (const [v, part] of [[false, x.slice(0, lo)], [true, x.slice(lo, hi)], [false, x.slice(hi)]]) { if (!part) continue; turn(v); const t = d.createElementNS(W, 'w:t'); setText(t, part); cur.appendChild(t); }
    }
    out.filter(x => [...x.childNodes].some(c => c.localName !== 'rPr')).forEach(x => run.parentNode.insertBefore(x, run)); run.remove();
  }
}

/* ---------- the office's layout rules, put right in the writ itself if they are broken ---------- */
const PORD = 'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange'.split(' ');
function pprop(p, tag, make = true) {
  let pp = kids(p, 'pPr')[0]; if (!pp) { if (!make) return null; pp = p.ownerDocument.createElementNS(W, 'w:pPr'); p.insertBefore(pp, p.firstChild); }
  let e = kids(pp, tag)[0]; if (e || !make) return e || null; e = p.ownerDocument.createElementNS(W, 'w:' + tag);
  const i = PORD.indexOf(tag); pp.insertBefore(e, kids(pp).find(c => PORD.indexOf(c.localName) > i) || null); return e;
}
const put = (e, o) => Object.entries(o).forEach(([k, v]) => e.setAttributeNS(W, 'w:' + k, String(v)));
export function tidy(d) {
  const body = all(d, 'body')[0], P = kids(body, 'p'), T = P.map(ptext), done = [];
  // each prayer is one running para
  let n = 0;
  for (let i = 0; i < P.length; i++) if (/^\s*(MAIN|INTERIM) PRAYER:?\s*$/.test(T[i])) {
    const run = []; for (let j = i + 1; j < P.length && !/^\s*(Sworn|Hyderabad|Date|Dt|Representation|INTERIM PRAYER|MAIN PRAYER)/.test(T[j]); j++) if (T[j].trim()) run.push(P[j]);
    if (run.length < 2) continue; n++; const a = run[0];
    for (const q of run.slice(1)) { const last = kids(a, 'r').at(-1), s = d.createElementNS(W, 'w:r'), rp = last && kids(last, 'rPr')[0]; if (rp) s.appendChild(rp.cloneNode(true)); const t = d.createElementNS(W, 'w:t'); setText(t, ' '); s.appendChild(t); a.appendChild(s); [...q.childNodes].forEach(c => { if (c.localName !== 'pPr') a.appendChild(c); }); q.remove(); }
    put(pprop(a, 'jc'), { val: 'both' }); const k = pprop(a, 'keepNext', false); if (k) k.remove();
  }
  if (n) done.push(`${n} ${n > 1 ? 'prayers were' : 'prayer was'} split into separate paras. Each is now one running para.`);
  // respondents: one straight line, and a space after each
  const m0 = T.findIndex(t => norm(t).startsWith('MEMORANDUMOFWRIT')); let on = false; const list = [];
  for (let i = Math.max(0, m0); i < P.length; i++) { const t = T[i].trim(), u = norm(t); if (/^And$/i.test(t) || /^RESPONDENTADDRESS/.test(u) || u === 'BATTA') { on = true; continue; } if (/^[….\s]*Respondents?$/i.test(t)) { on = false; continue; } if (on && t && all(P[i], 'numPr').length) list.push(P[i]); }
  const ind = p => { const e = pprop(p, 'ind', false); return e ? `${val(e, 'left') || val(e, 'start') || 0}/${val(e, 'hanging') || 0}/${val(e, 'firstLine') || 0}` : 'none'; };
  const gap = p => { const e = pprop(p, 'spacing', false), c = pprop(p, 'contextualSpacing', false); return c && !/^(0|false)$/.test(val(c, 'val') || '1') ? 0 : +(e && val(e, 'after')) || 0; };
  if (new Set(list.map(ind)).size > 1) { list.forEach(p => { ['ind', 'tabs'].forEach(k => pprop(p, k, false)?.remove()); put(pprop(p, 'ind'), { left: 0, hanging: 450 }); }); done.push('Some respondents were out of line. All are now in one straight line.'); }
  const tight = list.filter(p => gap(p) < 20); if (tight.length) { tight.forEach(p => { put(pprop(p, 'contextualSpacing'), { val: 0 }); put(pprop(p, 'spacing'), { after: 80 }); }); done.push('Respondents had no space between them. A space is added after each.'); }
  // grounds and other lettered points
  const af = T.findIndex(t => t.trim() === 'AFFIDAVIT'), end = T.findIndex((t, i) => i > af && /^\W*Interlocutory/.test(t)); let g = 0;
  for (let i = af + 1; af >= 0 && i < (end < 0 ? P.length : end) - 1; i++) if (/^\s*(\((?:[a-z]|\d{1,2}|[ivx]+)\)|[a-z]\))/.test(T[i]) && T[i + 1].trim() && P[i].parentNode && gap(P[i]) < 100) { g++; put(pprop(P[i], 'contextualSpacing'), { val: 0 }); put(pprop(P[i], 'spacing'), { after: 200 }); }
  if (g) done.push(`${g} ${g > 1 ? 'points' : 'point'} in the affidavit had no space after. The space is added.`);
  return done;
}

/* ---------- what counts as an empty place ---------- */
const TOK = [
  ['sworn', /_{2,}\s+of\s+[A-Z]{3,9}\.?,?\s+20\d\d/gi],
  ['article', /\b[A-Z]{2}_{3,}IN\b/g],
  ['age', /(?<=aged(?: about)?\s*)_{2,}(?=\s*years)/gi],
  ['occ', /(?<=Occ\.?:?\s*(?:Occupation:?)?\s*)_{2,}/gi],
  ['wpcite', /(?<=W\.?\s?P\.?\s?(?:\(\w+\))?\s?No\.?\s*)_{2,}/gi],
  ['dept', /(?<=DEPT\.?:\s*)_{2,}/gi],
  ['date', /_{2,}([-.\/])(?:_{2,}|\d{2})\1(?:_{2,}|20\d\d)/g],
  ['text', /_{2,}|\.{6,}|…{3,}|\[(?:[\s_•.…xX]*|[^\]]{0,60}\b(?:blank|insert|fill in|to be filled)\b[^\]]{0,60})\]/g],
];
function findBlanks(t) {
  const hit = [];
  for (const [kind, re] of TOK) for (const m of t.matchAll(re)) {
    const a = m.index, b = a + m[0].length;
    if (!hit.some(h => a < h.b && b > h.a)) hit.push({ kind, a, b, raw: m[0], sep: m[1] });
  }
  for (const h of hit) if (h.kind === 'text') { const b = t.slice(0, h.a); if (/^\s*\(\d{1,2}\)\s*$/.test(b) && /^\s*:/.test(t.slice(h.b))) { h.kind = 'date'; h.sep = '.'; continue; } if (/\b(?:delivered|delivered on|received on|dated|posted on)\s*$/i.test(b)) { h.kind = 'date'; h.sep = '.'; } else if (/Article Nos?\.?:?\s*$/i.test(b)) h.kind = 'article'; }
  return hit.sort((x, y) => x.a - y.a);
}

/* ---------- parts of the writ, from the text of the paragraphs ---------- */
function partOf(t, cur) {
  const n = norm(t);
  if (/^CHECKLISTFORWRIT/.test(n)) return 'checklist';
  if (/^CHRONOLOGYRUNNINGINDEX/.test(n)) return cur === 'checklist' || cur === '' ? 'index' : 'chronology';
  if (n === 'SERVICECERTIFICATE') return 'service';
  if (n === 'COURTFEE') return 'courtfee';
  if (/^MEMORANDUMOFWRITPETITION/.test(n)) return 'petition';
  if (n === 'AFFIDAVIT') return 'affidavit';
  if (/^INTERLOCUTORYAPPLICATION/.test(n)) return 'ia';
  if (/^RESPONDENTADDRESS/.test(n)) return 'address';
  if (n === 'BATTA') return 'batta';
  if (/^WRITOFCOURTORDERS/.test(n)) return 'nisi';
  if (n === 'WRITPETITION' && cur === 'nisi') return 'prayer';
  return cur;
}
const PNAME = { checklist: 'Check list', index: 'Index', service: 'Service certificate', courtfee: 'Court fee', petition: 'Writ petition', chronology: 'Chronology', affidavit: 'Affidavit', ia: 'Interlocutory application', address: 'Respondent address', batta: 'Batta', nisi: 'Rule nisi', prayer: 'Main prayer docket', '': 'Writ' };

const addressee = t => (t.match(/Addressee:\s*([^;]{3,110})/i) || [])[1] || '';
const NOUNS = [['delivered', /delivered|received (?:on|by)|receipt of|tracking/i], ['sent', /speed post|dispatch|registered post|by hand/i], ['handover', /handed (?:over|to)|handover/i], ['rti', /\bRTI(?:\s+applications?)?\b/i], ['objection', /objection/i], ['complaint', /complaint/i], ['application', /application/i], ['representation', /representation/i], ['reply', /\breply\b/i], ['notice', /notice/i]];
function nounFor(before, after) {
  if (/came to know[^.]*$/i.test(before.slice(-70))) return 'known';
  if (/^\W*(?:The )?\w+s? (?:was |were )?(?:received|delivered)\b/i.test(after) || /^\W*(?:The )?\w+s? (?:was |were )?(?:received|delivered)\b/i.test(before)) return 'delivered';
  const near = before.slice(-60);
  if (/delivered on\)?:?\s*$/i.test(near)) return 'delivered';
  if (/received on\s*$/i.test(near)) return 'delivered';
  if (/(dispatch|speed post|by hand|registered post)[^;.]*$/i.test(near)) return 'sent';
  let best = null, at = -1;
  for (const [n, re] of NOUNS) { const g = new RegExp(re.source, re.flags.replace('g', '') + 'g'); for (const m of near.matchAll(g)) if (m.index > at) { at = m.index; best = n; } }
  if (best === 'application' && /\bRTI\s+applications?[^;]{0,30}$/i.test(before)) return 'rti';
  if (best) return best;
  for (const [n, re] of NOUNS) { const g = new RegExp(re.source, re.flags.replace('g', '') + 'g'); for (const m of before.slice(-420).matchAll(g)) if (m.index > at) { at = m.index; best = n; } }
  if (best && best !== 'delivered' && best !== 'sent' && before.trim().length > 60) return best === 'application' && /\bRTI\s+application/i.test(before.slice(-420)) ? 'rti' : best;
  best = null;
  let bi = 1e9; for (const [n, re] of NOUNS) { const m = after.slice(0, 70).match(re); if (m && m.index < bi) { bi = m.index; best = n; } }
  return best || 'date';
}

/* a named paper, so its date is asked once: "release deed", "partition deed", "sale deed" */
function papername(s) {
  const T = 'deed|agreement|certificate|permit|licen[cs]e|will|memorandum|receipt|bill|report|decree|judgment'; const m = [...s.matchAll(new RegExp(`\\b(?:(deed|agreement|certificate)\\s+(?:of|for)\\s+([a-z]+)|([a-z]+)\\s+(${T}))\\b`, 'gi'))].at(-1); if (!m) return '';
  const [a, b] = m[1] ? [m[2], m[1]] : [m[3], m[4]]; return /^(the|a|an|said|this|that|by|of|registered|and|under|dated|to)$/i.test(a) ? '' : `${a} ${b}`;
}

export class Writ {
  static async open(buf, name) {
    const w = new Writ(); w.name = name; w.src = buf;
    let zip; try { zip = await JSZip.loadAsync(buf); } catch { throw new Error('This is not a Word .docx file. If it is an old .doc file, open it in Word and use Save As → Word Document (.docx).'); }
    if (!zip.file('word/document.xml')) throw new Error('This file has no Word document inside it.');
    w.zip = zip; w.xml = await zip.file('word/document.xml').async('string');
    const d = w.parse(); w.fixed = tidy(d); if (w.fixed.length) { w.xml = new XMLSerializer().serializeToString(d); if (!w.xml.startsWith('<?xml')) w.xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + w.xml; }
    w.scan(); await w.fontCheck(); return w;
  }
  parse() { const d = new DOMParser().parseFromString(this.xml, 'application/xml'); if (d.getElementsByTagName('parsererror').length) throw new Error('The Word file is damaged.'); return d; }
  async fontCheck() {
    const ft = this.zip.file('word/fontTable.xml') ? await this.zip.file('word/fontTable.xml').async('string') : '';
    this.usesCG = /Century Gothic/i.test(this.xml) || /Century Gothic/i.test(ft);
    const b = ft.match(/<w:font w:name="Century Gothic"[\s\S]*?<\/w:font>/i);
    this.fontInside = !!(b && /embedRegular/.test(b[0]));
  }
  scan() {
    const d = this.parse(); const body = all(d, 'body')[0];
    const P = all(body, 'p'); this.fields = new Map(); this.sites = [];
    const tables = all(body, 'tbl');
    this.idx = null; this.chr = null;
    tables.forEach((t, ti) => { const h = norm(kids(t, 'tr')[0]?.textContent || ''); if (/DESCRIPTION/.test(h) && /PAGE/.test(h)) { if (/EXH/.test(h)) this.idx ??= ti; else if (/PARA/.test(h)) this.chr ??= ti; } });
    this.exhibits = []; this.indexRows = [];
    const cellOf = new Map(), chrOf = new Map();
    if (this.idx != null) kids(tables[this.idx], 'tr').forEach((r, ri) => {
      const c = kids(r, 'tc'); if (!ri || c.length < 6) return; const tx = c.map(x => all(x, 'p').map(ptext).join(' ').trim());
      const row = { ri, ex: tx[1].replace(/\s/g, ''), desc: tx[2], paper: tx[3] }; this.indexRows.push(row);
      if (/^P-?\d+/i.test(row.ex)) this.exhibits.push({ id: row.ex.toUpperCase().replace('-', ''), ri, desc: row.desc, paper: row.paper });
      c.forEach((x, ci) => all(x, 'p').forEach(p => cellOf.set(p, { row, ci })));
    });
    this.chronology = [];
    if (this.chr != null) kids(tables[this.chr], 'tr').forEach((r, ri) => { const c = kids(r, 'tc'); if (!ri || c.length < 5) return; const tx = c.map(x => all(x, 'p').map(ptext).join(' ').trim()); const row = { ri, no: tx[0], desc: tx[1], dated: tx[2], page: tx[3], para: tx[4], keys: [] }; this.chronology.push(row); all(c[2], 'p').forEach(p => chrOf.set(p, row)); });

    let part = '', prev = '';
    P.forEach((p, pi) => {
      const t = ptext(p), inTbl = !!p.parentNode && p.parentNode.localName === 'tc'; if (!inTbl) part = partOf(t, part);
      const bl = findBlanks(t);
      bl.forEach((b, bi) => {
        const before = t.slice(0, b.a), after = t.slice(b.b); const cell = cellOf.get(p);
        const f = this.classify(b, before, after, part, cell, t, prev, chrOf.get(p));
        if (!f) return;
        this.sites.push({ pi, bi, key: f.key, kind: b.kind, sep: b.sep }); chrOf.get(p)?.keys.push(f.key);
        if (!this.fields.has(f.key)) this.fields.set(f.key, { ...f, count: 0, value: '', skip: false, parts: new Set(), pi });
        const F = this.fields.get(f.key); F.count++; F.parts.add(PNAME[part] || 'Writ');
      });
      if (t.trim()) prev = t.trim();
    });
    this.makeAsks();
    // parties
    const T = P.map(ptext); const full = T.join('\n');
    this.year = +(full.match(/W\.?\s?P\.?\s?N[Oo]\.?\s+OF\s+(20\d\d)/) || full.match(/OF\s+(20\d\d)/) || [0, 0])[1];
    const lines = (from, to) => { const a = P.findIndex((p, i) => p.parentNode.localName !== 'tc' && norm(T[i]).startsWith(from)); if (a < 0) return []; const o = []; for (let i = a + 1; i < T.length; i++) { const n = norm(T[i]); if (to.some(z => n.startsWith(z))) break; if (/^[….\s]*Respondents?\s*$/i.test(T[i])) break; if (T[i].trim()) o.push(T[i].trim().replace(/^\(?\d{1,2}[.)]\s*/, '').replace(/\s+/g, ' ')); } return o; };
    this.respondents = lines('RESPONDENTADDRESS', ['BATTA', 'INTERLOCUTORY']);
    if (!this.respondents.length) this.respondents = lines('BATTA', ['INTERLOCUTORY']);
    this.nisiCount = +(full.match(/Respondent\s*Nos?\.?\s*1\s*to\s*(\d+)/i) || [0, 0])[1];
    const bi = T.findIndex(x => /^\s*BETWEEN/i.test(x)); this.petitioner = '';
    for (let i = bi + 1; bi >= 0 && i < bi + 5; i++) if (T[i]?.trim()) { this.petitioner = T[i].trim(); break; }
    this.district = (full.match(/DISTRICT:\s*([A-Z][A-Z .-]+)/) || [])[1]?.trim() || '';
    this.hasMention = T.filter(x => /Mention page No/i.test(x)).length;
    this.feeLine = T.some(x => /Court Fee RS\s+\/-/i.test(x));
    this.iaFeeLine = T.some(x => /^\s*Court Fees Rs\s/i.test(x));
    this.splitPrayers = 0;   // every prayer must be one running para
    for (let i = 0; i < T.length; i++) if (/^\s*(MAIN|INTERIM) PRAYER:?\s*$/.test(T[i])) { let n = 0; for (let j = i + 1; j < T.length && !/^\s*(Sworn|Hyderabad|Date of|Representation|INTERIM PRAYER|MAIN PRAYER)/.test(T[j]); j++) if (T[j].trim()) n++; if (n > 1) this.splitPrayers++; }
    this.ok = { index: this.idx != null, chronology: this.chr != null, petition: /MEMORANDUM OF WRIT PETITION/i.test(full), affidavit: /\n\s*AFFIDAVIT\s*\n/i.test(full), ia: /Interlocutory Application/i.test(full) };
  }
  /* The short form: one question for each real-world fact, however many places it fills */
  makeAsks() {
    const F = [...this.fields.values()], two = new Set(F.filter(f => f.pos === 2 && F.some(g => g.pos === 1 && g.noun === f.noun)).map(f => f.noun)), n = {}, asks = new Map();
    const LAB = { application: 'application', representation: 'representation', complaint: 'complaint', rti: 'RTI application', reply: 'reply', notice: 'notice', objection: 'objection' };
    for (const f of F) {
      f.ask = null; if (f.key === 'filing' || f.key === 'sworn') continue;
      let id = null, label = f.label, kind = f.kind, opt = false;
      if (f.kind === 'date') {
        const noun = f.noun || 'date';
        if (LAB[noun]) {
          let k = ''; if (two.has(noun)) { const fam = f.sec === 'exhibit' ? 'ex' : f.key.startsWith('c:') ? 'chr' : /^\s*…?\(\d+\)\s*$/.test(f.before) ? 'list' : /^\s*On\s*$/i.test(f.before) ? 'on' : 'body'; k = f.pos || Math.min(2, (n[noun + fam] = (n[noun + fam] || 0) + 1)); }
          id = noun + k; label = `Date of the ${k === 1 ? 'first ' : k === 2 ? 'second ' : ''}${LAB[noun]}`;
        } else if (f.doc && noun !== 'sent' && noun !== 'delivered') { id = 'doc:' + norm(f.doc); label = `Date of the ${f.doc.toLowerCase()}`; } else if (noun === 'sent') { id = 'sent'; label = 'Date posted'; } else if (noun === 'delivered') { id = 'delivered'; label = 'Date delivered'; opt = true; } else if (noun === 'handover') { id = 'handover'; label = 'Date of handover'; } else if (noun === 'known') { id = 'known'; label = 'Date you came to know'; } else { id = f.key; label = f.label || 'Date'; opt = true; }
      } else if (f.kind === 'article') { id = 'articles'; label = 'Speed Post numbers'; } else { id = f.key; opt = f.kind !== 'age' && !/^Occ/.test(f.label) && f.count < 3; if (label === 'Missing detail') { const b = f.before.split(/_{2,}/).at(-1).trim().split(/\s+/).filter(Boolean).slice(-4), a = f.after.split(/_{2,}/)[0].trim().split(/\s+/).filter(x => /\w/.test(x)).slice(0, b.length > 2 ? 0 : 2); label = `“${[...b, '____', ...a].join(' ')}”`; } }
      if (!asks.has(id)) asks.set(id, { id, label, kind, opt, keys: [], value: '', places: 0 });
      const a = asks.get(id); a.keys.push(f.key); a.places += f.count; f.ask = id;
      if (f.key.startsWith('c:') && !a.about) a.about = f.after.trim(); 
    }
    const rank = a => ['application', 'representation', 'complaint', 'rti'].some(x => a.id.startsWith(x)) ? 0 : { sent: 1, delivered: 2, handover: 3, known: 4, articles: 9 }[a.id] ?? 5;
    this.asks = [...asks.values()].sort((a, b) => rank(a) - rank(b));
  }
  classify(b, before, after, part, cell, t, prev, chr) {
    const ctx = { before: before.replace(/\s+/g, ' ').slice(-110), after: after.replace(/\s+/g, ' ').slice(0, 80), part: PNAME[part] || 'Writ' };
    if (b.kind === 'dept') return null;
    if (chr && b.kind === 'text') b.kind = 'date', b.sep = '.';
    if (b.kind === 'sworn') return { key: 'sworn', kind: 'date', sec: 'filing', label: 'Date the affidavit is sworn', ...ctx };
    if (b.kind === 'date' || (cell && cell.ci === 3)) {
      if (cell) {
        const isEx = /^P-?\d+/i.test(cell.row.ex); const dn = cell.row.desc;
        if (cell.ci === 3 && isEx) return { key: 'ex:' + cell.row.ex.toUpperCase().replace('-', ''), kind: 'date', doc: papername(dn), noun: /RECEIPT/i.test(dn) && !/TRACKING/i.test(dn) ? 'sent' : /RTI/i.test(dn) ? 'rti' : nounFor(dn + ' ', ''), sec: 'exhibit', label: `${cell.row.ex} – date of the paper`, ...ctx };
        return { key: 'filing', kind: 'date', sec: 'filing', label: 'Date of filing', ...ctx };
      }
      if (/(?:^|\s)Dt\.?\s*:?\s*$/i.test(before) || /Filed on:?\s*$/i.test(before)) return { key: 'filing', kind: 'date', sec: 'filing', label: 'Date of filing', ...ctx };
      if (chr) return { key: `c:${chr.ri}:${norm(before)}`, kind: 'date', noun: nounFor(chr.desc.slice(0, 60), ''), doc: papername(chr.desc.slice(0, 60)), sec: 'dates', label: `Chronology row ${chr.no || chr.ri}`, head: '', ...ctx, before: '', after: ` ${chr.desc}`.slice(0, 120) };
      const noun = nounFor(before, after);
      const words = s => s.toLowerCase().replace(/[^a-z ]/g, ' ').replace(/\s+/g, ' ').trim();
      const own = noun === 'sent' || noun === 'delivered' || words(before + after).length < 25 ? norm(t).slice(0, 70) + '#' : '';   // each posting line is its own question
      const key = 'd:' + own + words(before).slice(-45) + '|' + words(after).slice(0, 100);
      const pos = /_{2,}[-.\/]\d{2}[-.\/]20\d\d,? and\s*$/.test(before) || /_{2,}[-.\/]\d{2}[-.\/]20\d\d [^;]{0,400}\band dated\s*$/.test(before) || /\bfurther\b/i.test(after.slice(0, 40)) || /\bfurther\s+\w+\s+dated\s*$/i.test(before) ? 2 : /^,? and\s+(?:dated\s+)?_{2,}/.test(after) || /^ [^;]{0,400}\band dated\s+_{2,}/.test(after) ? 1 : 0;
      return { key, kind: 'date', noun, doc: papername(before.slice(-90)) || (/^\s*\(\d{1,2}\)\s*$/.test(before) ? papername(after.slice(0, 40)) : ''), pos, sec: 'dates', label: '', who: noun === 'sent' || noun === 'delivered' ? addressee(t) : '', ...ctx, head: /^\s*\(\w{1,3}\)/.test(t) || noun === 'sent' || noun === 'delivered' ? '' : prev.slice(0, 90) };
    }
    if (b.kind === 'age' || b.kind === 'occ') {
      const who = [...before.matchAll(/\b(?:Sri|Smt|Mr|Mrs|Ms|Kum|Dr)\.?\s+[A-Z][^,;]{1,60}/g)].filter(x => !/[SWDCH]\/o\.?\s*$/i.test(before.slice(0, x.index))).map(x => x[0]);
      const self = before.match(/^\s*I,\s*((?:(?:Sri|Smt|Mr|Mrs|Ms)\.?\s+)?[A-Z][^,]{2,60}),/);
      const name = ((self ? self[1] : who.at(-1)) || before.replace(/^\s*\d+[.)]?\s*/, '').split(',')[0] || 'Party').trim();
      return { key: b.kind + ':' + norm(name.replace(/^(?:Sri|Smt|Mr|Mrs|Ms|Kum|Dr)\.?\s+/i, '')), kind: b.kind === 'age' ? 'age' : 'text', sec: 'people', label: b.kind === 'age' ? `Age of ${name}` : `Occupation of ${name}`, ...ctx };
    }
    if (b.kind === 'article') return { key: 'a:' + norm(t).slice(0, 70) + norm(before).slice(-20), kind: 'article', sec: 'dates', label: 'Speed Post article number', head: '', ...ctx, who: addressee(t) };
    if (b.kind === 'wpcite') return { key: 'w:' + norm(before).slice(-40), kind: 'text', sec: 'other', label: 'Writ petition number', ...ctx };
    return { key: 't:' + norm(before).slice(-40) + '|' + norm(after).slice(0, 25), kind: 'text', sec: 'other', label: 'Missing detail', ...ctx };
  }

  /* v: {fields: Map key -> text or null, filing: Date, wpno, iano, fee, iaFee, rows:[{ri,desc,paper,page}], added:[…], chron:[{ri,page,para}], averments:[{page,para}], swap} */
  async fill(v, forEngine = false, marks = false) {
    const d = this.parse(); const body = all(d, 'body')[0]; const P = all(body, 'p');
    const byP = new Map(); this.sites.forEach((s, id) => { if (!byP.has(s.pi)) byP.set(s.pi, []); byP.get(s.pi).push({ ...s, id }); });
    for (const [pi, list] of byP) {
      const p = P[pi]; const bl = findBlanks(ptext(p));
      for (const s of [...list].sort((a, b) => b.bi - a.bi)) {
        const b = bl[s.bi]; const F = this.fields.get(s.key); const o = v.fields.get(s.key);
        if (o == null || o === '') { if (marks) markRange(p, b.a, b.b, hex(shade(s.id, false))); continue; }
        const text = render({ ...b, sep: s.sep || b.sep }, F, o); replaceRange(p, b.a, b.b, text); if (marks) markRange(p, b.a, b.a + text.length, hex(shade(s.id, true)));
      }
    }
    const y = v.filing ? v.filing.getFullYear() : null;
    const WORDS = { 2026: 'two thousand twenty six', 2027: 'two thousand twenty seven', 2028: 'two thousand twenty eight', 2029: 'two thousand twenty nine', 2030: 'two thousand thirty' };
    let nAv = 0;
    for (const p of P) {
      let t = ptext(p), m;
      if ((m = t.match(/^(.*?(?:W\s?\.?\s?P\s?\.?\s?N[Oo]\s?\.?|W\.P\.?\s?No\.?))(\t\s*|\s{2,})(OF\s+)(20\d\d)/i)) && !/I\.?\s?A/i.test(m[1])) {
        const yp = m[1].length + m[2].length + m[3].length;
        if (y && +m[4] !== y) replaceRange(p, yp, yp + 4, String(y));
        if (v.wpno) replaceRange(p, m[1].length, m[1].length + m[2].length, ` ${v.wpno} `);
      } else if ((m = t.match(/^(.*?I\.?\s?A\.?\s?N[Oo]\.?)(\t\s*|\s{2,})(OF\s+)(20\d\d)/i))) {
        const yp = m[1].length + m[2].length + m[3].length;
        if (y && +m[4] !== y) replaceRange(p, yp, yp + 4, String(y));
        if (v.iano) replaceRange(p, m[1].length, m[1].length + m[2].length, ` ${v.iano} `);
      }
      if (y && y !== this.year && this.year) {   // printed year in the notice and rule nisi forms
        for (const re of [/\b(day(?:\s+of)?\s+)(20\d\d)\b/g, /\b(of\s{3,})(20\d\d)\b/g]) { t = ptext(p); for (const x of [...t.matchAll(re)].reverse()) if (+x[2] === this.year) { const a = x.index + x[1].length; replaceRange(p, a, a + 4, String(y)); } }
        if (WORDS[y] && WORDS[this.year]) { t = ptext(p); const i = t.toLowerCase().indexOf(WORDS[this.year]); if (i >= 0) replaceRange(p, i, i + WORDS[this.year].length, WORDS[y]); }
      }
      t = ptext(p);
      if (v.fee && (m = t.match(/Court Fee RS(\s+)\/-/i))) { const a = m.index + m[0].length - 2 - m[1].length; replaceRange(p, a, a + m[1].length, ` ${v.fee} `); }
      if (v.iaFee && (m = t.match(/^(\s*Court Fees Rs\s+)(\d+)/i))) replaceRange(p, m[1].length, m[1].length + m[2].length, String(v.iaFee));
      if (/Mention page No/i.test(t)) {
        const a = v.averments?.[nAv++];
        if (a?.page || a?.para) {
          t = ptext(p); m = t.match(/Para No\.?(\s+)\)?/i); if (m && a.para) { const s = m.index + m[0].indexOf(m[1]); replaceRange(p, s, s + m[1].length, ` ${a.para} `); }
          t = ptext(p); m = t.match(/page No\.?(\s+)(?=Para)/i); if (m && a.page) { const s = m.index + m[0].indexOf(m[1]); replaceRange(p, s, s + m[1].length, ` ${a.page}    `); }
        }
      }
    }
    const tables = all(body, 'tbl');
    if (this.idx != null && v.rows) {
      const tr = kids(tables[this.idx], 'tr'); const donor = tr[1];
      for (const r of v.rows) { const c = kids(tr[r.ri], 'tc'); if (r.desc != null) this.cell(c[2], r.desc, donor); if (r.paper != null) this.cell(c[3], r.paper, donor); if (r.page != null) this.cell(c[5], String(r.page), donor); if (r.filing != null) this.cell(c[4], r.filing, donor); }
      let lastEx = null; for (const r of this.exhibits) lastEx = tr[r.ri];
      for (const a of v.added || []) {
        const base = lastEx || donor; const n = base.cloneNode(true); const c = kids(n, 'tc');
        [[1, a.id], [2, a.desc], [3, a.paper], [4, a.filing || ''], [5, String(a.page || '')]].forEach(([i, s]) => this.cell(c[i], s, donor));
        base.parentNode.insertBefore(n, base.nextSibling); lastEx = n;
      }
      if (v.together) {   // papers put in by hand: one page range for all the exhibits
        const ex = kids(tables[this.idx], 'tr').filter(x => /^P-?\d+/i.test((kids(x, 'tc')[1]?.textContent || '').trim()));
        ex.forEach((x, i) => { const c = kids(x, 'tc')[5]; let pr = kids(c, 'tcPr')[0]; if (!pr) { pr = d.createElementNS(W, 'w:tcPr'); c.insertBefore(pr, c.firstChild); } const at = n => kids(pr).find(z => n.includes(z.localName)) || null; const m = d.createElementNS(W, 'w:vMerge'); if (!i) m.setAttributeNS(W, 'w:val', 'restart'); pr.insertBefore(m, at(['tcBorders', 'shd', 'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark'])); if (!i) { let va = kids(pr, 'vAlign')[0]; if (!va) { va = d.createElementNS(W, 'w:vAlign'); pr.insertBefore(va, at(['hideMark'])); } va.setAttributeNS(W, 'w:val', 'center'); } this.cell(c, i ? '' : v.together, donor); });
      }
      const find = k => kids(tables[this.idx], 'tr').find(r => norm(kids(r, 'tc')[2]?.textContent || '').startsWith(k));
      if (v.swap) { const vk = find('VAKALATH') || find('VAKALAT'), ad = find('RESPONDENTADDRESS'); if (vk && ad && (vk.compareDocumentPosition(ad) & 4)) vk.parentNode.insertBefore(ad, vk); }
    }
    if (this.chr != null && v.chron) { const tr = kids(tables[this.chr], 'tr'); for (const r of v.chron) { const c = kids(tr[r.ri], 'tc'); if (r.page != null) this.cell(c[3], String(r.page), tr[r.ri]); if (r.para != null) this.cell(c[4], String(r.para), tr[r.ri]); } }
    if (forEngine) {   // Word only keeps the first lines with a long paragraph; the converter keeps the whole paragraph
      const L = P.map(p => ptext(p).trim().length);
      P.forEach((p, i) => { const pp = kids(p, 'pPr')[0]; const k = pp && kids(pp, 'keepNext')[0]; if (k && L[i] > 250 && L[i + 1] > 250) pp.removeChild(k); });
    }
    const z = await JSZip.loadAsync(this.src); if (this.fonts) await addFonts(z, this.fonts);
    let x = new XMLSerializer().serializeToString(d); if (!x.startsWith('<?xml')) x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + x;
    z.file('word/document.xml', x);
    const out = new JSZip(); const names = Object.keys(z.files).filter(n => !z.files[n].dir);
    names.sort((a, b) => (b === '[Content_Types].xml') - (a === '[Content_Types].xml'));
    for (const n of names) out.file(n, await z.file(n).async('uint8array'), { createFolders: false });
    return out.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }
  cell(tc, s, donorRow) {
    const ps = kids(tc, 'p'); const p = ps[0]; const ts = all(tc, 't');
    if (ts.length) { setText(ts[0], s); ts.slice(1).forEach(t => setText(t, '')); return; }
    const d = tc.ownerDocument; const r = d.createElementNS(W, 'w:r');
    const src = [...kids(donorRow, 'tc').flatMap(c => all(c, 'r'))].find(x => all(x, 't').some(t => t.textContent.trim())); const rp = src && kids(src, 'rPr')[0];
    if (rp) r.appendChild(rp.cloneNode(true));
    const t = d.createElementNS(W, 'w:t'); setText(t, s); r.appendChild(t); p.appendChild(r);
  }
}
const p2 = n => String(n).padStart(2, '0');
export const dmy = (d, sep = '-') => `${p2(d.getDate())}${sep}${p2(d.getMonth() + 1)}${sep}${d.getFullYear()}`;
export const isoDate = s => { const m = /^(\d{4})-(\d\d)-(\d\d)$/.exec(s || ''); return m ? new Date(+m[1], m[2] - 1, +m[3]) : null; };
const ord = n => n + (n % 100 >= 11 && n % 100 <= 13 ? 'th' : ['th', 'st', 'nd', 'rd'][n % 10] || 'th');
const MON = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];
export function render(b, F, o) {
  const d = F.kind === 'date' ? isoDate(o) : null;
  if (b.kind === 'sworn' && d) return `${ord(d.getDate())} of ${MON[d.getMonth()]}, ${d.getFullYear()}`;
  if (d) return dmy(d, b.sep || '-');
  return o;
}
async function addFonts(z, fonts) {   // puts Century Gothic inside the Word file, the same way Word's "Embed fonts" does
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  let ft = await z.file('word/fontTable.xml').async('string'); const ids = []; let emb = '';
  for (const [i, k] of ['Regular', 'Bold', 'Italic'].entries()) {
    if (!fonts[k]) continue; const g = crypto.randomUUID().toUpperCase(); const key = g.replace(/-/g, '').match(/../g).map(h => parseInt(h, 16)).reverse();
    const f = fonts[k].slice(); for (let j = 0; j < 32; j++) f[j] ^= key[j % 16];
    z.file(`word/fonts/cg${i}.odttf`, f); ids.push(`<Relationship Id="rIdCG${i}" Type="${R}/font" Target="fonts/cg${i}.odttf"/>`); emb += `<w:embed${k} r:id="rIdCG${i}" w:fontKey="{${g}}"/>`;
  }
  const block = `<w:font w:name="Century Gothic"><w:panose1 w:val="020B0502020202020204"/><w:charset w:val="00"/><w:family w:val="swiss"/><w:pitch w:val="variable"/>${emb}</w:font>`;
  ft = /<w:font w:name="Century Gothic"[\s\S]*?<\/w:font>/.test(ft) ? ft.replace(/<w:font w:name="Century Gothic"[\s\S]*?<\/w:font>/, block) : ft.replace('</w:fonts>', block + '</w:fonts>');
  if (!/xmlns:r=/.test(ft.slice(0, ft.indexOf('<w:font ')))) ft = ft.replace('<w:fonts ', `<w:fonts xmlns:r="${R}" `);
  z.file('word/fontTable.xml', ft);
  z.file('word/_rels/fontTable.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${ids.join('')}</Relationships>`);
  let c = await z.file('[Content_Types].xml').async('string'); if (!/odttf/.test(c)) c = c.replace(/(<Types[^>]*>)/, '$1<Default Extension="odttf" ContentType="application/vnd.openxmlformats-officedocument.obfuscatedFont"/>'); z.file('[Content_Types].xml', c);
  let s = await z.file('word/settings.xml').async('string');
  if (!/embedTrueTypeFonts/.test(s)) s = s.replace(/(<w:settings[^>]*>(?:<w:(?:writeProtection|view|zoom|removePersonalInformation|removeDateAndTime|doNotDisplayPageBoundaries|displayBackgroundShape|printPostScriptOverText|printFractionalCharacterWidth|printFormsData)\b[^>]*\/>)*)/, '$1<w:embedTrueTypeFonts/>');
  z.file('word/settings.xml', s);
}
