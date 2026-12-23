// Word -> PDF inside the browser (LibreOffice compiled to WebAssembly).
// Nothing is uploaded. The engine files are downloaded once and kept in the browser cache.
const V = 'engine-v1';
const FILES = {
  wasm: { parts: ['wasm-0.bin', 'wasm-1.bin', 'wasm-2.bin'], type: 'application/wasm' },
  data: { parts: ['data-0.bin', 'data-1.bin'], type: 'application/octet-stream' },
};
const TOTAL = 77065765;
const url = f => new URL(`../engine/${f}`, import.meta.url).href;
let ready = null, usual = 0;
const listeners = new Set();
let done = 0;
export const onEngineProgress = f => { listeners.add(f); return () => listeners.delete(f); };
const tell = s => listeners.forEach(f => f(s));

async function partResponse(f) {
  let cache = null;
  try { cache = await caches.open(V); const hit = await cache.match(url(f)); if (hit) return hit; } catch { cache = null; }
  const r = await fetch(url(f));
  if (!r.ok) throw new Error(`Could not download ${f} (${r.status})`);
  if (cache) { try { await cache.put(url(f), r.clone()); } catch { /* storage full: carry on without the cache */ } }
  return r;
}
async function assemble({ parts, type }) {
  let i = 0, rd = null;
  const joined = new ReadableStream({
    async pull(c) {
      for (;;) {
        if (!rd) {
          if (i >= parts.length) { c.close(); return; }
          rd = (await partResponse(parts[i++])).body.getReader();
        }
        const { done: d, value } = await rd.read();
        if (d) { rd = null; continue; }
        done += value.byteLength; tell({ phase: 'download', done, total: TOTAL });
        c.enqueue(value); return;
      }
    },
  });
  const out = joined.pipeThrough(new DecompressionStream('gzip'));
  return URL.createObjectURL(await new Response(out, { headers: { 'Content-Type': type } }).blob());
}
export function loadEngine() {
  if (!ready) {
    done = 0;
    ready = (async () => {
      if (!self.crossOriginIsolated) throw new Error('This page was opened without the headers the converter needs. Open the hosted site, not a copy of the file.');
      const [wasm, data] = await Promise.all([assemble(FILES.wasm), assemble(FILES.data)]);
      tell({ phase: 'ready' });
      return { wasm, data };
    })();
    ready.catch(e => { ready = null; tell({ phase: 'error', error: e }); });
  }
  return ready;
}

// The engine sometimes stalls while starting. If one has not finished after a few seconds, a second is started beside it
// and whichever finishes first is used, so neither a stall nor a slow computer holds up the work.
async function attempt(bytes, name, blobs, live) {
  const { WorkerBrowserConverter } = await import('../engine/browser.js');
  const made = [], Real = self.Worker; const me = { kill: () => made.forEach(w => { try { w.terminate(); } catch { /* gone */ } }) }; live.push(me);
  self.Worker = class extends Real { constructor(...a) { super(...a); made.push(this); } };
  let c, start;
  try { c = new WorkerBrowserConverter({ sofficeJs: url('soffice.js'), sofficeWasm: blobs.wasm, sofficeData: blobs.data, sofficeWorkerJs: url('soffice.worker.js'), browserWorkerJs: url('browser.worker.global.js'), verbose: false }); start = c.initialize(); } finally { self.Worker = Real; }
  await start; const r = await c.convert(bytes.slice(), { outputFormat: 'pdf' }, name); return new Uint8Array(r.data);
}
const PATIENCE = [6000, 8000, 12000, 20000, 30000, 45000, 60000];
export async function toPdf(bytes, name = 'writ.docx') {
  const blobs = await loadEngine(); const live = []; let fails = 0, last = null;
  try {
    return await new Promise((ok, no) => {
      let n = 0, t; const next = () => {
        clearTimeout(t); if (n >= PATIENCE.length) { no(new Error('The converter did not finish. Close other heavy tabs and press Build again.')); return; }
        while (live.length > 1) live.shift().kill();
        const wait = PATIENCE[n++]; t = setTimeout(next, wait);
        attempt(bytes, name, blobs, live).then(r => { clearTimeout(t); ok(r); }, e => { last = e; if (++fails > 2) { clearTimeout(t); no(new Error('This Word file could not be laid out. ' + (last?.message || ''))); } else next(); });
      };
      next();
    });
  } finally { live.forEach(x => x.kill()); }
}
