// Tracebook screen logic. All work happens in this page: no network calls except loading its own files.
import * as pdfjsLib from './vendor/pdf.min.mjs';
// The engine (reader, case logic, workbook writer) is bound late. The hosted build ships it encrypted, and it can only
// be opened with a valid access code (see checkAccess and loadEngine at the end of this file).
let extractPages, ocrToPage, textTilt, parseStatement, parseStatements, tieOut, parseMoney, applyPeriod, setType, buildCase, fmt, CATEGORIES, KIND, payeeOf, ledgerCSV, workbookSheets, buildXlsx;
const bindEngine = (m) => { ({ extractPages, ocrToPage, textTilt } = m.extract); ({ parseStatement, parseStatements, tieOut, parseMoney, applyPeriod, setType } = m.parse); ({ buildCase, fmt, CATEGORIES, KIND, payeeOf, ledgerCSV, workbookSheets } = m.case); ({ buildXlsx } = m.xlsx); };

export const VERSION = '0.1.0';
pdfjsLib.GlobalWorkerOptions.workerSrc = './vendor/pdf.worker.min.mjs';
const pdfWorker = new pdfjsLib.PDFWorker({ name: 'tracebook-pdf' }); // one worker for every document
// Full addresses: these files are fetched from inside the PDF worker, where a relative address would be resolved against the worker's own folder.
const ABS = (rel) => new URL(rel, document.baseURI).href;
const PDF_OPTS = { worker: pdfWorker, isEvalSupported: false, cMapUrl: ABS('./vendor/cmaps/'), cMapPacked: true, standardFontDataUrl: ABS('./vendor/standard_fonts/'), wasmUrl: ABS('./vendor/wasm/') };

// ---------- tiny DOM helper (text is always set as text, never as HTML) ----------
function h(tag, props, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props || {})) {
    if (v == null || v === false) continue;
    if (k === 'class') el.className = v; else if (k === 'text') el.textContent = v;
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (k in el && k !== 'list') el[k] = v; else el.setAttribute(k, v === true ? '' : v);
  }
  for (const kid of kids.flat()) if (kid != null && kid !== false) el.append(kid.nodeType ? kid : document.createTextNode(String(kid)));
  return el;
}
const $ = (id) => document.getElementById(id);
const money = (c, cls = '') => h('td', { class: `num ${c < 0 ? 'neg' : ''} ${cls}`, text: c == null ? '' : fmt(c) });
const MONTH = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const monthLabel = (ym) => `${MONTH[+ym.slice(5) - 1]} ${ym.slice(2, 4)}`;

// ---------- state ----------
const state = { caseName: '', sample: false, settings: { keyDate: '', largeCents: 100000, categoryOverrides: {} }, statements: [], nextId: 1 };
const files = new Map(); // statement id -> Uint8Array of the PDF
const ui = { failed: 0, fresh: false, tab: 'overview', stId: null, point: null, page: 1, hl: null, edit: null, imports: [], busy: false, ledger: { q: '', account: '', category: '', limit: 300 } };
const undo = [];
let analysis = null;

// ---------- storage (IndexedDB, this browser only) ----------
const idb = () => new Promise((res, rej) => { const r = indexedDB.open('tracebook', 1); r.onupgradeneeded = () => { r.result.createObjectStore('case'); r.result.createObjectStore('files'); }; r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
async function dbDo(store, mode, fn) { const db = await idb(); return new Promise((res, rej) => { const tx = db.transaction(store, mode); const out = fn(tx.objectStore(store)); tx.oncomplete = () => res(out?.result); tx.onerror = () => rej(tx.error); tx.onabort = () => rej(tx.error || new Error('storage write cancelled')); }); } // onabort: a write the browser cancels (disk full) fires no error event
let saveTimer = null; let storageOk = true; let storageWarned = false;
// Any failed storage step (opening the store, saving the case, saving a PDF) means the case will not survive closing the tab.
// The user is told once in a message, and the top bar keeps saying it.
function storageFailed() { storageOk = false; if (!storageWarned) { storageWarned = true; setTimeout(() => say('This browser is not saving the case. Use Export → Save case file before closing.', true), 0); } const m = document.getElementById('meta'); if (m && !m.textContent.includes('NOT SAVED')) m.textContent += (m.textContent ? ' · ' : '') + 'NOT SAVED in this browser'; }
function save() { clearTimeout(saveTimer); saveTimer = setTimeout(async () => { try { await dbDo('case', 'readwrite', (s) => s.put(JSON.parse(JSON.stringify(state)), 'current')); } catch { storageFailed(); } }, 250); }
async function load() {
  try {
    const saved = await dbDo('case', 'readonly', (s) => s.get('current'));
    if (saved?.statements) { Object.assign(state, saved); const keys = await dbDo('files', 'readonly', (s) => s.getAllKeys()); for (const k of keys) files.set(k, await dbDo('files', 'readonly', (s) => s.get(k))); }
  } catch { storageFailed(); }
}

let sayTimer = null;
function say(text, err = false) { if (text && !storageOk && !/not saving the case/i.test(text)) { text += ' This browser is not saving the case: use Export → Save case file before closing.'; err = true; } // a later message must not hide that warning
  const s = $('status'); s.textContent = text || ''; s.className = 'status' + (text ? ' on' : '') + (err ? ' err' : ''); clearTimeout(sayTimer); if (text && !err) sayTimer = setTimeout(() => s.classList.remove('on'), 6000); }

// ---------- reading statements ----------
const unb64 = (b64) => { const bin = atob(b64); const out = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i); return out; };
let ocrWorker = null;
async function getOcr() {
  if (ocrWorker) return ocrWorker;
  const mod = await import('./vendor/tess/tesseract.esm.min.js'); const createWorker = mod.createWorker || mod.default.createWorker;
  // The language data ships as base64 in JSON and is placed straight into the OCR library's own browser cache,
  // so the library never has to download a binary file (download-manager tools were seen to block those).
  const lang = await (await fetch('./vendor/tess/lang/eng.json')).json();
  const raw = new Uint8Array(await new Response(new Blob([unb64(lang.b64)]).stream().pipeThrough(new DecompressionStream('gzip'))).arrayBuffer());
  await new Promise((res, rej) => { const r = indexedDB.open('keyval-store'); r.onupgradeneeded = () => r.result.createObjectStore('keyval'); r.onerror = () => rej(r.error); r.onsuccess = () => { const tx = r.result.transaction('keyval', 'readwrite'); tx.objectStore('keyval').put(raw, './eng.traineddata'); tx.oncomplete = () => { r.result.close(); res(); }; tx.onerror = () => rej(tx.error); }; });
  const start = createWorker('eng', 1, { workerPath: new URL('./vendor/tess/worker.min.js', location.href).href, corePath: new URL('./vendor/tess/core/', location.href).href, langPath: new URL('./vendor/tess/lang/', location.href).href, workerBlobURL: false, gzip: true });
  ocrWorker = await Promise.race([start, new Promise((_, rej) => setTimeout(() => rej(new UserError('The scan reader did not start. Reload the page and try again. Text PDFs are not affected.')), 45000))]);
  await ocrWorker.setParameters({ tessedit_pageseg_mode: '11', preserve_interword_spaces: '1' });
  return ocrWorker;
}
async function renderPage(doc, n, targetWidth) {
  const page = await doc.getPage(n); const base = page.getViewport({ scale: 1 });
  const vp = page.getViewport({ scale: targetWidth / base.width });
  const canvas = h('canvas', { width: Math.round(vp.width), height: Math.round(vp.height) });
  await page.render({ canvasContext: canvas.getContext('2d'), viewport: vp, canvas }).promise;
  return canvas;
}
class UserError extends Error {}
const closeDoc = async (doc) => { try { await (doc.destroy ? doc.destroy() : doc.loadingTask?.destroy()); } catch { /* already closed */ } };
function friendly(e) {
  if (e instanceof UserError) return e.message;
  const m = String(e?.name || '') + ' ' + String(e?.message || e);
  if (/Password/i.test(m)) return 'This PDF is password-protected. Remove the password, then add it again.';
  if (/Invalid|Missing|empty|zero bytes|corrupt/i.test(m)) return 'This file could not be opened as a PDF. It may be damaged or not a PDF.';
  console.error(e); return 'This file could not be read. The technical reason is in the browser console.';
}
async function readOne(name, bytes, onStep) {
  const { doc, pages, needsOcr, scanLayer, picturePages, sidewaysPages } = await extractPages(pdfjsLib, bytes.slice(0), PDF_OPTS);
  // the three smoothed readings help black-and-white fax pages, whose letters are jagged when enlarged (measured 10/12/2026:
  // they tied out 3 fax test files that no plain reading could); they only run when every earlier reading failed
  const ATTEMPTS = [{ psm: '11', width: 2000 }, { psm: '6', width: 2600 }, { psm: '4', width: 2600 }, { psm: '11', width: 1600 }, { psm: '6', width: 2300 }, { psm: '6', width: 3000 }, { psm: '6', width: 2600, smooth: true }, { psm: '11', width: 2600, smooth: true }, { psm: '11', width: 2000, smooth: true }].slice(0, doc.numPages <= 6 ? 9 : 3); // the last three help low-resolution (fax-like) pages; long files get three attempts to keep the wait reasonable
  const score = (x) => (x.tie.status === 'balanced' ? 1e12 : 0) + x.rows.length * 1e6 + (x.opening !== null ? 2e5 : 0) + (x.closing !== null ? 2e5 : 0) - Math.min(1e5, Math.abs(x.tie.diff ?? 1e5) / 100) - x.tie.breaks.length * 1e3;
  const tilt = {}; const quarter = {}; const crooked = new Set(); const pl = (list) => `Page${list.length === 1 ? '' : 's'} ${list.join(', ')}`;
  // Reads one page as a picture. The tilt is first judged from the picture, then checked against the words actually
  // found: a border, a shadow or a ruled line can fool the first, not the second. If the words are still not level the
  // page is turned again and read again; a page that stays crooked is reported.
  const readPicture = async (worker, n, at, first) => {
    let canvas = quarterTurn(await renderPage(doc, n, at.width), quarter[n] || 0);
    if (first && tilt[n] === undefined) { const a = skewOf(canvas); tilt[n] = Math.abs(a) >= 0.3 ? a : 0; }
    if (tilt[n]) canvas = straighten(canvas, tilt[n]);
    if (at.smooth) canvas = soften(canvas);
    const run = async (cv) => { const { data } = await worker.recognize(cv, {}, { blocks: true }); const lines = (data.blocks || []).flatMap((b) => b.paragraphs.flatMap((q) => q.lines)); return { lines, words: lines.flatMap((l) => l.words) }; };
    let out = await run(canvas);
    // A sheet scanned on its side or upside down reads as almost nothing. Then the other three ways up are tried and
    // the one that gives real words is kept, for this page in every later reading.
    const realWords = (o) => o.words.filter((w) => w.confidence > 60 && /[A-Za-z]{3,}/.test(w.text || '')).length;
    if (first && quarter[n] === undefined) { quarter[n] = 0; let top = realWords(out);
      if (top < 12) for (const q of [1, 3, 2]) { const cv = quarterTurn(canvas, q); const o = await run(cv); const g = realWords(o); if (g >= 12 && g > top * 1.5) { top = g; quarter[n] = q; canvas = cv; out = o; } } }
    if (first) { const left = textTilt(out.lines, canvas.width); if (Math.abs(left) >= 0.3) { tilt[n] = Math.round(((tilt[n] || 0) + left) * 10) / 10; canvas = straighten(quarterTurn(await renderPage(doc, n, at.width), quarter[n] || 0), tilt[n]); out = await run(canvas); if (Math.abs(textTilt(out.lines, canvas.width)) >= 0.5) crooked.add(n); } }
    return { words: out.words, canvas };
  };
  let st; let mixedNote = '';
  let textParts = needsOcr ? null : parseStatements(pages);
  // Text that yields no transactions at all, in a file that holds pictures: the statement is in the pictures.
  const usePictures = needsOcr || (!!textParts && textParts.every((x) => !x.rows.length) && pages.some((q) => q.share > 0.3));
  // A file that mixes text pages with scanned pages (pictures with no text): the pictures are read too and put in their
  // place among the text pages, so a statement that sits on a scanned page is not passed over in silence.
  if (!usePictures && picturePages.length && !window.__tracebookForceOcr) {
    const worker = await getOcr(); await worker.setParameters({ tessedit_pageseg_mode: ATTEMPTS[0].psm, preserve_interword_spaces: '1' }); const merged = pages.slice();
    for (const n of picturePages) { onStep(`reading scanned page ${n} of ${doc.numPages}`); const { words, canvas } = await readPicture(worker, n, ATTEMPTS[0], true); merged[n - 1] = { ...ocrToPage(words, n, canvas.width, canvas.height, pages[n - 1].width / canvas.width), tilt: 0 }; }
    const mergedParts = parseStatements(merged, { ocr: true }); const good = (ps) => ps.every((x) => x.tie.status === 'balanced'); const rowsOf = (ps) => ps.reduce((a, x) => a + x.rows.length, 0);
    if (good(mergedParts) || (!good(textParts) && rowsOf(mergedParts) >= rowsOf(textParts))) { textParts = mergedParts; mixedNote = `${pl(picturePages)} of this PDF ${picturePages.length === 1 ? 'is a picture' : 'are pictures'} with no text. ${picturePages.length === 1 ? 'It was' : 'They were'} read with the scan reader, together with the text pages.`; }
    else mixedNote = `${pl(picturePages)} of this PDF ${picturePages.length === 1 ? 'is a picture' : 'are pictures'} with no text. The scan reader read ${picturePages.length === 1 ? 'it' : 'them'}, but the result could not be tied in with the text pages and is NOT included: check ${picturePages.length === 1 ? 'that page' : 'those pages'} against the file. ${picturePages.length === 1 ? 'It' : 'They'} may hold another statement.`;
  }
  // A scanned page often carries a text layer added by the scanner. If that text ties out it is used; if not, the page
  // image is read as well and the better of the two readings is kept.
  const textProven = !!textParts && textParts.every((x) => x.tie.status === 'balanced');
  const alsoImage = scanLayer && !textProven && !window.__tracebookNoImageFallback;
  if (usePictures || window.__tracebookForceOcr || alsoImage) { // the second condition is a test switch: read a text PDF through the scan reader
    // A scan is read several times with different settings. The tie-out is the judge: the first reading that ties out
    // wins; otherwise the reading with the most rows and the smallest gap is kept.
    const worker = await getOcr();
    let best = null, tries = 0;
    for (let k = 0; k < ATTEMPTS.length; k++) {
      const at = ATTEMPTS[k]; await worker.setParameters({ tessedit_pageseg_mode: at.psm, preserve_interword_spaces: '1' }); const ocrPages = [];
      for (let n = 1; n <= doc.numPages; n++) {
        onStep(`reading scanned page ${n} of ${doc.numPages}${k ? ` (reading ${k + 1} of ${ATTEMPTS.length}: the first did not tie out)` : ''}`);
        const { words, canvas } = await readPicture(worker, n, at, k === 0);
        ocrPages.push(ocrToPage(words, n, canvas.width, canvas.height));
      }
      const cand = parseStatement(ocrPages, { ocr: true }); cand.ocrAttempt = k + 1; cand.ocrPages = ocrPages; tries = k + 1;
      if (window.__tracebookForceOcr && (!best || score(cand) > score(best))) window.__tracebookLastOcr = ocrPages; // test aid only
      if (!best || score(cand) > score(best)) best = cand;
      if (best.tie.status === 'balanced' && best.rows.length) break;
    }
    const bestPages = best.ocrPages; delete best.ocrPages; st = best; st.ocrTries = tries;
    const turned = Object.fromEntries(Object.entries(tilt).filter(([, a]) => a)); const quarters = Object.fromEntries(Object.entries(quarter).filter(([, a]) => a));
    if (Object.keys(quarters).length) { st.quarter = quarters; st.warnings.push('Some pages were scanned on their side or upside down and were turned before reading.'); }
    if (Object.keys(turned).length) { st.tilt = turned; st.warnings.push('Some pages were scanned at an angle and were straightened before reading.'); }
    if (st.ocrAttempt > 1) st.warnings.push(`This scan was read ${st.ocrTries} times with different settings; the best reading is shown.`);
    if (alsoImage && !usePictures && !window.__tracebookForceOcr) { // scanner text layer against our own reading of the picture
      const textWhole = parseStatement(pages);
      if (score(textWhole) >= score(st)) { st = textParts.length > 1 ? textParts : textParts[0]; for (const x of [].concat(st)) x.warnings.push('This PDF is a scan with a text layer added by the scanner. That layer was used; the picture of the page was also read and did not give a better result.'); }
      else st.warnings.push('This PDF is a scan with a text layer added by the scanner. The picture of the page was read instead, because it gave a better result.');
    }
    if (!Array.isArray(st) && st.source === 'ocr' && st.tie.status !== 'balanced') { const parts = parseStatements(bestPages, { ocr: true }); if (parts.length > 1) { for (const x of parts) { x.tilt = st.tilt; x.quarter = st.quarter; x.ocrAttempt = st.ocrAttempt; } st = parts; } } // several accounts or statements in one scan
  } else st = textParts.length > 1 ? textParts : textParts[0];
  await closeDoc(doc);
  const all = [].concat(st);
  // a scanner's text layer that was crooked was levelled before reading: show the page the same way
  const layerTilt = Object.fromEntries(pages.filter((q) => q.tilt).map((q) => [q.pageNo, q.tilt])); const layerQuarter = Object.fromEntries(pages.filter((q) => q.quarter).map((q) => [q.pageNo, q.quarter]));
  for (const x of all) {
    if (x.source !== 'ocr' && Object.keys(layerTilt).length && !x.tilt) { x.tilt = layerTilt; x.warnings.push('The text in this scan was slightly crooked and was levelled before reading.'); }
    if (x.source !== 'ocr' && Object.keys(layerQuarter).length && !x.quarter) { x.quarter = layerQuarter; x.warnings.push('Some pages hold text on its side or upside down. They were turned before reading.'); }
    if (mixedNote) x.warnings.push(mixedNote);
    if (sidewaysPages.length) x.warnings.push(`${pl(sidewaysPages)} ${sidewaysPages.length === 1 ? 'holds' : 'hold'} text printed sideways on the sheet. That text was not read: check ${sidewaysPages.length === 1 ? 'that page' : 'those pages'}.`);
    if (crooked.size) x.warnings.push(`${pl([...crooked])} ${crooked.size === 1 ? 'is' : 'are'} too crooked to read reliably, even after straightening. Scan ${crooked.size === 1 ? 'it' : 'them'} again if rows look wrong.`);
    // With no running balance printed, arithmetic proves the total but not which amount sits on which line.
    if ((x.source === 'ocr' || x.tilt) && x.rows.length > 1 && !x.rows.some((r) => r.balance != null)) x.warnings.push('This scanned statement prints no running balance. The total is proven, but which amount belongs to which line is not: check a few rows against the page.');
  }
  if (Array.isArray(st)) { for (const x of st) { x.srcFile = name; x.file = `${name} · ${x.part.kind === 'statement' ? 'statement' : 'account'} ${x.part.n} of ${x.part.of}`; } return st; }
  // A month with no activity is still a statement: period found, opening equals closing.
  if (!st.rows.length && !(st.tie.status === 'balanced' && st.period)) throw new UserError('No transactions were found. Is this a bank or card statement?');
  st.file = name; return [st];
}
const waiting = []; let caseToken = 0; // files chosen while an earlier batch is still being read; the token changes when the case is closed or replaced
async function importFiles(list, isSample = false) {
  if (ui.busy) { const more = [...list]; if (more.length) { waiting.push(...more); say(`${waiting.length} more file${waiting.length === 1 ? '' : 's'} will be read when the current ones are done.`); } return; }
  if (pilot.locked) return;
  if (pilot.expired) { say(`Your pilot access ended on ${pilot.expires}. The case on screen can still be viewed and exported.${pilot.contact ? ' To continue, write to ' + pilot.contact + '.' : ''}`, true); return; }
  ui.busy = true; const batch = caseToken;
  const items = [...list].map((f) => ({ name: f.name, file: f, status: 'waiting' })); ui.imports = items; render();
  let added = 0, relinked = 0, filesAdded = 0;
  for (const it of items) {
    if (batch !== caseToken) break; // the case was closed or replaced while reading: the rest of the batch is dropped
    try {
      if (!/\.pdf$/i.test(it.name) && it.file.type !== 'application/pdf') throw new UserError('Not a PDF. Only PDF statements can be read.');
      const knownAll = state.statements.filter((s) => s.file === it.name || s.srcFile === it.name); const known = knownAll[0];
      if (known && knownAll.some((k) => !files.has(k.id))) { // case opened from a case file: link the PDF back to its rows
        const b = new Uint8Array(await it.file.arrayBuffer()); for (const k of knownAll) { files.set(k.id, b); try { await dbDo('files', 'readwrite', (s) => s.put(b, k.id)); } catch { storageFailed(); } }
        it.status = 'done'; it.tie = known.tie.status; relinked += knownAll.length; renderImports(); continue;
      }
      if (known) throw new UserError('A file with this name is already in the case. It was skipped.');
      it.status = 'reading'; renderImports();
      const bytes = new Uint8Array(await it.file.arrayBuffer());
      if (!bytes.length) throw new UserError('The file is empty.');
      const sts = await readOne(it.name, bytes, (s) => { it.status = s; renderImports(); });
      if (batch !== caseToken) break;
      for (const st of sts) { st.id = 's' + state.nextId++; state.statements.push(st); files.set(st.id, bytes);
        try { await dbDo('files', 'readwrite', (s) => s.put(bytes, st.id)); } catch { storageFailed(); } }
      const worst = ['unbalanced', 'unproven', 'balanced'].find((k) => sts.some((st) => st.tie.status === k));
      it.status = 'done'; it.tie = sts.length === 1 && !sts[0].rows.length ? 'empty' : worst; it.parts = sts.length; added += sts.length; filesAdded++;
    } catch (e) { it.status = 'failed'; it.error = friendly(e); if (!(e instanceof UserError && /already in the case/.test(e.message))) ui.failed++; }
    renderImports(); await new Promise((r) => setTimeout(r));
  }
  ui.busy = false;
  if (batch !== caseToken) { waiting.length = 0; ui.imports = []; render(); return; } // nothing from the old batch goes into the new case
  if (added && isSample && !state.caseName) { state.caseName = 'Avery v. Avery'; state.sample = true; state.settings.keyDate = '2026-04-01'; }
  if (added && !isSample && state.sample && state.statements.length === added) state.sample = false;
  if (items.every((i) => i.status === 'done')) ui.imports = [];
  if (added) { ui.fresh = true; ui.tab = 'overview'; }
  const drain = () => { if (waiting.length) { const next = waiting.splice(0); setTimeout(() => importFiles(next), 0); } };
  recompute(); if (relinked && !added) { say(`Page images restored for ${relinked} statement${relinked === 1 ? '' : 's'}. Rows and your changes were kept.`); drain(); return; }
  say(added ? `${added} statement${added === 1 ? '' : 's'} added.${items.length - filesAdded ? ` ${items.length - filesAdded} file${items.length - filesAdded === 1 ? '' : 's'} could not be added, see the list.` : ''}` : 'No statement was added. See the list for the reason.', !added);
  drain();
}
async function loadSample() {
  try {
    say('Loading the synthetic sample case…');
    const man = await (await fetch('./demo/sample.json')).json();
    const list = man.files.map((f) => new File([unb64(f.b64)], f.name, { type: 'application/pdf' }));
    await importFiles(list, true);
  } catch (e) { say('The sample case could not be loaded: ' + e.message, true); }
}

function recompute() { analysis = state.statements.length ? buildCase(state.statements, { ...state.settings, keyDate: state.settings.keyDate || null }) : null; if (ui.stId && !state.statements.some((s) => s.id === ui.stId)) ui.stId = null; save(); render(); }
const stById = (id) => state.statements.find((s) => s.id === id);

// ---------- icons (drawn here, no icon font or outside file) ----------
const ICONS = {
  overview: 'M4 4h7v7H4zM13 4h7v7h-7zM4 13h7v7H4zM13 13h7v7h-7z', statement: 'M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8zM14 3v5h5M9 14l2 2 4-4',
  ledger: 'M4 6h16M4 12h16M4 18h16', transfers: 'M7 7h13l-3-3M17 17H4l3 3', spending: 'M5 20V10M12 20V4M19 20v-7', deposits: 'M12 4v11M7 11l5 5 5-5M5 20h14',
  review: 'M5 21V4h11l-1.5 4L16 12H5', points: 'M12 9v4M12 17h.01M10.3 4.3 2.6 18a2 2 0 0 0 1.7 3h15.4a2 2 0 0 0 1.7-3L13.7 4.3a2 2 0 0 0-3.4 0z',
  lock: 'M6 11h12v9H6zM8 11V8a4 4 0 0 1 8 0v3', upload: 'M12 16V5M7 9l5-5 5 5M5 20h14', check: 'M5 12l4.5 4.5L19 7', x: 'M6 6l12 12M18 6L6 18',
  bank: 'M3 10l9-6 9 6M5 10v8M9.5 10v8M14.5 10v8M19 10v8M3 20h18', calendar: 'M5 6h14v14H5zM5 10h14M9 3v4M15 3v4', link: 'M9 15l6-6M10 6l1-1a4 4 0 0 1 6 6l-1 1M14 18l-1 1a4 4 0 0 1-6-6l1-1', back: 'M15 5l-7 7 7 7',
};
function ico(name, cls = '') {
  const NS = 'http://www.w3.org/2000/svg'; const svg = document.createElementNS(NS, 'svg');
  svg.setAttribute('viewBox', '0 0 24 24'); svg.setAttribute('class', 'ico ' + cls); svg.setAttribute('aria-hidden', 'true'); svg.setAttribute('focusable', 'false');
  const p = document.createElementNS(NS, 'path'); p.setAttribute('d', ICONS[name] || ''); svg.append(p); return svg;
}

// ---------- render ----------
const TABS = [['overview', 'Overview'], ['statement', 'Statement proof'], ['ledger', 'Ledger'], ['transfers', 'Transfers'], ['spending', 'Spending'], ['deposits', 'Deposits'], ['review', 'Review list'], ['points', 'Open point']];
const SUB = { overview: 'What was produced, whether it adds up, and what is missing.', statement: 'The statement page beside the rows read from it.', ledger: 'Every row from every statement, with its source.', transfers: 'Money moved between accounts, and to accounts that were never produced.', spending: 'Money out by category and month.', deposits: 'Money in by payer and month.', review: 'Rows a reviewer usually wants to see first.', points: 'The evidence behind one open point.' };
let lastView = null;
// toTitle: after a click or Enter on the menu the focus moves to the view's title, so a screen reader announces the view
// and the next Tab goes into it (tested with NVDA, 10/12/2026). Arrow keys keep the focus in the menu, as a tab list should.
function go(tab, toTitle = false) { ui.tab = tab; render(); const t = toTitle && document.querySelector('#main .pagehead h1'); if (t) t.focus({ preventScroll: true }); else $('tab-' + tab)?.focus(); window.scrollTo(0, 0); }
function render() {
  $('caseName').value = state.caseName; $('keyDate').value = state.settings.keyDate || ''; $('sampleTag').hidden = !state.sample;
  const has = !!analysis;
  $('btnExport').disabled = !has; $('keyDate').disabled = !has; $('btnAdd').disabled = pilot.expired;
  $('pilotNote').textContent = !pilot.on ? '' : pilot.licence ? (pilot.expires ? `Licence valid until ${pilot.expires}.` : 'Licence active.') : pilot.expired ? `Pilot access ended on ${pilot.expires}.` : `Pilot access until ${pilot.expires}.`;
  $('meta').textContent = has ? `${analysis.accounts.length} account${analysis.accounts.length === 1 ? '' : 's'} · ${analysis.counts.statements} statement file${analysis.counts.statements === 1 ? '' : 's'} · ${analysis.totals.rows.toLocaleString('en-US')} rows` : '';
  if (!storageOk) $('meta').textContent += ($('meta').textContent ? ' · ' : '') + 'NOT SAVED in this browser';
  $('shell').classList.toggle('empty', !has);
  renderNav(has);
  const view = has ? workView() : startView();
  const key = has ? ui.tab + (ui.tab === 'points' ? ui.point : '') : 'start';
  if (key !== lastView || ui.fresh) view.classList.add('enter'); // animate only when the view changes, not on every edit
  lastView = key;
  $('main').replaceChildren(view);
  // every table gets a name a screen reader can announce: its caption, or the heading above it
  for (const t of $('main').querySelectorAll('table')) { if (t.caption || t.getAttribute('aria-label')) continue; let name = ''; for (let e = t; e && e !== $('main') && !name; e = e.parentElement) for (let p = e.previousElementSibling; p && !name; p = p.previousElementSibling) { const hd = /^H[1-4]$/.test(p.tagName) ? p : p.querySelector?.('h1,h2,h3,h4'); if (hd) name = hd.textContent.trim(); } t.setAttribute('aria-label', name || $('main').querySelector('h1')?.textContent.trim() || 'Table'); }
  if (has && ui.tab === 'overview' && ui.fresh) countUp();
  ui.fresh = false;
}
function renderNav(has) {
  const pts = has ? pointList() : [];
  const counts = has ? { statement: analysis.counts.statements, ledger: analysis.ledger.length, transfers: analysis.pairs.length, review: analysis.ledger.filter(isReview).length, overview: pts.length || null } : {};
  const order = TABS.map((t) => t[0]).filter((x) => x !== 'points' || (has && ui.tab === 'points'));
  $('nav').replaceChildren(...TABS.filter(([k]) => order.includes(k)).map(([k, label]) => h('button', { role: 'tab', id: 'tab-' + k, class: 'navitem' + (k === 'overview' && pts.length ? ' alert' : ''), 'aria-selected': String(has && ui.tab === k), 'aria-controls': 'panel', tabIndex: has && ui.tab === k ? 0 : -1, disabled: !has,
    onclick: () => go(k, true), onkeydown: (e) => { if (!['ArrowDown', 'ArrowUp', 'ArrowRight', 'ArrowLeft'].includes(e.key)) return; e.preventDefault(); const n = order[(order.indexOf(k) + (e.key === 'ArrowDown' || e.key === 'ArrowRight' ? 1 : order.length - 1)) % order.length]; go(n); } },
    ico(k), h('span', { class: 'navlabel', text: label }), counts[k] != null && h('span', { class: 'navcount', text: counts[k].toLocaleString('en-US') }))));
}
function importList() {
  if (!ui.imports.length) return null;
  const total = ui.imports.length, done = ui.imports.filter((i) => i.status === 'done' || i.status === 'failed').length;
  const bar = h('div', { class: 'progress', role: 'progressbar', 'aria-valuemin': 0, 'aria-valuemax': total, 'aria-valuenow': done, 'aria-label': 'Statements read' }, h('i', {})); bar.firstChild.style.width = `${Math.round((done / total) * 100)}%`;
  return h('div', { class: 'imports', id: 'imports' }, h('div', { class: 'importhead' }, h('strong', { text: ui.busy ? 'Reading statements on this computer' : 'Finished reading' }), h('span', { class: 'mute', text: `${done} of ${total}` }), h('span', { class: 'grow' }), !ui.busy && h('button', { class: 'small', text: 'Hide this list', onclick: () => { ui.imports = []; render(); } })), bar,
    h('ul', { 'aria-label': 'Files being added' }, ui.imports.map((i) => h('li', { class: i.status === 'failed' ? 'bad' : i.status === 'done' ? 'done' : i.status === 'waiting' ? 'wait' : 'run' }, h('span', { class: 'st', 'aria-hidden': 'true' }, i.status === 'done' ? ico('check') : i.status === 'failed' ? ico('x') : h('span', { class: i.status === 'waiting' ? 'dotwait' : 'spin' })),
      h('span', { class: 'fn', text: i.name }), h('span', { class: 'msg', text: `${i.status === 'done' ? '✓' : i.status === 'failed' ? '✕' : '…'} ${i.name}: ${i.status === 'failed' ? i.error : i.status === 'done' ? (i.parts > 1 ? `${i.parts} statements found, ` : '') + (i.tie === 'balanced' ? 'read, ties out' : i.tie === 'empty' ? 'read, no activity in the period' : 'read, needs a look') : i.status}`.split(': ').slice(1).join(': ') })))));
}
function renderImports() { const old = $('imports'); const neu = importList(); if (old && neu) old.replaceWith(neu); else render(); }

function startView() {
  const drop = h('div', { class: 'drop', id: 'drop' }, h('div', { class: 'dropicon' }, ico('upload')), h('h2', { text: 'Drop the statement PDFs here' }), h('p', { class: 'mute', text: 'Bank and credit card statements, text or scanned. Select as many files as you like.' }),
    h('p', { class: 'dropbtns' }, h('button', { class: 'primary', text: 'Choose files', onclick: () => $('filePick').click() }), ' ', h('button', { text: 'Open the sample case (synthetic)', id: 'btnSample', onclick: loadSample, disabled: ui.busy || pilot.expired })));
  wireDrop(drop);
  const feat = (icon, title, text) => h('div', { class: 'feat' }, h('div', { class: 'featicon' }, ico(icon)), h('h3', { text: title }), h('p', { class: 'mute', text }));
  return h('div', { class: 'view start' }, h('div', { class: 'eyebrow', text: 'Financial discovery workbench' }), h('h1', {}, 'From a stack of statements to a ledger ', h('span', { class: 'glow', text: 'you can prove.' })),
    h('p', { class: 'lead', text: 'Tracebook reads every statement in a case, checks each one against its own printed balances, and shows what is missing before the other side does.' }),
    importList(), drop,
    h('div', { class: 'three' },
      feat('statement', 'Every statement is tied out', 'Opening balance plus the rows must equal the printed closing balance, to the cent. If not, you see which rows to check.'),
      feat('points', 'Gaps are on the first screen', 'Missing months, duplicate files, and transfers to account numbers that nobody produced.'),
      feat('link', 'Every row cites its page', 'The Excel workbook carries file and page on each row, with spending and deposit schedules by month.')),
    h('p', { class: 'mute privacyline' }, ico('lock'), ' Nothing is uploaded. The files are read by this page, on this computer. The quick start shows how to check that yourself.'));
}
function wireDrop(el) {
  el.addEventListener('dragover', (e) => { e.preventDefault(); el.classList.add('over'); });
  el.addEventListener('dragleave', () => el.classList.remove('over'));
  el.addEventListener('drop', async (e) => {
    e.preventDefault(); e.stopPropagation(); el.classList.remove('over'); document.body.classList.remove('over');
    // entries must be taken before the first await; they let a dropped folder be walked (not covered by an automated test)
    const entries = [...(e.dataTransfer?.items || [])].map((i) => i.webkitGetAsEntry?.()).filter(Boolean); const plain = [...(e.dataTransfer?.files || [])];
    if (!entries.some((x) => x.isDirectory)) { if (plain.length) importFiles(plain); return; }
    const out = []; const walk = async (en) => { if (en.isFile) out.push(await new Promise((res, rej) => en.file(res, rej))); else if (en.isDirectory) { const rd = en.createReader(); for (;;) { const batch = await new Promise((res, rej) => rd.readEntries(res, rej)); if (!batch.length) break; for (const x of batch) await walk(x); } } };
    try { for (const en of entries) await walk(en); } catch { say('The folder could not be read. Select the PDF files inside it and drop those.', true); return; }
    const pdfs = out.filter((f) => /\.pdf$/i.test(f.name)); if (pdfs.length) importFiles(pdfs); else say('No PDF was found in that folder.', true);
  });
}

const CELL_TEXT = { balanced: '✓', unbalanced: 'check', unproven: 'not proven', missing: 'missing', outside: '–' };
const CELL_LABEL = { balanced: 'ties out', unbalanced: 'does not tie out', unproven: 'not proven: a printed balance was not found', missing: 'no statement in the case', outside: 'before the first or after the last statement produced' };
function mapView() {
  const cov = analysis.coverage; let n = 0;
  const head = h('tr', {}, h('th', {}), cov.months.map((m) => h('th', { scope: 'col', text: monthLabel(m) })));
  const rows = cov.rows.map((r) => h('tr', {}, h('td', { class: 'acct' }, h('span', { class: 'accticon' }, ico(r.type === 'card' ? 'ledger' : 'bank')), h('span', {}, r.label, h('small', { text: r.type === 'card' ? 'credit card' : 'bank account' }))),
    r.cells.map((c) => { const st = c.stId && stById(c.stId); const extra = st ? (st.source === 'ocr' ? ' scan' : '') + (c.dup ? ' ×2' : '') + (st.rows.some((x) => x.manual) ? ' ✎' : '') : '';
      const b = h('button', { class: `cell ${c.status}${c.stId && c.stId === ui.stId ? ' sel' : ''}`, disabled: c.status === 'outside', 'aria-label': `${r.label}, ${monthLabel(c.month)}: ${CELL_LABEL[c.status]}${st?.source === 'ocr' ? ', read from a scan' : ''}`, title: c.file || CELL_LABEL[c.status], text: CELL_TEXT[c.status] + extra,
        onclick: () => { if (c.stId) openStatement(c.stId); else if (c.status === 'missing') { ui.tab = 'points'; ui.point = `gap:${r.account}`; render(); window.scrollTo(0, 0); } } });
      b.style.setProperty('--i', String(n++)); return h('td', {}, b); })));
  return h('section', { class: 'card mapcard', 'aria-labelledby': 'mapH' }, h('div', { class: 'cardhead' }, h('div', {}, h('h2', { id: 'mapH', text: 'What was produced, and does it add up' }), h('p', { class: 'mute', text: 'One square per account per month. Select a square to see the statement page beside its rows.' }))),
    h('div', { class: 'mapwrap' }, h('table', { class: 'map' }, h('thead', {}, head), h('tbody', {}, rows))),
    h('div', { class: 'legend' }, h('span', {}, h('span', { class: 'pill ok', text: '✓' }), ' ties out to the cent'), h('span', {}, h('span', { class: 'pill bad', text: 'check' }), ' rows do not add up'), h('span', {}, h('span', { class: 'pill warn', text: 'not proven' }), ' a printed balance is missing'), h('span', {}, h('span', { class: 'pill bad', text: 'missing' }), ' no statement'), h('span', { text: 'scan = read by OCR · ×2 = duplicate file · ✎ = rows changed by hand' })));
}
function pointList() {
  const pts = [];
  for (const i of analysis.issues) {
    const k = i.kind;
    if (k === 'gap') pts.push({ id: `gap:${i.account}`, w: 90, tone: 'bad', k: 'Missing statement', text: i.text });
    else if (k === 'unbalanced') pts.push({ id: `st:${i.file}`, w: 100, tone: 'bad', k: 'Does not tie out', text: i.text, file: i.file });
    else if (k === 'unproven' || k === 'no-period') pts.push({ id: `st:${i.file}`, w: 80, tone: 'warn', k: 'Not proven', text: i.text, file: i.file });
    else if (k === 'continuity') pts.push({ id: `st:${i.file}`, w: 85, tone: 'bad', k: 'Balance does not carry forward', text: i.text, file: i.file });
    else if (k === 'conflict') pts.push({ id: `st:${i.file}`, w: 88, tone: 'bad', k: 'Same period, different figures', text: i.text, file: i.file });
    else if (k === 'no-account') pts.push({ id: `acct:${i.file}`, w: 60, tone: 'warn', k: 'Account number not read', text: i.text, file: i.file });
    else if (k === 'currency') pts.push({ id: 'currency', w: 95, tone: 'bad', k: 'More than one currency', text: i.text });
    else if (k === 'duplicate' || k === 'overlap') pts.push({ id: `st:${i.file}`, w: 20, tone: 'info', k: k === 'duplicate' ? 'Duplicate file' : 'Overlapping statements', text: i.text, file: i.file });
  }
  for (const L of analysis.leads) pts.push({ id: `lead:${L.last4}`, w: 70 + Math.min(19, (L.out + L.in) / 1e6), tone: 'bad', k: `Account not in the case: …${L.last4}`, text: `${L.out ? fmt(L.out) + ' sent to it' : ''}${L.out && L.in ? ', ' : ''}${L.in ? fmt(L.in) + ' received from it' : ''} in ${L.rows.length} transfer${L.rows.length === 1 ? '' : 's'}.`, rows: L.rows });
  if (analysis.unpaired && analysis.unpaired.length) pts.push({ id: 'unpaired', w: 65, tone: 'warn', k: `Transfers with no partner in the case (${analysis.unpaired.length})`, text: 'These rows read like transfers but name no account and match no row in another produced account. They are counted as money in or out.', rows: analysis.unpaired });
  if (analysis.oneSided.length) pts.push({ id: 'onesided', w: 40, tone: 'warn', k: `One-sided transfers (${analysis.oneSided.length})`, text: 'The other side should be in a produced account but was not found. Often it falls in a missing statement.', rows: analysis.oneSided.map((o) => o.row) });
  return pts.sort((a, b) => b.w - a.w);
}
function pointsView(pts) {
  const open = (p) => { if (p.file && !p.rows) { const st = state.statements.find((s) => s.file === p.file); if (st) return openStatement(st.id); } ui.tab = 'points'; ui.point = p.id; render(); window.scrollTo(0, 0); };
  return h('aside', { class: 'card pointscard', 'aria-labelledby': 'ptH' }, h('div', { class: 'cardhead' }, h('h2', { id: 'ptH', text: `Open points (${pts.length})` }), h('span', { class: 'mute small', text: 'most serious first' })),
    pts.length ? h('ol', { class: 'points' }, pts.map((p) => h('li', { class: p.tone + (ui.tab === 'points' && ui.point === p.id ? ' on' : '') }, h('button', { class: 'link k', text: p.k, onclick: () => open(p) }), h('span', { text: p.text }))))
      : h('p', { class: 'allclear' }, ico('check'), ' Nothing open. Every statement ties out and no gap was found.'),
    h('p', { class: 'mute small', text: `${analysis.counts.balanced} of ${analysis.counts.statements - analysis.counts.duplicates} counted statements tie out to the cent.${state.statements.some((s) => s.source === 'ocr') ? ` ${state.statements.filter((s) => s.source === 'ocr').length} were read from scans.` : ''}` }));
}
// money in and out by month, drawn from the same schedules as the Spending and Deposits views
function flowChart() {
  const M = analysis.months; const sum = (list, m) => list.reduce((a, e) => a + (e.byMonth[m] || 0), 0);
  const data = M.map((m) => ({ m, inc: Math.max(0, sum(analysis.deposits, m)), out: Math.max(0, sum(analysis.spending, m)), gap: !!analysis.incompleteMonths[m] }));
  const max = Math.max(1, ...data.map((d) => Math.max(d.inc, d.out)));
  const bar = (cls, v, label) => { const b = h('div', { class: 'bar ' + cls, title: `${label}: ${fmt(v)}` }); b.style.setProperty('--h', `${Math.max(1.5, (v / max) * 100)}%`); return b; };
  return h('section', { class: 'card', 'aria-labelledby': 'flowH' }, h('div', { class: 'cardhead' }, h('div', {}, h('h2', { id: 'flowH', text: 'Money in and out by month' }), h('p', { class: 'mute', text: 'Transfers between accounts in the case are left out.' })), h('div', { class: 'chartkey' }, h('span', {}, h('i', { class: 'k in' }), 'in'), h('span', {}, h('i', { class: 'k out' }), 'out'))),
    h('div', { class: 'chart', role: 'img', 'aria-label': 'Bar chart of money in and money out for each month. ' + data.map((d) => `${monthLabel(d.m)}: in ${fmt(d.inc)}, out ${fmt(d.out)}${d.gap ? ', incomplete' : ''}`).join('. ') },
      data.map((d) => h('div', { class: 'col' + (d.gap ? ' gap' : '') }, h('div', { class: 'bars' }, bar('in', d.inc, 'In'), bar('out', d.out, 'Out')), h('div', { class: 'cl', text: monthLabel(d.m) + (d.gap ? ' *' : '') })))),
    Object.keys(analysis.incompleteMonths).length ? h('p', { class: 'incomplete small', text: '* a statement is missing for that month, so its figures are understated.' }) : null);
}
function watchCard() {
  const list = analysis.spending.filter((e) => e.watch && e.total > 0); const max = Math.max(1, ...list.map((e) => e.total));
  return h('section', { class: 'card', 'aria-labelledby': 'watchH' }, h('div', { class: 'cardhead' }, h('div', {}, h('h2', { id: 'watchH', text: 'Spending to look at first' }), h('p', { class: 'mute', text: 'Cash, person-to-person, gambling, investments, luxury.' }))),
    list.length ? h('ul', { class: 'hbars' }, list.map((e) => { const f = h('i', {}); f.style.setProperty('--w', `${Math.max(2, (e.total / max) * 100)}%`); return h('li', {}, h('button', { class: 'link', text: e.key, onclick: () => { ui.ledger = { q: '', account: '', category: e.key, limit: 300 }; go('ledger'); } }), h('span', { class: 'num', text: fmt(e.total) }), h('span', { class: 'track' }, f)); }))
      : h('p', { class: 'mute', text: 'None of these categories appear in the case.' }));
}
function countUp() {
  for (const el of document.querySelectorAll('.kpi .v [data-to]')) {
    const to = +el.dataset.to; if (!to || matchMedia('(prefers-reduced-motion: reduce)').matches) continue;
    const t0 = performance.now(); const step = (t) => { const k = Math.min(1, (t - t0) / 700); el.textContent = Math.round(to * (1 - Math.pow(1 - k, 3))).toLocaleString('en-US'); if (k < 1 && el.isConnected) requestAnimationFrame(step); }; el.textContent = '0'; requestAnimationFrame(step);
  }
}
function overviewView(pts) {
  const c = analysis.counts; const counted = c.statements - c.duplicates; const scans = state.statements.filter((s) => s.source === 'ocr').length;
  const kpi = (tone, icon, label, value, of, sub) => h('div', { class: 'kpi ' + tone }, h('div', { class: 'kpitop' }, h('span', { class: 'l', text: label }), h('span', { class: 'kpiicon' }, ico(icon))), h('div', { class: 'v' }, h('span', { 'data-to': String(value), text: value.toLocaleString('en-US') }), of != null && h('small', { text: ' / ' + of })), h('div', { class: 's', text: sub }));
  return h('div', {}, h('div', { class: 'kpis', role: 'group', 'aria-label': 'Key figures' },
    kpi(c.balanced === counted ? 'ok' : 'bad', 'statement', 'Statements proven', c.balanced, counted, c.balanced === counted ? 'every one ties out to the cent' : `${counted - c.balanced} need a look`),
    kpi(c.missingMonths ? 'bad' : 'ok', 'calendar', 'Missing months', c.missingMonths, null, c.missingMonths ? 'statements that were not produced' : 'no gap inside any account'),
    kpi(analysis.leads.length ? 'bad' : 'ok', 'points', 'Accounts not in the case', analysis.leads.length, null, analysis.leads.length ? `${fmt(analysis.leads.reduce((a, L) => a + L.out + L.in, 0))} moved to or from them` : 'no transfer names an unknown account'),
    kpi('', 'transfers', 'Transfers paired', analysis.pairs.length, null, `${analysis.totals.rows.toLocaleString('en-US')} ledger rows${scans ? ` · ${scans} read from scans` : ''}`)),
    h('div', { class: 'work' }, mapView(), pointsView(pts)), h('div', { class: 'work' }, flowChart(), watchCard()));
}
function workView() {
  const pts = pointList();
  if (ui.tab === 'points' && !pts.some((p) => p.id === ui.point)) ui.tab = 'overview';
  if (!state.statements.length) return startView();
  if (!ui.stId) ui.stId = (state.statements.find((s) => s.tie.status !== 'balanced' && !s.duplicateOf) || state.statements[0]).id;
  const body = { overview: () => overviewView(pts), statement: statementPanel, ledger: ledgerPanel, transfers: transfersPanel, spending: () => schedulePanel('spending'), deposits: () => schedulePanel('deposits'), review: reviewPanel, points: () => pointPanel(pts.find((p) => p.id === ui.point)) }[ui.tab]();
  const title = TABS.find((t) => t[0] === ui.tab)[1];
  const head = h('div', { class: 'pagehead' }, h('div', {}, ui.tab === 'points' && h('button', { class: 'link backlink', onclick: () => go('overview') }, ico('back'), ' Overview'), h('h1', { tabindex: '-1', text: title }), h('p', { class: 'mute', text: SUB[ui.tab] })),
    ui.tab === 'statement' && h('label', { class: 'pick' }, h('span', { class: 'mute', text: 'Statement ' }), h('select', { 'aria-label': 'Choose a statement', onchange: (e) => openStatement(e.target.value) }, state.statements.map((s) => h('option', { value: s.id, text: `${s.file}${s.tie.status === 'balanced' ? '' : '  (needs a look)'}`, selected: s.id === ui.stId })))));
  return h('div', { class: 'view' }, importList(), head, ui.tab === 'overview' ? h('div', { id: 'panel', role: 'tabpanel', 'aria-labelledby': 'tab-overview' }, body) : h('div', { class: 'panel card', id: 'panel', role: 'tabpanel', 'aria-labelledby': 'tab-' + ui.tab }, body));
}
function openStatement(id) { ui.stId = id; ui.tab = 'statement'; ui.page = 1; ui.hl = null; ui.edit = null; render(); window.scrollTo(0, 0); }

// ---------- statement proof ----------
const srcCell = (r) => h('td', { class: 'src' }, h('button', { class: 'link', text: `${r.file}, p. ${r.page}`, title: 'Show this row on its page', onclick: () => { const st = stById(r.stId); if (!st) return; ui.stId = st.id; ui.tab = 'statement'; ui.page = r.page; ui.hl = r.n; ui.edit = null; render(); window.scrollTo(0, 0); } }));
function snapshot(st) { undo.push({ id: st.id, json: JSON.stringify(st) }); if (undo.length > 60) undo.shift(); }
function changed(st) { st.rows.forEach((r, k) => { r.n = k + 1; }); st.tie = tieOut(st); recompute(); }
function statementPanel() {
  const st = stById(ui.stId); if (!st) return h('p', { text: 'Select a square in the map.' });
  const tie = st.tie; const sus = new Map(tie.suspects.map((s) => [s.n, s.why]));
  const canUndo = undo.some((u) => u.id === st.id);
  const eq = tie.status === 'unproven' ? tie.reason + (tie.chain ? '' : ' Type it in below to prove this statement.') : `Opening ${fmt(st.opening)} + ${st.rows.length} rows (${fmt(tie.sum)}) = ${fmt(tie.computed)}. Printed closing ${fmt(st.closing)}.${tie.diff ? ` Off by ${fmt(tie.diff)}.` : ''}`;
  const hint = tie.status === 'unbalanced' ? (tie.suspects.length ? 'Rows to check first are marked below. ' + tie.suspects.slice(0, 4).map((s) => `Row ${s.n}: ${s.why === 'sign' ? 'flipping its sign would close the gap' : s.why === 'extra' ? 'removing it would close the gap' : 'its running balance does not follow from the row above'}`).join('. ') + '.' : 'A row is probably missing or misread. Compare the rows with the page.') : '';
  const banner = h('div', { class: `tie ${tie.status}` }, h('span', { class: `pill ${tie.status === 'balanced' ? 'ok' : tie.status === 'unbalanced' ? 'bad' : 'warn'}`, text: tie.status === 'balanced' ? 'Ties out' : tie.status === 'unbalanced' ? 'Does not tie out' : 'Not proven' }), st.duplicateOf && h('span', { class: 'pill none', text: `Duplicate of ${st.duplicateOf}, not counted` }), st.source === 'ocr' && h('span', { class: 'pill none', text: 'Read from a scan' }), st.totalsOnly && h('span', { class: 'pill warn', text: 'Totals only: running balances ignored by hand' }), h('div', { class: 'eq', text: eq }), hint && h('div', { text: hint }), st.warnings.map((w) => h('div', { class: 'mute', text: w })));
  const field = (label, key, type, get, set) => h('div', {}, h('label', { for: 'f-' + key, text: label }), h('input', { id: 'f-' + key, type, value: get() ?? '', onchange: (e) => { snapshot(st); set(e.target.value); st.edited = true; changed(st); } }));
  const cents = (v) => { const m = parseMoney(v.trim().replace(/^(-?)(\d+)$/, '$1$2.00')); return m ? (m.neg ? -m.cents : m.cents) : null; };
  const fields = h('div', { class: 'fields' },
    field('Institution', 'inst', 'text', () => st.institution, (v) => { st.institution = v || null; }),
    field('Account, last 4', 'last4', 'text', () => st.last4, (v) => { st.last4 = v.replace(/\D/g, '').slice(-4) || null; }),
    field('Period start', 'ps', 'date', () => st.period?.start, (v) => { st.period = v && (st.period?.end || v) ? { start: v, end: st.period?.end || v } : st.period; applyPeriod(st); }),
    field('Period end', 'pe', 'date', () => st.period?.end, (v) => { st.period = v ? { start: st.period?.start || v, end: v } : st.period; applyPeriod(st); }),
    field('Opening balance', 'open', 'text', () => (st.opening == null ? '' : fmt(st.opening)), (v) => { st.opening = cents(v); st.openingDerived = false; }),
    field('Closing balance', 'close', 'text', () => (st.closing == null ? '' : fmt(st.closing)), (v) => { st.closing = cents(v); st.closingDerived = false; }));
  const rowEl = (r) => {
    const editing = ui.edit === r.n; const why = sus.get(r.n);
    const tr = h('tr', { class: `${why || r.flags.includes('sign-assumed') || r.flags.includes('date-outside-period') || r.flags.includes('decimal-restored') ? 'flag ' : ''}${r.manual ? 'manual ' : ''}${ui.hl === r.n ? 'hl' : ''}`, onmouseenter: () => band(r), onfocusin: () => band(r) });
    if (editing) {
      const d = h('input', { class: 'dt', type: 'date', value: r.date, 'aria-label': 'Date' }), ds = h('input', { class: 'ds', value: r.desc, 'aria-label': 'Description' }), a = h('input', { class: 'amt', value: fmt(r.amount), 'aria-label': 'Amount, negative for money out' });
      const ok = () => { const c = cents(a.value); if (c == null || !d.value || !ds.value.trim()) { say('Enter a date, a description and an amount such as -45.10.', true); return; } snapshot(st); Object.assign(r, { date: d.value, desc: ds.value.trim(), amount: c, manual: true, flags: [] }); ui.edit = null; say(`Row ${r.n} changed by hand.`); changed(st); };
      tr.append(h('td', { text: r.n }), h('td', {}, d), h('td', {}, ds), h('td', { class: 'num' }, a), h('td', {}), h('td', { class: 'rowact' }, h('button', { class: 'small primary', text: 'Save', onclick: ok }), ' ', h('button', { class: 'small', text: 'Cancel', onclick: () => { ui.edit = null; render(); } })));
      tr.addEventListener('keydown', (e) => { if (e.key === 'Enter') ok(); if (e.key === 'Escape') { ui.edit = null; render(); } });
    } else tr.append(h('td', { class: 'mute', text: r.n }), h('td', { class: 'nw', text: r.date }), h('td', { class: 'desc' }, r.desc, why && h('div', {}, h('span', { class: 'pill bad', text: why === 'sign' ? 'check the sign' : why === 'extra' ? 'counted twice?' : 'balance does not follow' })), r.flags.includes('sign-assumed') && !why && h('div', {}, h('span', { class: 'pill warn', text: 'money in or out was assumed' })), r.flags.includes('date-carried') && h('div', {}, h('span', { class: 'pill none', text: 'no date printed: date of the row above' })), r.flags.includes('date-outside-period') && h('div', {}, h('span', { class: 'pill warn', text: 'date is outside the statement period: check it' })), r.flags.includes('decimal-restored') && h('div', {}, h('span', { class: 'pill warn', text: 'decimal point not visible on the scan: read as cents, check it' })), r.implied != null && r.flags.includes('balance-break') && h('div', {}, h('span', { class: 'pill warn', text: `the balances before and after imply ${fmt(r.implied)} here: this amount was misread, or a row above is missing` })), r.flags.includes('balance-misread') && h('div', {}, h('span', { class: 'pill none', text: 'balance figure misread on the page: worked out from the rows' })), r.manual && h('div', {}, h('span', { class: 'pill none', text: 'changed by hand' }))), money(r.amount), money(r.balance),
      h('td', { class: 'rowact' }, h('button', { class: 'small', text: 'Edit', 'aria-label': `Edit row ${r.n}`, onclick: () => { ui.edit = r.n; ui.hl = r.n; ui.page = r.page; render(); } }), ' ', h('button', { class: 'small', text: '+/−', title: 'Switch between money in and money out', 'aria-label': `Flip the sign of row ${r.n}`, onclick: () => { snapshot(st); r.amount = -r.amount; r.manual = true; r.flags = []; say(`Row ${r.n}: sign flipped.`); changed(st); } }), ' ', h('button', { class: 'small danger', text: '✕', 'aria-label': `Delete row ${r.n}`, title: 'Delete this row', onclick: () => { snapshot(st); st.rows = st.rows.filter((x) => x !== r); say(`Row ${r.n} deleted. Use Undo to bring it back.`); changed(st); } })));
    return tr;
  };
  const tools = h('p', {}, h('button', { class: 'small', text: 'Add a row', onclick: () => { snapshot(st); const last = st.rows[st.rows.length - 1]; st.rows.push({ date: last?.date || st.period?.start || '', desc: 'ROW ADDED BY HAND', page: ui.page, section: null, checkNo: null, amount: 0, balance: null, signSource: 'manual', flags: [], manual: true, yf: 0 }); st.rows.forEach((r, k) => { r.n = k + 1; }); ui.edit = st.rows.length; changed(st); } }), ' ',
    tie.why === 'type' && h('button', { class: 'small', text: 'It is a bank account', onclick: () => { snapshot(st); setType(st, 'bank'); say('Recorded: bank account.'); changed(st); } }), tie.why === 'type' && ' ',
    tie.why === 'type' && h('button', { class: 'small', text: 'It is a credit card', onclick: () => { snapshot(st); setType(st, 'card'); say('Recorded: credit card. Amounts are now read as money owed.'); changed(st); } }), tie.why === 'type' && ' ',
    tie.why === 'repairs' && h('button', { class: 'small', text: 'I checked the marked rows against the page', title: 'Confirms that the rows marked "balance figure misread" show the right amounts', onclick: () => { snapshot(st); st.repairsAccepted = true; say('Recorded: the marked rows were checked by hand.'); changed(st); } }), tie.why === 'repairs' && ' ',
    (tie.breaks.length || st.totalsOnly || st.multiAccount) && h('button', { class: 'small', text: st.totalsOnly ? 'Check running balances again' : 'Compare totals only', title: 'Use when one PDF holds several accounts, so running balances restart part-way', onclick: () => { snapshot(st); st.totalsOnly = !st.totalsOnly; say(st.totalsOnly ? 'Running balances are ignored for this file. Only opening + rows = closing is checked.' : 'Running balances are checked again.'); changed(st); } }), ' ',
    h('button', { class: 'small', text: 'Undo last change', disabled: !canUndo, onclick: () => { const k = undo.map((u) => u.id).lastIndexOf(st.id); const [u] = undo.splice(k, 1); const before = JSON.parse(u.json); for (const key of Object.keys(st)) if (!(key in before)) delete st[key]; Object.assign(st, before); ui.edit = null; say('Last change undone.'); changed(st); } }), ' ',
    h('button', { class: 'small danger', text: 'Remove this file from the case', onclick: async () => { if (!confirm(`Remove ${st.file} from the case? Changes made by hand to it are lost.`)) return; state.statements = state.statements.filter((s) => s !== st); for (let k = undo.length - 1; k >= 0; k--) if (undo[k].id === st.id) undo.splice(k, 1); files.delete(st.id); try { await dbDo('files', 'readwrite', (s) => s.delete(st.id)); } catch { /* ignore */ } ui.stId = null; if (!state.statements.length) { ui.imports = []; state.sample = false; } say(`${st.file} removed.`); recompute(); } }));
  const table = h('div', { class: 'scroll' }, h('table', { class: 't' }, h('caption', { class: 'mute', text: `${st.file} · ${st.rows.length} rows` }), h('thead', {}, h('tr', {}, ['#', 'Date', 'Description', 'Amount', 'Balance', ''].map((x, k) => h('th', { scope: 'col', class: k === 3 || k === 4 ? 'num' : '', text: x })))), h('tbody', {}, st.rows.map(rowEl))));
  const pageBox = h('div', { class: 'pagebox' }, h('div', { class: 'pager' }, h('button', { class: 'small', text: '‹ Page', disabled: ui.page <= 1, onclick: () => { ui.page--; ui.hl = null; render(); } }), h('span', { text: `Page ${ui.page} of ${st.pages}` }), h('button', { class: 'small', text: 'Page ›', disabled: ui.page >= st.pages, onclick: () => { ui.page++; ui.hl = null; render(); } }), h('span', { class: 'mute', text: 'Point at a row to find it on the page.' })), h('div', { class: 'pageview', id: 'pageview' }, h('p', { class: 'mute', text: files.has(st.id) ? 'Drawing the page…' : 'The PDF is not stored in this browser. Add the file again to see its pages.' })));
  queueMicrotask(() => drawPage(st));
  return h('div', {}, h('div', { class: 'proof' }, pageBox, h('div', {}, banner, fields, tools, table)));
}
// A scanned or photographed page is rarely straight. The tilt is measured by finding the angle at which the rows of text
// line up best (sharpest alternation of ink and white between neighbouring rows), then the page is turned back.
// (Every row is sampled: skipping rows makes the row profile a comb at 0 degrees, which then always wins.)
function skewOf(canvas) {
  const W = 800, H = Math.max(1, Math.round(canvas.height * W / canvas.width)); const c = h('canvas', { width: W, height: H }); const g = c.getContext('2d', { willReadFrequently: true });
  g.fillStyle = '#fff'; g.fillRect(0, 0, W, H); g.drawImage(canvas, 0, 0, W, H); const d = g.getImageData(0, 0, W, H).data;
  // The outer 3% of the picture is left out (lid shadows, photocopy borders, the table under a photographed sheet).
  const mx = Math.round(W * 0.03), my = Math.round(H * 0.03);
  const xs = [], ys = [], vs = []; for (let y = my; y < H - my; y++) for (let x = mx + (y & 1); x < W - mx; x += 2) { const i = (y * W + x) * 4; const v = 255 - (d[i] * 0.3 + d[i + 1] * 0.59 + d[i + 2] * 0.11); if (v > 60) { xs.push(x); ys.push(y); vs.push(v); } }
  if (xs.length < 500) return 0;
  // One long straight line (a rule, a strip, the edge of a dark band) must not decide: each row's weight is capped at
  // what a line of print can reach, about a third of the width fully dark.
  const cap = (W / 2) * 255 * 0.33;
  const hist = new Float64Array(H + 2 * W); const score = (deg) => { hist.fill(0); const t = Math.tan(deg * Math.PI / 180); for (let k = 0; k < xs.length; k++) hist[Math.round(ys[k] - xs[k] * t) + W] += vs[k]; let sc = 0, prev = 0; for (let r = 0; r < hist.length; r++) { const v = Math.min(hist[r], cap); const df = v - prev; sc += df * df; prev = v; } return sc; };
  let best = 0, top = score(0); for (let a = -15; a <= 15; a += 0.5) { const sc = score(a); if (sc > top * 1.02) { top = sc; best = a; } }
  const lo = best - 0.4, hi = best + 0.4; for (let a = lo; a <= hi + 0.001; a += 0.1) { const sc = score(a); if (sc > top) { top = sc; best = a; } }
  return Math.round(best * 10) / 10;
}
// Turns a page picture by quarter turns (1 = a quarter turn clockwise, 2 = upside down, 3 = a quarter turn the other way).
// A light blur (two passes of a 3x3 box, close to a Gaussian of 1.2 pixels): rounds off the stair-step edges of a
// low-resolution black-and-white page enlarged for reading. Done by hand so it works the same in every browser.
function soften(canvas) {
  const w = canvas.width, hgt = canvas.height; const ctx = canvas.getContext('2d', { willReadFrequently: true }); const img = ctx.getImageData(0, 0, w, hgt); const d = img.data;
  const g = new Float32Array(w * hgt); for (let i = 0; i < w * hgt; i++) g[i] = (d[i * 4] + d[i * 4 + 1] + d[i * 4 + 2]) / 3;
  const t = new Float32Array(w * hgt);
  for (let pass = 0; pass < 2; pass++) {
    for (let y = 0; y < hgt; y++) { const r = y * w; for (let x = 0; x < w; x++) t[r + x] = (g[r + Math.max(0, x - 1)] + g[r + x] + g[r + Math.min(w - 1, x + 1)]) / 3; }
    for (let y = 0; y < hgt; y++) { const up = Math.max(0, y - 1) * w, r = y * w, dn = Math.min(hgt - 1, y + 1) * w; for (let x = 0; x < w; x++) g[r + x] = (t[up + x] + t[r + x] + t[dn + x]) / 3; }
  }
  for (let i = 0; i < w * hgt; i++) { const v = g[i]; d[i * 4] = d[i * 4 + 1] = d[i * 4 + 2] = v; d[i * 4 + 3] = 255; }
  const out = h('canvas', { width: w, height: hgt }); out.getContext('2d').putImageData(img, 0, 0); return out;
}
function quarterTurn(canvas, q) {
  if (!q) return canvas; const swap = q % 2 === 1; const out = h('canvas', { width: swap ? canvas.height : canvas.width, height: swap ? canvas.width : canvas.height }); const g = out.getContext('2d');
  g.fillStyle = '#fff'; g.fillRect(0, 0, out.width, out.height); g.translate(out.width / 2, out.height / 2); g.rotate(q * Math.PI / 2); g.drawImage(canvas, -canvas.width / 2, -canvas.height / 2); return out;
}
function straighten(canvas, deg) {
  const out = h('canvas', { width: canvas.width, height: canvas.height }); const g = out.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, out.width, out.height);
  g.translate(out.width / 2, out.height / 2); g.rotate(-deg * Math.PI / 180); g.drawImage(canvas, -canvas.width / 2, -canvas.height / 2); return out;
}
let drawToken = 0;
async function drawPage(st) {
  const box = $('pageview'); const bytes = files.get(st.id); if (!box || !bytes) return; const my = ++drawToken;
  try {
    const doc = await pdfjsLib.getDocument({ data: bytes.slice(0), ...PDF_OPTS }).promise;
    let canvas = await renderPage(doc, Math.min(ui.page, doc.numPages), 1100); await closeDoc(doc);
    const pgNo = Math.min(ui.page, st.pages); const qt = st.quarter?.[pgNo]; if (qt) canvas = quarterTurn(canvas, qt);
    const turn = st.tilt?.[pgNo]; if (turn) canvas = straighten(canvas, turn); // show the page as it was read
    if (my !== drawToken || !$('pageview')) return;
    canvas.setAttribute('role', 'img'); canvas.setAttribute('aria-label', `Page ${ui.page} of ${st.file}`);
    $('pageview').replaceChildren(h('div', { class: 'sheet' }, canvas, h('div', { class: 'band', id: 'band', hidden: true })));
    const r = st.rows.find((x) => x.n === ui.hl); if (r) band(r, true);
  } catch (e) { if (my === drawToken && $('pageview')) $('pageview').replaceChildren(h('p', { class: 'mute', text: 'The page could not be drawn: ' + friendly(e) })); }
}
function band(r, scroll = false) {
  const b = $('band'); const box = $('pageview'); if (!b || !box) return;
  if (r.page !== ui.page || !r.yf) { b.hidden = true; return; }
  b.hidden = false; b.style.top = `${Math.max(0, r.yf * 100 - 1.75)}%`;
  if (scroll) box.scrollTop = Math.max(0, box.scrollHeight * r.yf - box.clientHeight / 2);
}

// ---------- ledger ----------
function ledgerPanel() {
  const f = ui.ledger; const q = f.q.trim().toLowerCase();
  const rows = analysis.ledger.filter((r) => (!f.account || r.account === f.account) && (!f.category || r.category === f.category) && (!q || (r.desc + ' ' + r.payee + ' ' + r.date + ' ' + fmt(r.amount)).toLowerCase().includes(q)));
  const sel = (label, key, opts) => h('label', {}, h('span', { class: 'mute', text: label + ' ' }), h('select', { onchange: (e) => { f[key] = e.target.value; f.limit = 300; render(); } }, h('option', { value: '', text: 'All' }), opts.map(([v, t]) => h('option', { value: v, text: t, selected: f[key] === v }))));
  const search = h('input', { type: 'search', placeholder: 'Find in description, date or amount', value: f.q, 'aria-label': 'Find in ledger', size: 34, oninput: (e) => { f.q = e.target.value; f.limit = 300; clearTimeout(search.t); search.t = setTimeout(() => { render(); const el = document.querySelector('.filters input[type=search]'); el?.focus(); el?.setSelectionRange(f.q.length, f.q.length); }, 220); } });
  const catSel = (r) => h('select', { 'aria-label': `Category for ${r.payee}`, onchange: (e) => { state.settings.categoryOverrides[r.payee] = e.target.value; const n = analysis.ledger.filter((x) => x.payee === r.payee).length; say(`"${r.payee}" is now ${e.target.value} on ${n} row${n === 1 ? '' : 's'}.`); recompute(); } }, CATEGORIES.map((c) => h('option', { value: c, text: c, selected: c === r.category })));
  const shown = rows.slice(0, f.limit);
  return h('div', {}, h('div', { class: 'filters' }, search, sel('Account', 'account', analysis.accounts.map((a) => [a.id, a.label])), sel('Category', 'category', [...new Set(analysis.ledger.map((r) => r.category))].sort().map((c) => [c, c])), h('span', { class: 'mute', text: `${rows.length} rows, net ${fmt(rows.reduce((a, r) => a + r.amount, 0))}` })),
    h('p', { class: 'mute', text: 'Categories are suggestions from keyword rules. Changing one changes every row with the same payee.' }),
    h('div', { class: 'scroll' }, h('table', { class: 't' }, h('thead', {}, h('tr', {}, ['Date', 'Account', 'Description', 'Category', 'Amount', 'Source'].map((x, k) => h('th', { scope: 'col', class: k === 4 ? 'num' : '', text: x })))),
      h('tbody', {}, shown.length ? shown.map((r) => h('tr', { class: r.flags.includes('manual') ? 'manual' : '' }, h('td', { class: 'nw', text: r.date }), h('td', { text: '…' + (stById(r.stId)?.last4 || '?'), title: r.accountLabel }), h('td', { class: 'desc' }, r.desc, r.transfer && h('div', {}, h('span', { class: 'pill none', text: `transfer pair ${r.transfer.pair}` })), r.flags.includes('outside-account') && h('div', {}, h('span', { class: 'pill bad', text: 'account not in the case' }))), h('td', {}, r.transfer ? r.category : catSel(r)), money(r.amount), srcCell(r))) : h('tr', {}, h('td', { colSpan: 6, class: 'mute', text: 'No row matches these filters.' }))))),
    rows.length > shown.length && h('p', {}, h('button', { text: `Show ${Math.min(300, rows.length - shown.length)} more`, onclick: () => { f.limit += 300; render(); } })));
}
const isReview = (r) => r.flags.includes('large') || KIND[r.category] === 'watch' || r.flags.includes('outside-account') || r.flags.includes('manual');
function rowsTable(rows, withAccount = true) {
  return h('div', { class: 'scroll' }, h('table', { class: 't' }, h('thead', {}, h('tr', {}, ['Date', withAccount && 'Account', 'Description', 'Category', 'Amount', 'Source'].filter(Boolean).map((x) => h('th', { scope: 'col', class: x === 'Amount' ? 'num' : '', text: x })))),
    h('tbody', {}, rows.map((r) => h('tr', {}, h('td', { class: 'nw', text: r.date }), withAccount && h('td', { text: r.accountLabel }), h('td', { class: 'desc', text: r.desc }), h('td', { text: r.category }), money(r.amount), srcCell(r)))),
    h('tfoot', {}, h('tr', {}, h('td', { colSpan: withAccount ? 4 : 3, text: `Total of ${rows.length} rows` }), money(rows.reduce((a, r) => a + r.amount, 0)), h('td', {})))));
}
function reviewPanel() {
  const rows = analysis.ledger.filter(isReview);
  const large = h('label', {}, 'Show single amounts at or above ', h('input', { type: 'number', min: 0, step: 100, value: state.settings.largeCents / 100, style: null, size: 8, 'aria-label': 'Large amount threshold', onchange: (e) => { state.settings.largeCents = Math.max(0, Math.round(+e.target.value * 100)) || 100000; recompute(); } }));
  return h('div', {}, h('div', { class: 'filters' }, large, h('span', { class: 'mute', text: 'Also listed: cash, person-to-person payments, gambling, investments and crypto, jewellery, transfers to accounts not in the case, rows changed by hand.' })), rows.length ? rowsTable(rows) : h('p', { text: 'Nothing on the review list.' }));
}
function pointPanel(p) {
  if (!p) return h('p', { text: 'Select an open point.' });
  if (p.id.startsWith('gap:')) { const a = analysis.accounts.find((x) => x.id === p.id.slice(4)); return h('div', {}, h('h2', { text: `Missing statements: ${a.label}` }), h('table', { class: 't' }, h('thead', {}, h('tr', {}, ['From', 'To', 'Balance before', 'Balance after', 'Net change while missing'].map((x, k) => h('th', { scope: 'col', class: k > 1 ? 'num' : '', text: x })))), h('tbody', {}, a.gaps.map((g) => { const before = a.statements.filter((s) => s.period && !s.duplicateOf && s.period.end < g.from).pop(); const after = a.statements.find((s) => s.period && !s.duplicateOf && s.period.start > g.to); return h('tr', {}, h('td', { text: g.from }), h('td', { text: g.to }), money(before?.closing), money(after?.opening), money(g.netChange)); }))), h('p', { class: 'mute', text: 'Add the missing statement with "Add statements" and this point clears itself. The net change is the closing balance before the gap compared with the opening balance after it.' })); }
  return h('div', {}, h('h2', { text: p.k }), h('p', { text: p.text }), p.rows ? rowsTable(p.rows) : null);
}
function transfersPanel() {
  const c = analysis;
  return h('div', {}, h('h2', { class: 'sub', text: `Paired transfers between accounts in the case (${c.pairs.length})` }), h('p', { class: 'mute', text: 'Same amount, opposite direction, within 4 days, and at least one side reads as a transfer or names the other account. Pairs are left out of the spending and deposit schedules.' }),
    c.pairs.length ? h('div', { class: 'scroll' }, h('table', { class: 't' }, h('thead', {}, h('tr', {}, ['Pair', 'Amount', 'Sent', 'From', 'Source', 'Received', 'To', 'Source'].map((x, k) => h('th', { scope: 'col', class: k === 1 ? 'num' : '', text: x })))), h('tbody', {}, c.pairs.map((p) => h('tr', {}, h('td', { text: p.id }), money(p.amount), h('td', { class: 'nw', text: p.out.date }), h('td', { class: 'desc' }, p.out.accountLabel, h('div', { class: 'mute', text: p.out.desc })), srcCell(p.out), h('td', { class: 'nw', text: p.in.date }), h('td', { class: 'desc' }, p.in.accountLabel, h('div', { class: 'mute', text: p.in.desc })), srcCell(p.in)))))) : h('p', { text: 'No pair found.' }),
    h('h2', { class: 'sub', text: 'Transfers that name an account not in the case' }), c.leads.length ? rowsTable(c.leads.flatMap((L) => L.rows)) : h('p', { text: 'None found.' }),
    h('h2', { class: 'sub', text: 'One-sided transfers' }), c.oneSided.length ? rowsTable(c.oneSided.map((o) => o.row)) : h('p', { text: 'None found.' }));
}
function schedulePanel(kind) {
  const list = analysis[kind]; const M = analysis.months; const isSpend = kind === 'spending'; const inc = analysis.incompleteMonths;
  const open = (key) => { ui.ledger = { q: isSpend ? '' : key.toLowerCase().split(':').pop().trim(), account: '', category: isSpend ? key : '', limit: 300 }; go('ledger'); };
  const tbl = h('div', { class: 'scroll' }, h('table', { class: 't' }, h('thead', {}, h('tr', {}, h('th', { scope: 'col', text: isSpend ? 'Category' : 'Source' }), M.map((m) => h('th', { scope: 'col', class: 'num', text: monthLabel(m) + (inc[m] ? ' *' : ''), title: inc[m] ? `Incomplete: no statement for ${inc[m].join(', ')}` : null })), h('th', { scope: 'col', class: 'num', text: 'Total' }), h('th', { scope: 'col', class: 'num', text: 'Per month' }))),
    h('tbody', {}, list.map((e) => h('tr', {}, h('th', { scope: 'row', class: e.watch ? 'watch' : '' }, h('button', { class: 'link', text: e.key, title: 'Show these rows in the ledger', onclick: () => open(e.key) })), M.map((m) => money(e.byMonth[m] || 0)), money(e.total), money(Math.round(e.total / analysis.spanMonths))))),
    h('tfoot', {}, h('tr', {}, h('td', { text: 'Total' }), M.map((m) => money(list.reduce((a, e) => a + (e.byMonth[m] || 0), 0))), money(list.reduce((a, e) => a + e.total, 0)), money(Math.round(list.reduce((a, e) => a + e.total, 0) / analysis.spanMonths))))));
  const incNote = Object.entries(inc).map(([m, who]) => h('p', { class: 'incomplete', text: `* ${monthLabel(m)} is incomplete: no statement for ${who.join(', ')}. Figures for that month, and the averages, are understated.` }));
  const s = analysis.split;
  const split = isSpend && (s ? h('div', {}, h('h2', { class: 'sub', text: `Monthly average before and from ${s.keyDate}` }), h('p', { class: 'mute', text: `${s.monthsBefore.toFixed(1)} months before, ${s.monthsAfter.toFixed(1)} months after. Largest increases first.` }), h('div', { class: 'scroll' }, h('table', { class: 't' }, h('thead', {}, h('tr', {}, ['Category', 'Per month before', 'Per month after', 'Change'].map((x, k) => h('th', { scope: 'col', class: k ? 'num' : '', text: x })))), h('tbody', {}, s.rows.map((r) => h('tr', {}, h('td', { class: KIND[r.key] === 'watch' ? 'watch' : '', text: r.key }), money(r.avgBefore), money(r.avgAfter), money(r.avgBefore == null || r.avgAfter == null ? null : r.avgAfter - r.avgBefore)))))))
    : h('p', { class: 'mute', text: 'Set a key date at the top (for example the date of separation) to compare monthly spending before and after it.' }));
  return h('div', {}, h('p', { class: 'mute', text: isSpend ? 'Money out by category, refunds netted off. Transfers between accounts in the case are left out. Months come from the transaction dates.' : 'Money in by payer. Transfers between accounts in the case are left out.' }), list.length ? tbl : h('p', { text: 'Nothing to show.' }), incNote, h('p', { class: 'mute', text: `Per month = total divided by ${analysis.spanMonths.toFixed(1)} months, from the first to the last transaction date.` }), split || null);
}

// ---------- exports ----------
function download(name, data, type) { const url = URL.createObjectURL(new Blob([data], { type })); const a = h('a', { href: url, download: name }); document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 2000); }
const safeName = () => (state.caseName || 'case').replace(/[^\w.-]+/g, '-').replace(/^-|-$/g, '') || 'case';
const today = () => new Date().toISOString().slice(0, 10);
function buildReport() {
  const c = analysis; const rep = $('report'); const pts = pointList();
  const T = (heads, rows) => h('table', {}, h('thead', {}, h('tr', {}, heads.map((x) => h('th', { class: x.n ? 'num' : '', text: x.t || x })))), h('tbody', {}, rows.map((r) => h('tr', {}, r.map((v, k) => h('td', { class: heads[k].n ? 'num' : '', text: v }))))));
  rep.replaceChildren(h('h1', { text: `${state.caseName || 'Case'}: statement summary` }), h('p', { text: `Prepared ${today()} with Tracebook ${VERSION}.${state.sample ? ' SYNTHETIC SAMPLE DATA.' : ''} Working paper. Every figure comes from the statement files listed below; check rows against the source pages.` }),
    h('h2', { text: 'Statements and tie-out' }), T(['File', 'Account', 'Period', { t: 'Opening', n: 1 }, { t: 'Rows total', n: 1 }, { t: 'Printed closing', n: 1 }, { t: 'Difference', n: 1 }, 'Result'], c.accounts.flatMap((a) => a.statements.map((s) => [s.file, a.label, s.period ? `${s.period.start} to ${s.period.end}` : 'not found', fmt(s.opening), fmt(s.tie.sum), fmt(s.closing), s.tie.diff == null ? '' : fmt(s.tie.diff), s.duplicateOf ? 'Duplicate, not counted' : s.tie.status === 'balanced' ? 'Ties out' + (s.rows.some((r) => r.manual) ? ' (rows changed by hand)' : '') : s.tie.status === 'unbalanced' ? 'DOES NOT TIE OUT' : 'Not proven']))),
    h('h2', { text: `Open points (${pts.length})` }), pts.length ? h('ol', {}, pts.map((p) => h('li', { text: `${p.k}. ${p.text}` }))) : h('p', { text: 'None.' }),
    h('h2', { text: 'Spending by category' }), Object.entries(c.incompleteMonths).map(([m, who]) => h('p', { text: `${m} is incomplete: no statement for ${who.join(', ')}. Figures are understated.` })), T(['Category', { t: 'Total', n: 1 }, { t: 'Per month', n: 1 }, { t: 'Rows', n: 1 }], c.spending.map((e) => [e.key, fmt(e.total), fmt(Math.round(e.total / c.spanMonths)), e.count])),
    c.split ? h('div', {}, h('h2', { text: `Monthly average before and from ${c.split.keyDate}` }), T(['Category', { t: 'Before', n: 1 }, { t: 'After', n: 1 }], c.split.rows.map((r) => [r.key, fmt(r.avgBefore), fmt(r.avgAfter)]))) : null,
    h('h2', { text: 'Deposits by source' }), T(['Source', { t: 'Total', n: 1 }, { t: 'Rows', n: 1 }], c.deposits.map((e) => [e.key, fmt(e.total), e.count])),
    h('h2', { text: 'Transfers to or from accounts not in the case' }), c.leads.length ? T(['Account', 'Date', 'Description', { t: 'Amount', n: 1 }, 'Source'], c.leads.flatMap((L) => L.rows.map((r) => ['…' + L.last4, r.date, r.desc, fmt(r.amount), `${r.file}, p. ${r.page}`]))) : h('p', { text: 'None found.' }));
}
function doExport(kind) {
  if (kind === 'xlsx') { download(`${safeName()}_workbook_${today()}.xlsx`, buildXlsx(workbookSheets(analysis, state.statements, { caseName: (state.caseName || 'Case') + (state.sample ? ' (SYNTHETIC SAMPLE)' : ''), version: VERSION, date: today() })), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'); say('Workbook saved to your downloads folder.'); }
  else if (kind === 'csv') { download(`${safeName()}_ledger_${today()}.csv`, '﻿' + ledgerCSV(analysis), 'text/csv'); say('Ledger saved to your downloads folder.'); }
  else if (kind === 'print') { buildReport(); window.print(); }
  else if (kind === 'save') { download(`${safeName()}_${today()}.tracebook.json`, JSON.stringify({ app: 'tracebook', version: VERSION, saved: new Date().toISOString(), state }), 'application/json'); say('Case file saved. It holds the rows and your changes, not the PDFs.'); }
  else if (kind === 'report') pilotReport();
  else if (kind === 'open') $('casePick').click();
  else if (kind === 'clear') { if (!confirm('Close this case? It is removed from this browser. Save a case file first if you want to keep your changes.')) return; closeCase(); }
}
// A summary the tester may choose to send: counts and bank names only. No amounts, no descriptions, no file names.
function pilotReportText() {
  const sts = state.statements.filter((s) => !s.duplicateOf); const touched = (s) => s.rows.some((r) => r.manual) || s.edited || s.totalsOnly || s.repairsAccepted || s.typeChecked;
  const n = (f) => sts.filter(f).length;
  const lines = [`Tracebook pilot report (version ${VERSION}, ${today()})`, '',
    `Statements added: ${sts.length} (PDF text: ${n((s) => s.source !== 'ocr')}, scanned: ${n((s) => s.source === 'ocr')})`,
    `Tied out with no change: ${n((s) => s.tie.status === 'balanced' && !touched(s))}`,
    `Tied out after changes by hand: ${n((s) => s.tie.status === 'balanced' && touched(s))}`,
    `Do not tie out: ${n((s) => s.tie.status === 'unbalanced')}`, `Not proven (a printed balance was not found): ${n((s) => s.tie.status === 'unproven')}`,
    `Duplicate files set aside: ${state.statements.length - sts.length}`, `Files that could not be added in this session: ${ui.failed}`, '',
    'Per statement (no amounts, no descriptions, no file names):'];
  for (const s of sts) lines.push(`- ${s.institution || 'institution not read'} | ${s.type === 'card' ? 'card' : 'bank'} | ${s.pages} page${s.pages === 1 ? '' : 's'} | ${s.rows.length} rows | ${s.source === 'ocr' ? 'scan' : 'text'} | ${s.tie.status === 'balanced' ? (touched(s) ? 'ties out after changes' : 'ties out') : s.tie.status === 'unbalanced' ? 'does not tie out' : 'not proven'} | rows changed by hand: ${s.rows.filter((r) => r.manual).length}${s.warnings.length ? ' | notes: ' + s.warnings.length : ''}`);
  return lines.join('\n');
}
function pilotReport() {
  const text = pilotReportText(); const area = h('textarea', { readOnly: true, rows: 16, cols: 90, value: text, 'aria-label': 'Pilot report text' });
  const dlg = h('dialog', { class: 'dlg' }, h('h2', { text: 'Pilot report' }), h('p', { text: 'Nothing is sent from this page. This text holds counts and the bank names as read: no amounts, no descriptions, no file names. Read it, then copy it into an email if you are willing to share it.' }), area,
    h('p', {}, h('button', { class: 'primary', text: 'Copy the text', onclick: async () => { try { await navigator.clipboard.writeText(text); say('Report copied. Paste it into an email.'); } catch { area.select(); say('Press Ctrl+C to copy the selected text.'); } } }), ' ', h('button', { text: 'Close', onclick: () => dlg.close() })));
  dlg.addEventListener('close', () => dlg.remove()); document.body.append(dlg); dlg.showModal();
}
const freshScreen = () => { caseToken++; waiting.length = 0; undo.length = 0; ui.imports = []; ui.stId = null; ui.point = null; ui.edit = null; ui.hl = null; ui.page = 1; ui.tab = 'overview'; ui.ledger = { q: '', account: '', category: '', limit: 300 }; };
async function closeCase() { const wasBusy = ui.busy; freshScreen(); Object.assign(state, { caseName: '', sample: false, settings: { keyDate: '', largeCents: 100000, categoryOverrides: {} }, statements: [], nextId: 1 }); files.clear(); undo.length = 0; ui.imports = []; ui.stId = null; ui.tab = 'overview'; recompute(); /* before any wait: nothing may draw the old case with no statements */ try { await dbDo('files', 'readwrite', (s) => s.clear()); } catch { /* ignore */ } say(wasBusy ? 'Case closed. The files that were still being read were dropped.' : 'Case closed.'); }
async function openCaseFile(file) {
  try {
    const data = JSON.parse(await file.text());
    if (data?.app !== 'tracebook' || !Array.isArray(data.state?.statements)) throw new Error('This is not a Tracebook case file.');
    if (state.statements.length && !confirm('Opening a case file replaces the case on screen. Continue?')) return;
    files.clear(); try { await dbDo('files', 'readwrite', (s) => s.clear()); } catch { /* ignore */ }
    const wasBusy = ui.busy; freshScreen();
    Object.assign(state, data.state); for (const s of state.statements) s.tie = tieOut(s);
    ui.fresh = true; if (wasBusy) setTimeout(() => say('Case opened. The files that were still being read for the earlier case were dropped.'), 50); say('Case opened. Page images are not in a case file: add the PDFs again if you need to see them.'); recompute();
  } catch (e) { say(e.message.startsWith('This is not') ? e.message : 'The case file could not be read. ' + e.message, true); }
}

// ---------- wiring ----------
$('btnAdd').addEventListener('click', () => $('filePick').click());
$('filePick').addEventListener('change', (e) => { if (e.target.files.length) importFiles(e.target.files); e.target.value = ''; });
$('casePick').addEventListener('change', (e) => { if (e.target.files[0]) openCaseFile(e.target.files[0]); e.target.value = ''; });
$('caseName').addEventListener('change', (e) => { state.caseName = e.target.value.trim(); save(); });
$('keyDate').addEventListener('change', (e) => { state.settings.keyDate = e.target.value; recompute(); });
const menu = $('exportMenu'), mbtn = $('btnExport');
const setMenu = (open) => { menu.hidden = !open; mbtn.setAttribute('aria-expanded', String(open)); if (open) menu.querySelector('button').focus(); };
mbtn.addEventListener('click', () => setMenu(menu.hidden));
menu.addEventListener('click', (e) => { const k = e.target.dataset?.x; if (k) { setMenu(false); doExport(k); } });
document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !menu.hidden) { setMenu(false); mbtn.focus(); } });
document.addEventListener('click', (e) => { if (!menu.hidden && !e.target.closest('.menu')) setMenu(false); });
wireDrop(document.body);
window.addEventListener('beforeprint', () => { if (analysis) buildReport(); });

// ---------- access (config.json exists only in the hosted build) ----------
// Sealed build: the engine files are encrypted with a key that exists only wrapped under each access code. The code is
// stretched (PBKDF2) into a look-up id and an unwrapping key, so the site holds no fast check a guesser could use, and
// without a valid code the engine cannot be decrypted at all. What this does not do: stop a person with a valid code
// from sharing it, or meter use. Every file still stays on the user's computer.
// Unsealed build (no private code list at build time): a plain hash check, a courtesy lock only.
const pilot = { on: false, locked: false, expired: false, expires: null, contact: '', sealed: false };
let engineKey = null;
async function loadEngine(key) {
  const names = ['extract', 'parse', 'case', 'xlsx']; const out = {};
  if (!key) { for (const n of names) out[n] = await import(`./engine/${n}.js`); return out; }
  const sealed = await (await fetch('./engine.sealed.json')).json();
  for (const n of names) {
    const part = sealed.files[n]; const plain = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: unb64(part.iv) }, key, unb64(part.ct));
    const url = URL.createObjectURL(new Blob([plain], { type: 'text/javascript' })); try { out[n] = await import(url); } finally { URL.revokeObjectURL(url); }
  }
  return out;
}
async function sha256(text) { const b = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text)); return [...new Uint8Array(b)].map((x) => x.toString(16).padStart(2, '0')).join(''); }
const store = { get: (k) => { try { return localStorage.getItem(k); } catch { return null; } }, set: (k, v) => { try { localStorage.setItem(k, v); } catch { /* private mode */ } } };
// ---------- licence keys (hosted build sold through Creem) ----------
// The buyer gets a licence key by email from Creem. The first time, the app sends the key and a random label for this
// browser to the licence server, which asks Creem to activate it (each key allows one activation) and only then returns
// the key that unlocks the engine. Later visits are checked the same way. Nothing else is sent: no statement, no file.
const LICENCE_SAYS = {
  'in-use': 'This licence key is already in use in another browser or on another computer. Each key works in one place. To move it, write to the seller.',
  unknown: 'That licence key was not recognised. Copy it from your receipt email exactly as it is written.',
  expired: 'This licence has expired. Renew it to keep using Tracebook. Your case on this computer is not affected.',
  ended: 'The subscription for this licence key has ended, so the key no longer opens Tracebook. Subscribe again to keep using it. Your case on this computer is not affected.',
  disabled: 'This licence key has been switched off by the seller.',
  inactive: 'This licence key is not active yet. Try again in a few minutes, or write to the seller.',
  'not-this-device': 'This browser is no longer registered for your licence key (it may have been moved to another computer). Write to the seller.',
  'creem-down': 'The licence check is not answering right now. Try again in a few minutes.',
  'server-setup': 'The licence check is not set up correctly. Please tell the seller.',
  network: 'The licence check could not be reached. Check your internet connection and try again.',
};
async function checkLicence(cfg) {
  const server = String(cfg.server || '').replace(/\/$/, '');
  const ask = async (path, body) => { try { const r = await fetch(server + path, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) }); return await r.json().catch(() => ({ ok: false, code: 'creem-down' })); } catch { return { ok: false, code: 'network' }; } };
  const device = store.get('tracebook-device') || (() => { const d = 'tb-' + [...crypto.getRandomValues(new Uint8Array(12))].map((x) => x.toString(16).padStart(2, '0')).join(''); store.set('tracebook-device', d); return d; })();
  const take = async (res, key) => {
    engineKey = await crypto.subtle.importKey('raw', unb64(res.engineKey), 'AES-GCM', false, ['decrypt']);
    store.set('tracebook-licence', JSON.stringify({ key, instance: res.instance }));
    pilot.expires = res.expires ? String(res.expires).slice(0, 10) : null; pilot.expired = false; pilot.licence = true;
  };
  // a browser that was registered before: check it again
  let saved = null; try { saved = JSON.parse(store.get('tracebook-licence') || 'null'); } catch { saved = null; }
  let firstMsg = '';
  if (saved?.key && saved?.instance) {
    const res = await ask('/validate', { key: saved.key, instance: saved.instance });
    if (res.ok) { await take(res, saved.key); return; }
    firstMsg = LICENCE_SAYS[res.code] || LICENCE_SAYS.unknown;
    if (res.code === 'network' || res.code === 'creem-down') { /* keep the saved key: it is probably still good */ } else if (res.code !== 'expired' && res.code !== 'ended') store.set('tracebook-licence', ''); /* an ended subscription can be restarted: keep the key */
  }
  pilot.locked = true;
  for (const id of ['btnAdd', 'btnExport', 'keyDate', 'caseName']) $(id).disabled = true;
  await new Promise((resolve) => {
    const input = h('input', { id: 'licenceKey', autocomplete: 'off', spellcheck: 'false', size: 32, 'aria-describedby': 'licenceMsg', value: saved?.key || '' }); const msg = h('p', { id: 'licenceMsg', class: 'incomplete', role: 'alert', text: firstMsg });
    const btn = h('button', { class: 'primary', text: 'Open Tracebook' });
    const go = async () => {
      const key = input.value.trim(); if (!key) { msg.textContent = 'Paste the licence key from your receipt email.'; input.focus(); return; }
      btn.disabled = true; msg.textContent = 'Checking the licence…';
      const same = saved?.key === key && saved?.instance;
      let res = same ? await ask('/validate', { key, instance: saved.instance }) : await ask('/activate', { key, device });
      btn.disabled = false;
      if (!res.ok) { msg.textContent = LICENCE_SAYS[res.code] || LICENCE_SAYS.unknown; if (pilot.contact && /seller/.test(msg.textContent)) msg.textContent += ` (${pilot.contact})`; input.focus(); return; }
      await take(res, key); resolve();
    };
    btn.onclick = go;
    $('main').replaceChildren(h('div', { class: 'start' }, h('h1', { text: 'Enter your licence key' }), h('p', { text: 'Your licence key is in the receipt email you received after buying. It works in one browser on one computer. Only the key is checked online: your statements are read on this computer and are never uploaded.' }),
      h('p', {}, h('label', { for: 'licenceKey', text: 'Licence key ' }), input, ' ', btn), msg,
      pilot.contact && h('p', { class: 'mute', text: `Problem with your key? Write to ${pilot.contact}.` })));
    input.addEventListener('keydown', (e) => { if (e.key === 'Enter') go(); }); input.focus();
  });
  pilot.locked = false;
  for (const id of ['btnAdd', 'btnExport', 'keyDate', 'caseName']) $(id).disabled = false;
}
async function checkAccess() {
  let cfg; try { const r = await fetch('./config.json'); if (!r.ok) return; cfg = await r.json(); } catch { return; }
  if (!cfg.gate) return;
  pilot.on = true; pilot.contact = cfg.contact || ''; pilot.sealed = !!cfg.sealed;
  if (cfg.mode === 'licence') return checkLicence(cfg);
  const q = new URLSearchParams(location.search);
  const lookup = async (code) => {
    const clean = code.trim().toUpperCase();
    if (!cfg.sealed) return cfg.invites[await sha256(clean)] || null;
    try {
      const base = await crypto.subtle.importKey('raw', new TextEncoder().encode(clean), 'PBKDF2', false, ['deriveBits']);
      const bits = new Uint8Array(await crypto.subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-256', salt: unb64(cfg.salt), iterations: cfg.iterations }, base, 512));
      const id = [...bits.slice(32, 40)].map((x) => x.toString(16).padStart(2, '0')).join(''); const e = cfg.invites[id]; if (!e) return null;
      const kek = await crypto.subtle.importKey('raw', bits.slice(0, 32), 'AES-GCM', false, ['decrypt']);
      const raw = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: unb64(e.iv) }, kek, unb64(e.wk));
      return { ...e, key: await crypto.subtle.importKey('raw', raw, 'AES-GCM', false, ['decrypt']) };
    } catch { return null; }
  };
  const accept = (code, entry) => { engineKey = entry.key || null; store.set('tracebook-invite', code.trim().toUpperCase()); pilot.expires = entry.expires; pilot.expired = entry.expires < today(); if (q.has('invite')) { q.delete('invite'); history.replaceState(null, '', location.pathname + (q.toString() ? '?' + q : '')); } };
  const first = q.get('invite') || store.get('tracebook-invite') || '';
  const entry = first ? await lookup(first) : null;
  if (entry) { accept(first, entry); return; }
  pilot.locked = true;
  for (const id of ['btnAdd', 'btnExport', 'keyDate', 'caseName']) $(id).disabled = true;
  await new Promise((resolve) => {
    const input = h('input', { id: 'inviteCode', autocomplete: 'off', size: 22, 'aria-describedby': 'inviteMsg' }); const msg = h('p', { id: 'inviteMsg', class: 'incomplete', role: 'alert' });
    const go = async () => { const e = input.value.trim() ? await lookup(input.value) : null; if (!e) { msg.textContent = 'That code was not recognised. Check the invitation email, or ask for a new code.'; input.focus(); return; } accept(input.value, e); resolve(); };
    $('main').replaceChildren(h('div', { class: 'start' }, h('h1', { text: 'This pilot is by invitation' }), h('p', { text: 'Enter the invitation code from your email. The code only opens the page: your statements are read on this computer and are never uploaded.' }),
      h('p', {}, h('label', { for: 'inviteCode', text: 'Invitation code ' }), input, ' ', h('button', { class: 'primary', text: 'Open Tracebook', onclick: go })), msg,
      pilot.contact && h('p', { class: 'mute', text: `No code? Write to ${pilot.contact}.` })));
    input.addEventListener('keydown', (e) => { if (e.key === 'Enter') go(); }); input.focus();
  });
  pilot.locked = false;
  for (const id of ['btnAdd', 'btnExport', 'keyDate', 'caseName']) $(id).disabled = false;
}
await checkAccess();
bindEngine(await loadEngine(engineKey));
await load();
analysis = state.statements.length ? buildCase(state.statements, { ...state.settings, keyDate: state.settings.keyDate || null }) : null;
render();
// ?sample opens the synthetic sample case directly (used for demos); ?tab=spending etc. picks the view
const qs = new URLSearchParams(location.search);
if (qs.has('sample') && !state.statements.length) await loadSample();
if (qs.get('tab') && analysis && TABS.some((t) => t[0] === qs.get('tab') && t[0] !== 'points')) go(qs.get('tab'));
window.__tracebook = { get sealed() { return pilot.sealed; }, state, ui, pilot, pilotReportText, get analysis() { return analysis; }, importFiles, VERSION }; // for checks from the console
