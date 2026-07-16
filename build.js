#!/usr/bin/env node
/*
 * build.js — Procurement Tracker builder (auto-configuring)
 * -------------------------------------------------------------
 * Reads the newest .xlsx in THIS folder, auto-detects each column's
 * type / filter / lifecycle stage, compresses everything, and injects
 * it into template.html to produce a single self-contained file:
 *
 *     Procurement_Tracker.html
 *
 * That output file has NO dependencies and works offline by
 * double-clicking it. Only THIS build step needs node_modules.
 *
 * Weekly use:  drop your fresh export (.xlsx) into this folder, then
 *              run  `npm run build`  (or double-click Build Tracker.command)
 *
 * You normally DON'T need to edit anything. To fine-tune, use the
 * small CONFIG block below (exclude columns, choose table columns,
 * rename labels, or force a column's stage/type).
 * -------------------------------------------------------------
 */

const XLSX = require('xlsx');
const fs = require('fs');
const zlib = require('zlib');
const path = require('path');
const crypto = require('crypto');

// ============================ CONFIG =======================================
const CONFIG = {
  // Explicit source file (leave null to auto-pick the NEWEST .xlsx in this folder)
  source: null,
  // Explicit sheet name (leave null to auto-pick the sheet with the most rows)
  sheet: null,

  // ONLY these columns are kept, in this order (exact header text). This is your
  // "required" list. Anything not here is dropped. Add/remove lines to adjust.
  // (Empty or single-value columns are dropped automatically even if listed.)
  include: [
    // ---- PR / Indent ----
    'Indent No.', 'Indent Status', 'Item No.', 'Description', 'PR Buyer',
    'Unit Requested Date', 'PR Approved in  Navision', 'PR Received in Delhi',
    'Indent Qty.', 'Uom', 'Factory Code', 'Indent Raised By Name',
    // ---- Purchase Order ----
    'PO Buyer', 'PO Number', 'PO Connectivity No', 'Buy-from Vendor Name',
    'Pending With', 'PO_Pending for Supply Status', 'PO Status.Delivery as per PO',
    'PO Released Date', 'Direct PO Unit Price', 'Import/India PO',
    // ---- Warehouse ----
    'Actual Receipt Date', 'Material Readiness Date',
    'PO Status.Material Dispatch Date', 'PO Status.Material Inward Date.1',
    // ---- Shipment / Logistics ----
    'Shipping.Shipping Status', 'BL / AWB No.', 'File No.', 'BL Date',
    'Vessel Name/Flight', 'Export Inv Date', 'Container No.', 'ETA', 'ETD',
    'OL_Del_location', 'Send Approval NFA Date', 'Export Invoice No.', 'OL_Status',
    // ---- listed as required but empty/single-value in this file (auto-dropped) ----
    'Form M Requisition Date', 'Form M Received Date',
  ],

  // Columns to always drop (used only when `include` is empty). Empty/constant cols drop automatically.
  exclude: [],

  // Columns shown in the results TABLE, in this order (exact header text).
  // Full lifecycle left-to-right: PR -> PO -> Shipping/Logistics -> Material Receipt (Warehouse).
  // Anything not shown here still appears in the row-detail panel. Missing names are ignored.
  tableColumns: [
    // ---- PR / Indent ----
    'Indent No.', 'Indent Status', 'Item No.', 'Description', 'PR Buyer',
    'Unit Requested Date', 'PR Approved in  Navision', 'PR Received in Delhi',
    'Indent Qty.', 'Uom', 'Factory Code', 'Indent Raised By Name',
    // ---- Purchase Order ----
    'PO Buyer', 'PO Number', 'PO Connectivity No', 'Buy-from Vendor Name',
    'Pending With', 'PO_Pending for Supply Status', 'PO Status.Delivery as per PO',
    'PO Released Date', 'Direct PO Unit Price', 'Import/India PO',
    // ---- Shipping / Logistics ----
    'Shipping.Shipping Status', 'BL / AWB No.', 'File No.', 'BL Date',
    'Vessel Name/Flight', 'Export Inv Date', 'Container No.', 'ETA',
    'OL_Del_location', 'Send Approval NFA Date', 'Export Invoice No.', 'OL_Status',
    // ---- Material Receipt (Warehouse) ----
    'Actual Receipt Date', 'Material Readiness Date',
    'PO Status.Material Dispatch Date', 'PO Status.Material Inward Date.1',
  ],

  // Optional friendly labels: { 'Header In Sheet': 'Nicer Name' }
  labels: {
    'Buy-from Vendor Name': 'Vendor',
    'Shipping.Shipping Status': 'Shipping Status',
    'PO_Pending for Supply Status': 'PO Pending (Supply Status)',
    'PO Status.Delivery as per PO': 'Delivery per PO',
    'PO Status.Material Inward Date.1': 'Material Inward',
    'PO Status.Material Dispatch Date': 'Material Dispatch',
    'PR Approved in  Navision': 'PR Approved (Navision)',
    'Indent Raised By Name': 'Raised By',
  },

  // Force a column into a stage or type (usually unnecessary): { 'Header': 'PR' } / { 'Header': 'date' }
  stageOverride: {},
  typeOverride: {},

  // Explicit filter (facet/slicer) control — wins over the auto-detection heuristic below.
  facetExclude: ['Uom'],   // never show a dropdown for these, even if auto-detection would
  facetForce: [],          // always show a dropdown for these, even if auto-detection would skip them

  facetCap: 200,       // a text column becomes a dropdown filter only if it has <= this many distinct values
  facetMinDistinct: 2, // ...and at least this many
  facetMinFill: 0.25,  // ...and is filled in at least 25% of rows (status/bucket columns are kept even if sparser)

  // Password protection: the whole embedded dataset is encrypted (AES-256-GCM, key
  // derived from the password via PBKDF2) so the file is unreadable without it —
  // not just a UI prompt. Prefer setting the password via an environment variable
  // (so the real password never sits in this file / never risks being committed):
  //   TRACKER_PASSWORD='your-password' npm run build
  // Falls back to the literal value below if the env var isn't set. Leave BOTH
  // empty/unset to ship the tracker unprotected (as before).
  password: '',
  pbkdf2Iterations: 250000,
};
// ===========================================================================

const TEMPLATE = path.join(__dirname, 'template.html');
const OUT = path.join(__dirname, 'Procurement_Tracker.html');
const LOGO = path.join(__dirname, 'assets', 'aig_logo.svg'); // swap this file to change the header/favicon logo
const PASSWORD = process.env.TRACKER_PASSWORD || CONFIG.password;

// ---- helpers --------------------------------------------------------------
const MON = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
function fmtDate(v){
  if (v instanceof Date && !isNaN(v.getTime())){
    const d = String(v.getUTCDate()).padStart(2,'0');           // UTC getters => matches Excel's displayed date
    return `${d}-${MON[v.getUTCMonth()]}-${v.getUTCFullYear()}`;
  }
  if (v == null || v === '') return '';
  return String(v).trim();
}
function toNum(v){
  if (v == null || v === '') return '';
  if (typeof v === 'number') return v;
  const n = Number(String(v).replace(/,/g,'').trim());
  return Number.isFinite(n) ? n : String(v).trim();
}
function isEmpty(v){ return v === null || v === undefined || v === ''; }
function human(b){ return b<1024?b+' B':b<1048576?(b/1024).toFixed(1)+' KB':(b/1048576).toFixed(2)+' MB'; }

function pickSource(){
  if (CONFIG.source) return path.isAbsolute(CONFIG.source) ? CONFIG.source : path.join(__dirname, CONFIG.source);
  const files = fs.readdirSync(__dirname)
    .filter(f => /\.xlsx$/i.test(f) && !f.startsWith('~$'))
    .map(f => ({ f, m: fs.statSync(path.join(__dirname, f)).mtimeMs }))
    .sort((a,b) => b.m - a.m);
  return files.length ? path.join(__dirname, files[0].f) : null;
}

// ---- stage inference (for grouping fields in the detail panel) ------------
function stageFor(header){
  if (CONFIG.stageOverride[header]) return CONFIG.stageOverride[header];
  const h = header.toLowerCase();
  if (/\bpr\b|indent|requested|navision|received in delhi|raised by|purpose|\buom\b|priority|item no|description|pms item|model|make|\bpart\b|manufacturer|drawing|specification|\bclass\b|sub class|new item|attention/.test(h)) return 'PR';
  if (/receipt|material readiness|inward|wh ageing|days from material/.test(h)) return 'WH';
  if (/\bbl\b|awb|shipment|shipping|vessel|container|\beta\b|\betd\b|export|ol_|customs|duty|tdo|assesment|eway|file no|dispatch/.test(h)) return 'SHIP';
  if (/\bpo\b|purchase|vendor|buyer|pending|supply status|released|delivery as per|pfi|form m|advance|payment|direct po|import\/india|\bpi\b|nfa/.test(h)) return 'PO';
  return 'META';
}

// ---------------------------------------------------------------------------
function main(){
  const SRC = pickSource();
  if (!SRC || !fs.existsSync(SRC)){
    console.error(`\n  ✗ No .xlsx file found in this folder.\n    Drop your export (e.g. Book1.xlsx) into:\n    ${__dirname}\n`);
    process.exit(1);
  }
  if (!fs.existsSync(TEMPLATE)){ console.error(`\n  ✗ Missing template.html next to build.js.\n`); process.exit(1); }

  console.log(`\n  Reading  ${SRC}`);
  const t0 = Date.now();
  const wb = XLSX.readFile(SRC, { cellDates: true, dense: true });

  // choose sheet
  let sheetName = CONFIG.sheet && wb.SheetNames.includes(CONFIG.sheet) ? CONFIG.sheet : null;
  if (!sheetName){
    let best = null, bestRows = -1;
    for (const n of wb.SheetNames){
      const ref = wb.Sheets[n] && wb.Sheets[n]['!ref'];
      const rows = ref ? XLSX.utils.decode_range(ref).e.r : 0;
      if (rows > bestRows){ bestRows = rows; best = n; }
    }
    sheetName = best;
  }
  console.log(`  Sheet    "${sheetName}"`);
  const ws = wb.Sheets[sheetName];
  // NOTE: blankrows:false has a truncation bug with some sparse large sheets in this
  // SheetJS version — it silently stops early instead of just skipping blank rows.
  // We read with blankrows included (default) and drop fully-blank rows ourselves below.
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });
  console.log(`  Parsed   ${aoa.length - 1} data rows in ${((Date.now()-t0)/1000).toFixed(1)}s`);

  const headers = (aoa[0] || []).map(h => (h == null ? '' : String(h).trim()));

  // ---- single pass: per-column stats (fill, distinct, type sampling) ------
  const N = headers.length;
  const st = headers.map(() => ({ filled: 0, distinct: new Set(), capped: false, samp: 0, dateN: 0, numN: 0 }));
  for (let r = 1; r < aoa.length; r++){
    const row = aoa[r]; if (!row) continue;
    for (let c = 0; c < N; c++){
      const v = row[c];
      if (isEmpty(v)) continue;
      const s = st[c]; s.filled++;
      if (s.samp < 500){
        s.samp++;
        if (v instanceof Date) s.dateN++;
        else if (typeof v === 'number') s.numN++;
        else { const t = String(v).trim(); if (t !== '' && !isNaN(Number(t.replace(/,/g,'')))) s.numN++; }
      }
      if (!s.capped){
        s.distinct.add(v instanceof Date ? +v : String(v));
        if (s.distinct.size > CONFIG.facetCap + 2) s.capped = true;
      }
    }
  }

  function inferType(c){
    if (CONFIG.typeOverride[headers[c]]) return CONFIG.typeOverride[headers[c]];
    const s = st[c]; if (!s.samp) return 'text';
    if (s.dateN / s.samp >= 0.7) return 'date';
    if (s.numN / s.samp >= 0.85) return 'num';
    return 'text';
  }

  // ---- decide which columns to keep + their roles -------------------------
  const excl = new Set(CONFIG.exclude);
  const dataRows = aoa.length - 1;
  const headerToSrc = new Map();
  headers.forEach((h, i) => { if (h && !headerToSrc.has(h)) headerToSrc.set(h, i); });

  const useInclude = CONFIG.include && CONFIG.include.length;
  const orderedKeys = useInclude ? CONFIG.include.slice() : headers.filter(Boolean);

  const cols = [];
  const dropped = [];
  const missing = [];
  for (const key of orderedKeys){
    if (!headerToSrc.has(key)) { missing.push(key); continue; }
    const c = headerToSrc.get(key);
    if (excl.has(key)) { dropped.push(key + ' [excluded]'); continue; }
    if (st[c].filled === 0) { dropped.push(key + ' [empty]'); continue; }
    if (!st[c].capped && st[c].distinct.size <= 1) { dropped.push(key + ' [constant]'); continue; }
    const type = inferType(c);
    const distinct = st[c].capped ? Infinity : st[c].distinct.size;
    const fillRatio = st[c].filled / dataRows;
    const bucketish = /bucket|status|ageing|aging|priorit|category|\btype\b/i.test(key);
    let facet = type === 'text' && distinct >= CONFIG.facetMinDistinct && distinct <= CONFIG.facetCap
                  && (fillRatio >= CONFIG.facetMinFill || bucketish);
    if (CONFIG.facetExclude.includes(key)) facet = false;
    if (CONFIG.facetForce.includes(key)) facet = true;
    cols.push({
      src: c,
      key,
      label: CONFIG.labels[key] || key,
      stage: stageFor(key),
      type,
      search: type === 'text',
      facet,
      table: false, // set below from CONFIG.tableColumns
    });
  }
  if (missing.length){
    console.warn(`\n  ! Listed in CONFIG.include but not found in the sheet (check exact spelling):`);
    missing.forEach(m => console.warn(`      - ${JSON.stringify(m)}`));
    console.warn('');
  }

  // table columns (in the configured order)
  const byKey = new Map(cols.map((c,i) => [c.key, i]));
  const tableOrder = [];
  for (const name of CONFIG.tableColumns){
    if (byKey.has(name)){ const i = byKey.get(name); cols[i].table = true; tableOrder.push(i); }
  }
  if (!tableOrder.length){ // fallback: first few text columns
    cols.forEach((c,i) => { if (c.type === 'text' && tableOrder.length < 8){ c.table = true; tableOrder.push(i); } });
  }

  // ---- build output rows (aligned to `cols`) ------------------------------
  const out = [];
  for (let r = 1; r < aoa.length; r++){
    const src = aoa[r]; if (!src) continue;
    const row = new Array(cols.length);
    let any = false;
    for (let k = 0; k < cols.length; k++){
      const c = cols[k]; const raw = src[c.src];
      let val;
      if (isEmpty(raw)) val = '';
      else if (c.type === 'date') val = fmtDate(raw);
      else if (c.type === 'num') val = toNum(raw);
      else val = (raw instanceof Date) ? fmtDate(raw) : String(raw).trim();
      row[k] = val;
      if (val !== '' && val != null) any = true;
    }
    if (any) out.push(row);
  }

  // ---- facet value lists --------------------------------------------------
  const facets = [];
  cols.forEach((c, ci) => {
    if (!c.facet) return;
    const set = new Set();
    for (const row of out){ const v = row[ci]; if (v !== '' && v != null) set.add(String(v)); }
    const values = Array.from(set).sort((a,b) => a.localeCompare(b, undefined, { numeric: true }));
    facets.push({ col: ci, values });
  });

  const payload = {
    meta: { generatedAt: new Date().toISOString(), rowCount: out.length, source: `${path.basename(SRC)} / ${sheetName}` },
    columns: cols.map(c => ({ label: c.label, stage: c.stage, type: c.type, search: c.search, facet: c.facet, table: c.table })),
    tableCols: tableOrder,
    rows: out,
    facets,
  };

  const json = JSON.stringify(payload);
  const gz = zlib.gzipSync(Buffer.from(json, 'utf8'), { level: 9 });

  const protectedBuild = !!PASSWORD;
  let dataB64, saltB64 = '', ivB64 = '', iterations = 0;
  if (protectedBuild){
    const salt = crypto.randomBytes(16);
    const iv = crypto.randomBytes(12);
    iterations = CONFIG.pbkdf2Iterations;
    const key = crypto.pbkdf2Sync(PASSWORD, salt, iterations, 32, 'sha256');
    const cipher = crypto.createCipheriv('aes-256-gcm', key, iv);
    const ciphertext = Buffer.concat([cipher.update(gz), cipher.final(), cipher.getAuthTag()]);
    dataB64 = ciphertext.toString('base64');
    saltB64 = salt.toString('base64');
    ivB64 = iv.toString('base64');
  } else {
    dataB64 = gz.toString('base64');
  }

  let html = fs.readFileSync(TEMPLATE, 'utf8');
  if (!html.includes('__DATA_B64__')){ console.error('  ✗ template.html missing __DATA_B64__ placeholder.'); process.exit(1); }
  let logoDataUri = '';
  if (fs.existsSync(LOGO)){
    const ext = path.extname(LOGO).slice(1).toLowerCase();
    const mime = ext === 'svg' ? 'image/svg+xml' : ext === 'png' ? 'image/png' : ext === 'jpg' || ext === 'jpeg' ? 'image/jpeg' : 'application/octet-stream';
    logoDataUri = `data:${mime};base64,${fs.readFileSync(LOGO).toString('base64')}`;
  } else {
    console.warn(`  ! Logo not found at ${LOGO} — header will show no logo image.`);
  }
  html = html
    .replace('__GENERATED_AT__', payload.meta.generatedAt)
    .replace('__ROW_COUNT__', String(payload.meta.rowCount))
    .replace(/__LOGO_DATA_URI__/g, () => logoDataUri)
    .replace('__PASSWORD_PROTECTED__', String(protectedBuild))
    .replace('__ENC_SALT__', saltB64)
    .replace('__ENC_IV__', ivB64)
    .replace('__ENC_ITER__', String(iterations))
    .replace('__DATA_B64__', () => dataB64);
  fs.writeFileSync(OUT, html);

  // ---- report -------------------------------------------------------------
  console.log(`\n  Columns kept  ${cols.length}   (dropped ${dropped.length})`);
  console.log(`  Table shows   ${tableOrder.map(i => cols[i].label).join(', ')}`);
  console.log(`  Filters       ${facets.map(f => cols[f.col].label + ' (' + f.values.length + ')').join(', ') || '(none)'}`);
  if (dropped.length) console.log(`  Dropped       ${dropped.join(', ')}`);
  console.log(`\n  ── Build complete ─────────────────────────────────────────`);
  console.log(`  Rows          ${out.length.toLocaleString()}`);
  console.log(`  JSON (raw)    ${human(json.length)}`);
  console.log(`  Gzipped       ${human(gz.length)}`);
  console.log(`  Password      ${protectedBuild ? `ENABLED  (AES-256-GCM, PBKDF2 x${iterations.toLocaleString()})` : 'disabled — data is NOT encrypted (set TRACKER_PASSWORD or CONFIG.password)'}`);
  const size = fs.statSync(OUT).size;
  console.log(`  Output HTML   ${human(size)}   ${size < 25*1048576 ? '✓ e-mailable' : '⚠ over 25 MB — trim columns via CONFIG.exclude'}`);
  console.log(`  Written to    ${OUT}`);
  console.log(`  ───────────────────────────────────────────────────────────\n`);
}

main();
