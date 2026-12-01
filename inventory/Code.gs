/**
 * מלאי הפלוגה – צד שרת (Google Apps Script)
 * מודבק בתוך הגיליון: הרחבות ← Apps Script. פריסה: Deploy ← New deployment ← Web app,
 * Execute as: Me, Who has access: Anyone.
 * גיליונות: "items" (פריטים) ו-"log" (יומן פעולות).
 */
const ITEM_COLS = ['id','room','sub','place','cat','name','detail','qty','state','note','updatedAt','updatedBy'];
const LOG_COLS  = ['ts','by','kind','itemId','itemName','delta','qtyAfter','from','to','note'];
// אופציונלי: קוד גישה. אם ממלאים כאן מילה, האפליקציה תבקש אותה פעם אחת.
const ACCESS_CODE = '';

function sheet_(name, cols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(cols); sh.setFrozenRows(1); }
  return sh;
}
function rows_(sh, cols) {
  const v = sh.getDataRange().getValues(); const head = v.shift() || [];
  const idx = cols.map(c => head.indexOf(c));
  return v.filter(r => r.join('') !== '').map((r, i) => {
    const o = { _row: i + 2 };
    cols.forEach((c, k) => { o[c] = idx[k] >= 0 ? r[idx[k]] : ''; });
    return o;
  });
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function clean_(it) {
  const o = {}; ITEM_COLS.forEach(c => o[c] = it[c]);
  o.qty = (it.qty === '' || it.qty === null || it.qty === undefined) ? null : Number(it.qty);
  return o;
}

function doGet(e) {
  if (ACCESS_CODE && (e.parameter.code || '') !== ACCESS_CODE) return out_({ ok: false, error: 'code' });
  const items = rows_(sheet_('items', ITEM_COLS), ITEM_COLS).map(clean_);
  const log = rows_(sheet_('log', LOG_COLS), LOG_COLS).slice(-200).reverse()
    .map(l => { delete l._row; l.ts = Number(l.ts) || 0; return l; });
  return out_({ ok: true, items, log, now: Date.now() });
}

function doPost(e) {
  let b; try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, error: 'bad_json' }); }
  if (ACCESS_CODE && (b.code || '') !== ACCESS_CODE) return out_({ ok: false, error: 'code' });
  const by = String(b.by || '').slice(0, 40) || 'לא ידוע';
  const note = String(b.note || '').slice(0, 200);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheet_('items', ITEM_COLS), lg = sheet_('log', LOG_COLS);
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const col = c => head.indexOf(c) + 1;
    const now = Date.now();
    const all = rows_(sh, ITEM_COLS);
    const it = all.find(r => String(r.id) === String(b.itemId));
    const log = (kind, extra) => lg.appendRow(LOG_COLS.map(c => ({ ts: now, by, kind, note, itemId: b.itemId || '', itemName: (it && it.name) || '', ...extra })[c] ?? ''));
    const setCells = (row, obj) => Object.keys(obj).forEach(k => { if (col(k) > 0) sh.getRange(row, col(k)).setValue(obj[k] === null ? '' : obj[k]); });

    if (b.kind === 'new') {
      const f = b.fields || {}; if (!f.name) return out_({ ok: false, error: 'no_name' });
      const id = 'n' + now.toString(36);
      const q = (f.qty === '' || f.qty === null || f.qty === undefined) ? '' : Math.max(0, Math.floor(f.qty));
      const rec = { id, room: f.room || '', sub: f.sub || '', place: f.place || '', cat: f.cat || 'אחר', name: f.name, detail: f.detail || '', qty: q, state: f.state || 'תקין', note: '', updatedAt: now, updatedBy: by };
      sh.appendRow(ITEM_COLS.map(c => rec[c]));
      log('new', { itemId: id, itemName: f.name, qtyAfter: q });
      return out_({ ok: true });
    }
    if (!it) return out_({ ok: false, error: 'not_found' });
    const cur = (it.qty === '' || it.qty === null) ? null : Number(it.qty);
    const n = Math.floor(Number(b.n));
    if (['take', 'ret', 'add', 'count'].includes(b.kind)) {
      if (!(n >= 0)) return out_({ ok: false, error: 'bad_number' });
      let after;
      if (b.kind === 'count') after = n;
      else if (cur === null) after = b.kind === 'take' ? null : n;
      else after = cur + (b.kind === 'take' ? -n : n);
      if (after !== null && after < 0) return out_({ ok: false, error: 'not_enough', qty: cur });
      setCells(it._row, { qty: after, updatedAt: now, updatedBy: by });
      log(b.kind, { delta: b.kind === 'count' ? '' : (b.kind === 'take' ? -n : n), qtyAfter: after === null ? '' : after });
      return out_({ ok: true });
    }
    if (b.kind === 'move' || b.kind === 'edit') {
      const f = b.fields || {}; const allowed = b.kind === 'move' ? ['room', 'sub', 'place'] : ['room', 'sub', 'place', 'cat', 'name', 'detail', 'state'];
      const upd = {}; allowed.forEach(k => { if (f[k] !== undefined) upd[k] = String(f[k]).slice(0, 120); });
      const from = [it.room, it.sub, it.place].filter(String).join(' · ');
      setCells(it._row, { ...upd, updatedAt: now, updatedBy: by });
      const to = [upd.room ?? it.room, upd.sub ?? it.sub, upd.place ?? it.place].filter(String).join(' · ');
      log(b.kind, b.kind === 'move' ? { from, to } : { itemName: upd.name || it.name });
      return out_({ ok: true });
    }
    if (b.kind === 'del') { sh.deleteRow(it._row); log('del', {}); return out_({ ok: true }); }
    return out_({ ok: false, error: 'bad_kind' });
  } finally { lock.releaseLock(); }
}
