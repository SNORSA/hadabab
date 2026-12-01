// מלאי הפלוגה - צד שרת, גרסה 2 (Google Apps Script). מדביקים בגיליון: תוספים > Apps Script.
// פריסה ראשונה: Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
// עדכון קוד: Deploy > Manage deployments > עיפרון > Version: New version > Deploy (הכתובת לא משתנה).
// קוד מנהל וקוד גישה: בגיליון "settings" (נוצר לבד). אין צורך לגעת בקוד.

const VERSION = 2;
const ITEM_COLS = ['id', 'room', 'sub', 'place', 'cat', 'name', 'detail', 'qty', 'min', 'state', 'holder', 'photo', 'note', 'updatedAt', 'updatedBy'];
const LOG_COLS = ['ts', 'by', 'kind', 'itemId', 'itemName', 'delta', 'qtyAfter', 'from', 'to', 'note'];
const LOAN_COLS = ['id', 'group', 'kitId', 'itemId', 'itemName', 'qty', 'who', 'due', 'out', 'back', 'by', 'note'];
const KIT_COLS = ['id', 'name', 'lines', 'note', 'updatedAt'];
const PLACE_COLS = ['key', 'photo', 'note'];
const SET_COLS = ['key', 'value', 'help'];
const PHOTO_FOLDER = 'מלאי הפלוגה - תמונות';

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name, cols) {
  let sh = ss_().getSheetByName(name);
  if (!sh) { sh = ss_().insertSheet(name); sh.appendRow(cols); sh.setFrozenRows(1); return sh; }
  const last = Math.max(sh.getLastColumn(), 1);
  const head = sh.getRange(1, 1, 1, last).getValues()[0];
  const missing = cols.filter(c => head.indexOf(c) < 0);
  if (missing.length) sh.getRange(1, last + 1, 1, missing.length).setValues([missing]);
  return sh;
}
function head_(sh) { return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]; }
function rows_(sh, cols) {
  const v = sh.getDataRange().getValues(); const head = v.shift() || [];
  const idx = cols.map(c => head.indexOf(c));
  const out = [];
  v.forEach((r, i) => {
    if (r.join('') === '') return;
    const o = { _row: i + 2 };
    cols.forEach((c, k) => { o[c] = idx[k] >= 0 ? r[idx[k]] : ''; });
    out.push(o);
  });
  return out;
}
function setCells_(sh, row, obj) {
  const head = head_(sh);
  Object.keys(obj).forEach(k => { const c = head.indexOf(k) + 1; if (c > 0) sh.getRange(row, c).setValue(obj[k] === null || obj[k] === undefined ? '' : obj[k]); });
}
function append_(sh, cols, obj) {
  const head = head_(sh);
  sh.appendRow(head.map(h => (cols.indexOf(h) >= 0 && obj[h] !== undefined && obj[h] !== null) ? obj[h] : ''));
}
function num_(v) { return (v === '' || v === null || v === undefined || isNaN(Number(v))) ? null : Number(v); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function settings_() {
  const sh = sheet_('settings', SET_COLS);
  const rows = rows_(sh, SET_COLS); const s = {};
  rows.forEach(r => s[r.key] = String(r.value));
  if (!('admin_pin' in s)) {
    s.admin_pin = String(Math.floor(1000 + Math.random() * 9000));
    sh.appendRow(['admin_pin', s.admin_pin, 'קוד מנהל: מאפשר למחוק פריטים ולערוך ערכות. אפשר לשנות כאן.']);
  }
  if (!('access_code' in s)) {
    s.access_code = '';
    sh.appendRow(['access_code', '', 'קוד גישה (לא חובה). אם ממלאים, צריך לשלוח לכולם קישור הזמנה חדש מהאפליקציה.']);
  }
  return s;
}
function item_(it) {
  const o = {}; ITEM_COLS.forEach(c => o[c] = it[c]);
  o.id = String(o.id); o.qty = num_(it.qty); o.min = num_(it.min);
  return o;
}

function doGet(e) {
  const s = settings_();
  if (s.access_code && (e.parameter.code || '') !== s.access_code) return out_({ ok: false, error: 'code' });
  const items = rows_(sheet_('items', ITEM_COLS), ITEM_COLS).map(item_);
  const log = rows_(sheet_('log', LOG_COLS), LOG_COLS).slice(-300).reverse().map(l => { delete l._row; l.ts = Number(l.ts) || 0; return l; });
  const loansAll = rows_(sheet_('loans', LOAN_COLS), LOAN_COLS).map(l => { delete l._row; l.qty = num_(l.qty); l.out = Number(l.out) || 0; l.back = Number(l.back) || 0; l.due = l.due instanceof Date ? Utilities.formatDate(l.due, 'Asia/Jerusalem', 'yyyy-MM-dd') : String(l.due || ''); return l; });
  const loans = loansAll.filter(l => !l.back).concat(loansAll.filter(l => l.back).slice(-60));
  const kits = rows_(sheet_('kits', KIT_COLS), KIT_COLS).map(k => { let lines = []; try { lines = JSON.parse(k.lines || '[]'); } catch (x) {} return { id: String(k.id), name: k.name, note: k.note, lines }; });
  const places = rows_(sheet_('places', PLACE_COLS), PLACE_COLS).map(p => ({ key: p.key, photo: p.photo, note: p.note }));
  return out_({ ok: true, v: VERSION, items, log, loans, kits, places, now: Date.now() });
}

function doPost(e) {
  let b; try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, error: 'bad_json' }); }
  const s = settings_();
  if (s.access_code && (b.code || '') !== s.access_code) return out_({ ok: false, error: 'code' });
  const isAdmin = !!s.admin_pin && String(b.pin || '') === s.admin_pin;
  if (b.kind === 'admin') return out_({ ok: isAdmin, error: isAdmin ? '' : 'pin' });
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try { return out_(handle_(b, isAdmin)); }
  catch (x) { return out_({ ok: false, error: 'server', message: String(x) }); }
  finally { lock.releaseLock(); }
}

function handle_(b, isAdmin) {
  const by = String(b.by || '').slice(0, 40) || 'לא ידוע';
  const note = String(b.note || '').slice(0, 200);
  const now = Date.now();
  const sh = sheet_('items', ITEM_COLS), lg = sheet_('log', LOG_COLS), ln = sheet_('loans', LOAN_COLS);
  const all = rows_(sh, ITEM_COLS);
  const find = id => all.find(r => String(r.id) === String(id));
  const log = (kind, it, extra) => append_(lg, LOG_COLS, Object.assign({ ts: now, by, kind, note, itemId: it ? it.id : '', itemName: it ? it.name : '' }, extra || {}));
  const qtyOf = it => num_(it.qty);
  const setQty = (it, after) => { setCells_(sh, it._row, { qty: after, updatedAt: now, updatedBy: by }); it.qty = after; };
  const N = v => Math.floor(Number(v));
  const fieldsOk = ['room', 'sub', 'place', 'cat', 'name', 'detail', 'min', 'state', 'holder', 'note'];

  switch (b.kind) {
    case 'new': {
      const f = b.fields || {}; if (!f.name) return { ok: false, error: 'no_name' };
      const id = 'n' + now.toString(36);
      const rec = { id, updatedAt: now, updatedBy: by, state: 'תקין', cat: 'אחר' };
      fieldsOk.forEach(k => { if (f[k] !== undefined && f[k] !== null && f[k] !== '') rec[k] = String(f[k]).slice(0, 160); });
      rec.qty = num_(f.qty) === null ? '' : Math.max(0, N(f.qty));
      if (rec.min !== undefined) rec.min = num_(rec.min) === null ? '' : N(rec.min);
      append_(sh, ITEM_COLS, rec);
      log('new', rec, { qtyAfter: rec.qty });
      return { ok: true, id };
    }
    case 'take': case 'ret': case 'add': case 'count': {
      const it = find(b.itemId); if (!it) return { ok: false, error: 'not_found' };
      const n = N(b.n); if (!(n >= 0)) return { ok: false, error: 'bad_number' };
      const cur = qtyOf(it); let after;
      if (b.kind === 'count') after = n;
      else if (cur === null) after = b.kind === 'take' ? null : n;
      else after = cur + (b.kind === 'take' ? -n : n);
      if (after !== null && after < 0) return { ok: false, error: 'not_enough', qty: cur };
      setQty(it, after);
      log(b.kind, it, { delta: b.kind === 'count' ? '' : (b.kind === 'take' ? -n : n), qtyAfter: after === null ? '' : after });
      return { ok: true };
    }
    case 'countBatch': {
      const changes = [];
      (b.counts || []).forEach(c => {
        const it = find(c.itemId); const n = N(c.n); if (!it || !(n >= 0)) return;
        const cur = qtyOf(it); if (cur === n) return;
        setQty(it, n); changes.push({ itemId: it.id, name: it.name, before: cur, after: n });
        log('count', it, { qtyAfter: n, from: cur === null ? 'לא נספר' : String(cur) });
      });
      return { ok: true, changes };
    }
    case 'loanOut': {
      const lines = b.lines || [{ itemId: b.itemId, n: b.n }];
      const who = String(b.who || by).slice(0, 40), due = String(b.due || '').slice(0, 10);
      const problems = [];
      lines.forEach(l => { const it = find(l.itemId); const n = N(l.n); if (!it || !(n > 0)) { problems.push({ itemId: l.itemId, error: 'not_found' }); return; } const cur = qtyOf(it); if (cur !== null && cur < n) problems.push({ itemId: it.id, name: it.name, have: cur, need: n }); });
      if (problems.length && !b.force) return { ok: false, error: 'not_enough_kit', problems };
      const group = 'g' + now.toString(36);
      lines.forEach(l => {
        const it = find(l.itemId); const n = N(l.n); if (!it || !(n > 0)) return;
        const cur = qtyOf(it); const give = cur === null ? n : Math.min(n, cur); if (give <= 0) return;
        if (cur !== null) setQty(it, cur - give);
        append_(ln, LOAN_COLS, { id: 'l' + now.toString(36) + Math.random().toString(36).slice(2, 5), group, kitId: b.kitId || '', itemId: it.id, itemName: it.name, qty: give, who, due, out: now, by, note });
        log('loan', it, { delta: -give, qtyAfter: cur === null ? '' : cur - give, to: who + (due ? ' עד ' + due : '') });
      });
      return { ok: true, group };
    }
    case 'loanBack': {
      const loans = rows_(ln, LOAN_COLS).filter(l => !l.back && ((b.loanId && l.id === b.loanId) || (b.group && l.group === b.group)));
      if (!loans.length) return { ok: false, error: 'not_found' };
      loans.forEach(l => {
        setCells_(ln, l._row, { back: now });
        const it = find(l.itemId); if (!it) return;
        const cur = qtyOf(it); const q = num_(l.qty) || 0;
        if (cur !== null) setQty(it, cur + q);
        log('back', it, { delta: q, qtyAfter: cur === null ? '' : cur + q, from: l.who });
      });
      return { ok: true };
    }
    case 'move': case 'edit': {
      const it = find(b.itemId); if (!it) return { ok: false, error: 'not_found' };
      const f = b.fields || {}; const allowed = b.kind === 'move' ? ['room', 'sub', 'place'] : fieldsOk;
      const upd = {}; allowed.forEach(k => { if (f[k] !== undefined) upd[k] = k === 'min' ? (num_(f[k]) === null ? '' : N(f[k])) : String(f[k]).slice(0, 160); });
      const from = [it.room, it.sub, it.place].filter(String).join(' · ');
      setCells_(sh, it._row, Object.assign({}, upd, { updatedAt: now, updatedBy: by }));
      const to = [upd.room !== undefined ? upd.room : it.room, upd.sub !== undefined ? upd.sub : it.sub, upd.place !== undefined ? upd.place : it.place].filter(String).join(' · ');
      log(b.kind, { id: it.id, name: upd.name || it.name }, b.kind === 'move' ? { from, to } : {});
      return { ok: true };
    }
    case 'del': {
      if (!isAdmin) return { ok: false, error: 'pin' };
      const it = find(b.itemId); if (!it) return { ok: false, error: 'not_found' };
      sh.deleteRow(it._row); log('del', it, {});
      return { ok: true };
    }
    case 'kitSave': {
      if (!isAdmin) return { ok: false, error: 'pin' };
      const k = b.kit || {}; if (!k.name) return { ok: false, error: 'no_name' };
      const ks = sheet_('kits', KIT_COLS); const lines = JSON.stringify((k.lines || []).filter(l => l.itemId && N(l.n) > 0).map(l => ({ itemId: String(l.itemId), n: N(l.n) })));
      const ex = k.id && rows_(ks, KIT_COLS).find(r => String(r.id) === String(k.id));
      if (ex) setCells_(ks, ex._row, { name: k.name, lines, note: k.note || '', updatedAt: now });
      else append_(ks, KIT_COLS, { id: 'k' + now.toString(36), name: String(k.name).slice(0, 80), lines, note: k.note || '', updatedAt: now });
      log('kit', null, { itemName: k.name });
      return { ok: true };
    }
    case 'kitDel': {
      if (!isAdmin) return { ok: false, error: 'pin' };
      const ks = sheet_('kits', KIT_COLS); const ex = rows_(ks, KIT_COLS).find(r => String(r.id) === String(b.kitId));
      if (ex) ks.deleteRow(ex._row);
      return { ok: true };
    }
    case 'photo': {
      const data = String(b.data || ''); if (!data || data.length > 4000000) return { ok: false, error: 'bad_photo' };
      const it = b.itemId ? find(b.itemId) : null;
      if (b.itemId && !it) return { ok: false, error: 'not_found' };
      const it2 = DriveApp.getFoldersByName(PHOTO_FOLDER); const folder = it2.hasNext() ? it2.next() : DriveApp.createFolder(PHOTO_FOLDER);
      const blob = Utilities.newBlob(Utilities.base64Decode(data), 'image/jpeg', (it ? it.name : b.placeKey) + '-' + now + '.jpg');
      const file = folder.createFile(blob); file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      if (it) { setCells_(sh, it._row, { photo: file.getId(), updatedAt: now, updatedBy: by }); log('photo', it, {}); }
      else {
        const ps = sheet_('places', PLACE_COLS); const ex = rows_(ps, PLACE_COLS).find(p => p.key === b.placeKey);
        if (ex) setCells_(ps, ex._row, { photo: file.getId() }); else append_(ps, PLACE_COLS, { key: String(b.placeKey).slice(0, 200), photo: file.getId() });
        log('photo', null, { itemName: b.placeKey });
      }
      return { ok: true, photo: file.getId() };
    }
  }
  return { ok: false, error: 'bad_kind' };
}
