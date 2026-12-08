/**
 * 재고관리 API (Google Apps Script)
 * - 구글 시트에 붙여 넣고, setup() 을 한 번 실행한 뒤 "웹 앱"으로 배포하세요.
 * - 시트 탭: 매장 / 품목 / 기록  (열 순서를 바꾸지 마세요)
 */

const SHEET_STORES = '매장';
const SHEET_ITEMS = '품목';
const SHEET_LOG = '기록';

const STORE_HEADERS = ['매장이름', '코드번호'];
const ITEM_HEADERS = ['ID', '매장', '품목명', '카테고리', '단위', '현재수량', '최소재고', '적정재고', '거래처', '메모', '수정일시'];
const LOG_HEADERS = ['일시', '매장', '품목ID', '품목명', '구분', '변동수량', '변경후수량', '메모'];

const TOKEN_SECONDS = 21600;      // 로그인 유지 시간: 6시간 (Apps Script 캐시 최대치)
const MAX_FAILS = 5;              // 코드 연속 실패 허용 횟수
const LOCK_SECONDS = 600;         // 실패 초과 시 잠금 시간: 10분

const C = {}; ITEM_HEADERS.forEach((h, i) => C[h] = i); // 품목 열 번호

/* ---------- 최초 1회 실행 ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const stores = ensureSheet_(ss, SHEET_STORES, STORE_HEADERS);
  ensureSheet_(ss, SHEET_ITEMS, ITEM_HEADERS);
  ensureSheet_(ss, SHEET_LOG, LOG_HEADERS);
  stores.getRange('B:B').setNumberFormat('@'); // 코드번호 앞자리 0 유지
  if (stores.getLastRow() < 2) stores.appendRow(['샘플매장', '1234']);
  const def = ss.getSheetByName('시트1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sh;
}

/* ---------- 요청 처리 ---------- */
function doGet() {
  return json_({ ok: true, message: '재고관리 API가 작동 중입니다.' });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    if (req.action === 'login') return json_(login_(req.store, req.code));
    if (req.action === 'register') return json_(withLock_(() => register_(req.store, req.code)));

    const session = getSession_(req.token);
    if (!session) return json_({ ok: false, error: 'AUTH', message: '로그인이 만료됐어요. 다시 로그인해 주세요.' });
    const store = session.store;

    switch (req.action) {
      case 'items':      return json_({ ok: true, items: getItems_(store) });
      case 'saveItem':   return json_(withLock_(() => saveItem_(store, req.item || {})));
      case 'deleteItem': return json_(withLock_(() => deleteItem_(store, req.id)));
      case 'move':       return json_(withLock_(() => move_(store, req.id, req.type, req.qty, req.memo)));
      case 'logs':       return json_({ ok: true, logs: getLogs_(store, req.from, req.to) });
      case 'logout':     CacheService.getScriptCache().remove('tok_' + req.token); return json_({ ok: true });
      default:           return json_({ ok: false, message: '알 수 없는 요청입니다.' });
    }
  } catch (err) {
    return json_({ ok: false, error: 'SERVER', message: String(err && err.message || err) });
  }
}

/* ---------- 로그인 ---------- */
function login_(storeName, code) {
  const name = String(storeName || '').trim();
  const pass = String(code || '').trim();
  if (!name || !pass) return { ok: false, message: '매장이름과 코드번호를 입력해 주세요.' };

  const cache = CacheService.getScriptCache();
  const failKey = 'fail_' + name;
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= MAX_FAILS) return { ok: false, message: '시도가 너무 많아요. 10분 뒤에 다시 해 주세요.' };

  const rows = sheet_(SHEET_STORES).getDataRange().getValues().slice(1);
  const found = rows.find(r => String(r[0]).trim() === name);
  if (!found) return { ok: false, notFound: true, message: '등록되지 않은 매장이에요.' };
  if (String(found[1]).trim() !== pass) {
    cache.put(failKey, String(fails + 1), LOCK_SECONDS);
    return { ok: false, message: '코드번호가 맞지 않아요.' };
  }
  cache.remove(failKey);
  return issueToken_(name);
}

function register_(storeName, code) {
  const name = String(storeName || '').trim();
  const pass = String(code || '').trim();
  if (!name) return { ok: false, message: '매장이름을 입력해 주세요.' };
  if (name.length > 30) return { ok: false, message: '매장이름은 30자 이내로 해 주세요.' };
  if (/^[=+\-@']/.test(name)) return { ok: false, message: '매장이름은 =, +, -, @ 로 시작할 수 없어요.' };
  if (pass.length < 4 || pass.length > 20) return { ok: false, message: '코드번호는 4~20자로 정해 주세요.' };
  const sh = sheet_(SHEET_STORES);
  const exists = sh.getDataRange().getValues().slice(1).some(r => String(r[0]).trim() === name);
  if (exists) return { ok: false, message: '이미 있는 매장이름이에요. 다른 이름을 쓰거나 기존 코드로 로그인해 주세요.' };
  const rowNo = sh.getLastRow() + 1;
  sh.getRange(rowNo, 1, 1, 2).setNumberFormat('@').setValues([[name, pass]]); // 코드 앞자리 0 유지
  return issueToken_(name);
}

function issueToken_(name) {
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('tok_' + token, JSON.stringify({ store: name }), TOKEN_SECONDS);
  return { ok: true, token: token, store: name };
}

function getSession_(token) {
  if (!token) return null;
  const raw = CacheService.getScriptCache().get('tok_' + token);
  return raw ? JSON.parse(raw) : null;
}

/* ---------- 품목 ---------- */
function getItems_(store) {
  return sheet_(SHEET_ITEMS).getDataRange().getValues().slice(1)
    .filter(r => r[C['ID']] && String(r[C['매장']]) === store)
    .map(rowToItem_);
}

function rowToItem_(r) {
  return {
    id: String(r[C['ID']]),
    name: String(r[C['품목명']]),
    category: String(r[C['카테고리']] || ''),
    unit: String(r[C['단위']] || ''),
    qty: num_(r[C['현재수량']]),
    min: num_(r[C['최소재고']]),
    target: r[C['적정재고']] === '' ? '' : num_(r[C['적정재고']]),
    supplier: String(r[C['거래처']] || ''),
    memo: String(r[C['메모']] || ''),
  };
}

function saveItem_(store, item) {
  const sh = sheet_(SHEET_ITEMS);
  const name = clean_(item.name);
  if (!name) return { ok: false, message: '품목명을 입력해 주세요.' };

  const data = sh.getDataRange().getValues();
  const dup = data.slice(1).some(r => String(r[C['매장']]) === store && String(r[C['품목명']]) === name && String(r[C['ID']]) !== String(item.id || ''));
  if (dup) return { ok: false, message: '같은 이름의 품목이 이미 있어요.' };

  const fields = {
    '품목명': name,
    '카테고리': clean_(item.category),
    '단위': clean_(item.unit),
    '최소재고': num_(item.min),
    '적정재고': item.target === '' || item.target == null ? '' : num_(item.target),
    '거래처': clean_(item.supplier),
    '메모': clean_(item.memo),
    '수정일시': new Date(),
  };

  if (item.id) {
    const rowNo = findRow_(data, store, item.id);
    if (!rowNo) return { ok: false, message: '품목을 찾을 수 없어요. 새로고침해 주세요.' };
    const row = data[rowNo - 1].slice();
    Object.keys(fields).forEach(k => row[C[k]] = fields[k]);
    sh.getRange(rowNo, 1, 1, row.length).setValues([row]);
    return { ok: true, item: rowToItem_(row) };
  }

  const qty = Math.max(0, num_(item.qty));
  const row = new Array(ITEM_HEADERS.length).fill('');
  row[C['ID']] = 'I' + Date.now().toString(36) + Math.floor(Math.random() * 1296).toString(36);
  row[C['매장']] = store;
  row[C['현재수량']] = qty;
  Object.keys(fields).forEach(k => row[C[k]] = fields[k]);
  sh.appendRow(row);
  log_(store, row[C['ID']], name, '등록', qty, qty, '');
  return { ok: true, item: rowToItem_(row) };
}

function deleteItem_(store, id) {
  const sh = sheet_(SHEET_ITEMS);
  const data = sh.getDataRange().getValues();
  const rowNo = findRow_(data, store, id);
  if (!rowNo) return { ok: false, message: '품목을 찾을 수 없어요.' };
  const r = data[rowNo - 1];
  sh.deleteRow(rowNo);
  log_(store, id, r[C['품목명']], '삭제', 0, num_(r[C['현재수량']]), '');
  return { ok: true };
}

/* ---------- 입고 / 출고 / 실사 ---------- */
function move_(store, id, type, qty, memo) {
  if (['입고', '출고', '실사'].indexOf(type) < 0) return { ok: false, message: '잘못된 구분입니다.' };
  const q = num_(qty);
  if (q < 0 || (type !== '실사' && q === 0)) return { ok: false, message: '수량을 확인해 주세요.' };

  const sh = sheet_(SHEET_ITEMS);
  const data = sh.getDataRange().getValues();
  const rowNo = findRow_(data, store, id);
  if (!rowNo) return { ok: false, message: '품목을 찾을 수 없어요. 새로고침해 주세요.' };

  const row = data[rowNo - 1].slice();
  const cur = num_(row[C['현재수량']]);
  let next, delta;
  if (type === '입고') { next = cur + q; delta = q; }
  else if (type === '출고') {
    if (q > cur) return { ok: false, message: '현재 재고(' + cur + ')보다 많이 출고할 수 없어요.' };
    next = cur - q; delta = -q;
  } else { next = q; delta = q - cur; }
  next = round_(next); delta = round_(delta);

  row[C['현재수량']] = next;
  row[C['수정일시']] = new Date();
  sh.getRange(rowNo, 1, 1, row.length).setValues([row]);
  log_(store, id, row[C['품목명']], type, delta, next, clean_(memo));
  return { ok: true, item: rowToItem_(row) };
}

/* ---------- 기록 ---------- */
function log_(store, id, name, type, delta, after, memo) {
  sheet_(SHEET_LOG).appendRow([new Date(), store, id, name, type, delta, after, memo || '']);
}

function getLogs_(store, from, to) {
  const tz = Session.getScriptTimeZone();
  const f = from || '0000-00-00', t = to || '9999-99-99';
  const out = [];
  const rows = sheet_(SHEET_LOG).getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1 && out.length < 1000; i--) {
    const r = rows[i];
    if (String(r[1]) !== store || !(r[0] instanceof Date)) continue;
    const day = Utilities.formatDate(r[0], tz, 'yyyy-MM-dd');
    if (day < f || day > t) continue;
    out.push({
      time: Utilities.formatDate(r[0], tz, 'yyyy-MM-dd HH:mm'),
      id: String(r[2]), name: String(r[3]), type: String(r[4]),
      delta: num_(r[5]), after: num_(r[6]), memo: String(r[7] || ''),
    });
  }
  return out;
}

/* ---------- 도우미 ---------- */
function sheet_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('"' + name + '" 시트가 없어요. setup()을 먼저 실행해 주세요.');
  return sh;
}
function findRow_(data, store, id) {
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][C['ID']]) === String(id) && String(data[i][C['매장']]) === store) return i + 1;
  }
  return 0;
}
function num_(v) { const n = Number(v); return isFinite(n) ? n : 0; }
function round_(n) { return Math.round(n * 1000) / 1000; }
function clean_(v) {
  let s = String(v == null ? '' : v).trim().slice(0, 200);
  if (/^[=+\-@]/.test(s)) s = "'" + s; // 시트 수식으로 해석되지 않게
  return s;
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
