/**
 * Travel Splitter｜雲端多人自由行智慧分帳系統  v1.0.0
 * 後端：Google Apps Script（所有資料讀寫、權限驗證、帳務計算都在這裡完成）
 * 前端：Index.html（只能透過 google.script.run.api() 呼叫，不能直接碰 Google Sheets）
 */
const APP_VERSION = '1.0.0';
const SCHEMA_VERSION = 1;
const MAX_ACTIVE_MEMBERS = 8;
const MAX_RECEIPT_BYTES = 3 * 1024 * 1024;
const CATEGORIES = ['餐飲', '住宿', '交通', '門票', '購物', '娛樂', '其他'];
const CUR_DEC = { TWD: 0, JPY: 0, KRW: 0, USD: 2, EUR: 2, HKD: 2 }; // 各幣別小數位數，其他自訂幣別預設 2
const COLORS = ['#2f80ed', '#27ae9a', '#f2994a', '#eb5757', '#9b51e0', '#56a8d6', '#e0b341', '#6fcf97'];

// 資料表欄位（第一欄皆為唯一 ID；不使用列號當識別碼）
const SCHEMA = {
  Trips: ['tripId', 'tripName', 'destination', 'startDate', 'endDate', 'baseCurrency', 'description', 'ownerId', 'createdAt', 'updatedAt', 'status', 'version', 'needsReview'],
  Members: ['memberId', 'tripId', 'memberName', 'color', 'role', 'status', 'joinedAt', 'tokenHash', 'claimedAt'],
  Expenses: ['expenseId', 'tripId', 'title', 'category', 'expenseDate', 'expenseTime', 'amount', 'currency', 'exchangeRate', 'convertedAmount', 'payerId', 'splitType', 'note', 'receiptId', 'createdAt', 'updatedAt', 'createdBy', 'version', 'status'],
  ExpenseAllocations: ['allocationId', 'expenseId', 'tripId', 'memberId', 'allocatedAmount'],
  Settlements: ['settlementId', 'tripId', 'fromMemberId', 'toMemberId', 'amount', 'currency', 'status', 'paidAt', 'updatedAt', 'paidBy'],
  Receipts: ['receiptId', 'tripId', 'expenseId', 'driveFileId', 'fileName', 'mimeType', 'createdAt'],
  AuditLogs: ['logId', 'tripId', 'operatorId', 'action', 'targetId', 'createdAt', 'detail'],
  Invitations: ['invitationId', 'tripId', 'inviteCodeHash', 'role', 'expiresAt', 'status', 'createdAt']
};
const NUM_COLS = { amount: 1, exchangeRate: 1, convertedAmount: 1, allocatedAmount: 1, version: 1 };

// ───────────────────────── 網頁入口 ─────────────────────────
function doGet(e) {
  let join = '';
  if (e && e.parameter && e.parameter.join) join = String(e.parameter.join).replace(/[^A-Za-z0-9]/g, '').slice(0, 16).toUpperCase();
  const t = HtmlService.createTemplateFromFile('Index');
  t.joinCode = join;
  return t.evaluate()
    .setTitle('Travel Splitter 旅遊分帳')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// 前端唯一的呼叫入口
function api(action, payload) {
  _ss = null; _cache = {};
  try {
    const h = HANDLERS[action];
    if (!h) fail('BAD_REQUEST', '未知的操作');
    return { ok: true, data: h(payload || {}) };
  } catch (e) {
    if (e instanceof AppError) return { ok: false, code: e.code, message: e.message, extra: e.extra || null };
    console.error(e && e.stack ? e.stack : e);
    return { ok: false, code: 'SERVER', message: '伺服器發生錯誤，請稍後再試（' + String((e && e.message) || e).slice(0, 80) + '）' };
  }
}

// ───────────────────────── 初始化 ─────────────────────────
/** 第一次部署前，請在編輯器手動執行一次。會建立資料庫試算表、收據資料夾與必要的 Script Properties。 */
function setup() {
  const p = PropertiesService.getScriptProperties();
  let ss = null;
  const id = p.getProperty('SPREADSHEET_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) { ss = SpreadsheetApp.create('Travel Splitter 資料庫（請勿分享）'); p.setProperty('SPREADSHEET_ID', ss.getId()); }
  Object.keys(SCHEMA).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const cols = SCHEMA[name];
    sh.getRange(1, 1, 1, cols.length).setValues([cols]);
    sh.setFrozenRows(1);
    cols.forEach(function (c, i) {
      if (!NUM_COLS[c]) sh.getRange(2, i + 1, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@');
    });
  });
  ['工作表1', 'Sheet1'].forEach(function (n) { const d = ss.getSheetByName(n); if (d && ss.getSheets().length > 1) ss.deleteSheet(d); });
  if (!p.getProperty('PEPPER')) p.setProperty('PEPPER', secret_() + secret_());
  if (!p.getProperty('CREATE_PASSCODE')) p.setProperty('CREATE_PASSCODE', genPass_());
  if (!p.getProperty('RECEIPT_FOLDER_ID')) p.setProperty('RECEIPT_FOLDER_ID', DriveApp.createFolder('TravelSplitter_收據（請勿分享）').getId());
  if (!p.getProperty('BACKUP_FOLDER_ID')) p.setProperty('BACKUP_FOLDER_ID', DriveApp.createFolder('TravelSplitter_備份').getId());
  Logger.log('✅ 初始化完成');
  Logger.log('資料庫試算表網址：' + ss.getUrl());
  Logger.log('「建立旅程密碼」= ' + p.getProperty('CREATE_PASSCODE') + '  （建立新旅程、還原備份、建立測試旅程時需要輸入；可在 專案設定 → 指令碼屬性 修改）');
  return ss.getUrl();
}

let _ss = null, _cache = {};
function ss_() {
  if (_ss) return _ss;
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SPREADSHEET_ID')) {
    const lock = LockService.getScriptLock(); lock.waitLock(30000);
    try { if (!p.getProperty('SPREADSHEET_ID')) setup(); } finally { lock.releaseLock(); }
  }
  _ss = SpreadsheetApp.openById(p.getProperty('SPREADSHEET_ID'));
  return _ss;
}
function props_() { return PropertiesService.getScriptProperties(); }

// ───────────────────────── 錯誤與工具 ─────────────────────────
function AppError(code, message, extra) { this.code = code; this.message = message; this.extra = extra; }
function fail(code, message, extra) { throw new AppError(code, message, extra); }
function now_() { return new Date().toISOString(); }
function rid_(prefix) { return prefix + Utilities.getUuid().replace(/-/g, '').slice(0, 12); }
function secret_() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); }
function genPass_() { return String(parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) % 100000000).padStart(8, '0'); }
function inviteCode_() {
  const A = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789', h = Utilities.getUuid().replace(/-/g, '');
  let s = ''; for (let i = 0; i < 8; i++) s += A[parseInt(h.substr(i * 2, 2), 16) % A.length];
  return s;
}
function hex_(bytes) { return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join(''); }
function hmac_(s) { return hex_(Utilities.computeHmacSha256Signature(String(s), props_().getProperty('PEPPER'))); }
function throttle_(key, limit) {
  const n = Number(CacheService.getScriptCache().get(key) || 0);
  if (n >= limit) fail('THROTTLED', '嘗試次數過多，請 10 分鐘後再試');
}
function bump_(key) { const c = CacheService.getScriptCache(); c.put(key, String(Number(c.get(key) || 0) + 1), 600); }
function str_(v, max, label, required) {
  const s = String(v === undefined || v === null ? '' : v).trim();
  if (required && !s) fail('VALIDATION', '請輸入' + label);
  if (s.length > max) fail('VALIDATION', label + '不可超過 ' + max + ' 字');
  return s;
}
function validDate_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(s) && !isNaN(new Date(s + 'T00:00:00Z')) && new Date(s + 'T00:00:00Z').toISOString().slice(0, 10) === s; }
function uniq_(a) { return a.filter(function (x, i) { return a.indexOf(x) === i; }); }

// ───────────────────────── 金額運算（全部用整數最小單位 + 精確長除法，避免浮點誤差） ─────────────────────────
function curDec_(cur) { return CUR_DEC[cur] !== undefined ? CUR_DEC[cur] : 2; }
function fromMinor_(m, d) { return m / Math.pow(10, d); }
function toMinor_(v, d) { return Math.round(Number(v) * Math.pow(10, d)); }
function parseMinor_(s, dec, label) {
  s = String(s === undefined || s === null ? '' : s).trim().replace(/,/g, '');
  const re = new RegExp('^(\\d{1,9})' + (dec > 0 ? '(?:\\.(\\d{1,' + dec + '}))?' : '') + '$');
  const m = re.exec(s);
  if (!m) fail('VALIDATION', label + '格式不正確（只能輸入數字，最多 ' + dec + ' 位小數）');
  return Number(m[1]) * Math.pow(10, dec) + (dec > 0 ? Number((m[2] || '').padEnd(dec, '0')) : 0);
}
function parseRate_(s) {
  s = String(s === undefined || s === null ? '' : s).trim();
  const m = /^(\d{1,6})(?:\.(\d{1,6}))?$/.exec(s);
  if (!m) fail('VALIDATION', '匯率格式不正確（正數，最多 6 位小數）');
  const micro = Number(m[1]) * 1000000 + Number((m[2] || '').padEnd(6, '0'));
  if (micro <= 0) fail('VALIDATION', '匯率必須大於 0');
  return micro;
}
// 精確「a × b ÷ c」：不使用大整數語法（Apps Script 解析器不支援），以十進位逐位長除法計算，回傳 {q: 商, r: 餘數}
// 條件：a、c 為不超過 5e14 的非負整數（c > 0），b 為非負整數
function mulDiv_(a, b, c) {
  let q = 0, r = 0;
  const digits = String(b);
  for (let i = 0; i < digits.length; i++) {
    const t = r * 10 + a * (digits.charCodeAt(i) - 48);
    r = t % c;
    q = q * 10 + (t - r) / c;
    if (q > 1e14) fail('VALIDATION', '金額換算後過大，請檢查金額與匯率');
  }
  return { q: q, r: r };
}
// 結算金額 = 消費金額 × 匯率（四捨五入到結算幣別最小單位）
function convertMinor_(amtMinor, rateMicro, curDec, baseDec) {
  const res = mulDiv_(amtMinor, rateMicro * Math.pow(10, baseDec), Math.pow(10, curDec) * 1000000);
  const c = Math.pow(10, curDec) * 1000000;
  return res.q + (res.r * 2 >= c ? 1 : 0);
}
// 最大餘數法：依權重分配 total，保證總和精確等於 total，無尾差
function distribute_(total, weights) {
  const S = weights.reduce(function (a, b) { return a + b; }, 0);
  if (S <= 0) fail('VALIDATION', '分攤權重不可為 0');
  const base = [], rem = [];
  weights.forEach(function (w) { const x = mulDiv_(w, total, S); base.push(x.q); rem.push(x.r); });
  const left = total - base.reduce(function (a, b) { return a + b; }, 0);
  const idx = weights.map(function (_, i) { return i; }).sort(function (a, b) { return rem[a] === rem[b] ? a - b : (rem[a] > rem[b] ? -1 : 1); });
  const out = base.slice();
  for (let j = 0; j < left; j++) out[idx[j]] += 1;
  return out;
}

// 最佳化轉帳：把所有人分成「最多個」互不相干的零和小組（bitmask DP，精確解），每組 k 人只需 k-1 筆
function optimize_(items) {
  items = items.filter(function (x) { return x.amt !== 0; }).sort(function (a, b) { return a.id < b.id ? -1 : 1; });
  const n = items.length;
  if (!n) return [];
  let groups;
  if (n <= 16) {
    const N = 1 << n, sum = new Float64Array(N), dp = new Int16Array(N), par = new Int8Array(N);
    for (let mask = 1; mask < N; mask++) {
      const low = 31 - Math.clz32(mask & -mask);
      sum[mask] = sum[mask & (mask - 1)] + items[low].amt;
      let best = -1, bi = 0;
      for (let i = 0; i < n; i++) if (mask & (1 << i)) { const v = dp[mask ^ (1 << i)]; if (v > best) { best = v; bi = i; } }
      dp[mask] = best + (sum[mask] === 0 ? 1 : 0); par[mask] = bi;
    }
    let mask = N - 1; const order = [];
    while (mask) { const i = par[mask]; order.push(i); mask ^= (1 << i); }
    order.reverse();
    groups = []; let cur = [], s = 0;
    order.forEach(function (i) { cur.push(items[i]); s += items[i].amt; if (s === 0) { groups.push(cur); cur = []; } });
    if (cur.length) groups.push(cur);
  } else groups = [items]; // 備援：超過 16 人（含已停用成員）改用單一群組貪婪配對
  const out = [];
  const cmp = function (a, b) { return b.amt - a.amt || (a.id < b.id ? -1 : 1); };
  groups.forEach(function (g) {
    const cr = g.filter(function (x) { return x.amt > 0; }).map(function (x) { return { id: x.id, amt: x.amt }; });
    const db = g.filter(function (x) { return x.amt < 0; }).map(function (x) { return { id: x.id, amt: -x.amt }; });
    while (cr.length && db.length) {
      cr.sort(cmp); db.sort(cmp);
      const c = cr[0], d = db[0], t = Math.min(c.amt, d.amt);
      out.push({ fromId: d.id, toId: c.id, amount: t });
      c.amt -= t; d.amt -= t;
      if (!c.amt) cr.shift();
      if (!d.amt) db.shift();
    }
  });
  return out;
}

function computeBalances_(trip, members, exps, allocs, pays) {
  const bd = curDec_(trip.baseCurrency), k = Math.pow(10, bd), m = {};
  members.forEach(function (x) { m[x.memberId] = { memberId: x.memberId, paid: 0, owed: 0, sent: 0, received: 0 }; });
  const ex = {};
  exps.forEach(function (e) { ex[e.expenseId] = e; if (m[e.payerId]) m[e.payerId].paid += Math.round(e.convertedAmount * k); });
  allocs.forEach(function (a) { if (ex[a.expenseId] && m[a.memberId]) m[a.memberId].owed += Math.round(a.allocatedAmount * k); });
  pays.forEach(function (s) {
    if (s.status === 'paid' && m[s.fromMemberId] && m[s.toMemberId]) { const a = Math.round(s.amount * k); m[s.fromMemberId].sent += a; m[s.toMemberId].received += a; }
  });
  const rows = Object.keys(m).map(function (id) { const r = m[id]; r.net = r.paid - r.owed; r.adj = r.net + r.sent - r.received; return r; });
  const total = rows.reduce(function (a, r) { return a + r.adj; }, 0);
  const plan = total === 0 ? optimize_(rows.map(function (r) { return { id: r.memberId, amt: r.adj }; })) : [];
  return { rows: rows, plan: plan, balanced: total === 0 };
}

// ───────────────────────── Google Sheets 存取層（批次讀寫） ─────────────────────────
function readAll_(name) {
  if (_cache[name]) return _cache[name];
  const sh = ss_().getSheetByName(name), cols = SCHEMA[name], last = sh.getLastRow();
  let rows = [];
  if (last > 1) {
    rows = sh.getRange(2, 1, last - 1, cols.length).getValues().filter(function (r) { return r[0] !== ''; }).map(function (r) {
      const o = {};
      cols.forEach(function (c, i) {
        let v = r[i];
        if (NUM_COLS[c]) v = v === '' ? 0 : Number(v);
        else if (v instanceof Date) v = v.toISOString();
        else v = (v === null || v === undefined) ? '' : String(v);
        o[c] = v;
      });
      return o;
    });
  }
  return (_cache[name] = rows);
}
function appendRows_(name, objs) {
  if (!objs.length) return;
  const sh = ss_().getSheetByName(name), cols = SCHEMA[name];
  const data = objs.map(function (o) { return cols.map(function (c) { return o[c] === undefined ? '' : o[c]; }); });
  const start = sh.getLastRow() + 1, need = start + data.length - 1;
  if (need > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows() + 100);
  sh.getRange(start, 1, data.length, cols.length).setValues(data);
  delete _cache[name];
}
function findRow_(sh, ci, value) {
  const last = sh.getLastRow(); if (last < 2) return -1;
  const ids = sh.getRange(2, ci + 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === value) return i + 2;
  return -1;
}
function updateById_(name, idCol, id, patch) {
  const sh = ss_().getSheetByName(name), cols = SCHEMA[name];
  const row = findRow_(sh, cols.indexOf(idCol), id);
  if (row < 0) fail('NOT_FOUND', '找不到資料（' + name + '）');
  const rng = sh.getRange(row, 1, 1, cols.length), cur = rng.getValues()[0];
  cols.forEach(function (c, j) { if (patch[c] !== undefined) cur[j] = patch[c]; });
  rng.setValues([cur]);
  delete _cache[name];
}
function deleteWhere_(name, col, value) {
  const sh = ss_().getSheetByName(name), cols = SCHEMA[name], last = sh.getLastRow();
  if (last < 2) return;
  const vals = sh.getRange(2, cols.indexOf(col) + 1, last - 1, 1).getValues(), rows = [];
  for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0]) === value) rows.push(i + 2);
  let i = 0;
  while (i < rows.length) { // rows 為由大到小，合併連續列一次刪除
    let j = i; while (j + 1 < rows.length && rows[j + 1] === rows[j] - 1) j++;
    sh.deleteRows(rows[j], j - i + 1); i = j + 1;
  }
  delete _cache[name];
}
function audit_(tripId, operatorId, action, targetId, detail) {
  appendRows_('AuditLogs', [{ logId: rid_('l_'), tripId: tripId, operatorId: operatorId, action: action, targetId: targetId || '', createdAt: now_(), detail: String(detail || '').slice(0, 300) }]);
}
function touch_(tripId, review, patch) {
  const t = readAll_('Trips').find(function (x) { return x.tripId === tripId; });
  const p = Object.assign({ updatedAt: now_(), version: t.version + 1 }, patch || {});
  if (review && readAll_('Settlements').some(function (s) { return s.tripId === tripId && s.status === 'paid'; })) p.needsReview = 'Y';
  updateById_('Trips', 'tripId', tripId, p);
}

// ───────────────────────── 鎖定、重複提交、驗證 ─────────────────────────
function dedupe_(rid) {
  if (rid && CacheService.getScriptCache().get('req_' + rid)) fail('DUPLICATE', '這個操作已經送出，請勿重複提交。請重新整理確認結果。');
}
function markDone_(rid) { if (rid) CacheService.getScriptCache().put('req_' + rid, '1', 600); }
function lock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) fail('BUSY', '系統忙碌中，請稍後再試一次');
  try { _cache = {}; return fn(); } finally { lock.releaseLock(); }
}
function auth_(token) {
  if (typeof token !== 'string' || token.indexOf('.') < 1) fail('AUTH', '登入資訊無效，請重新輸入個人金鑰');
  const i = token.indexOf('.'), mid = token.slice(0, i), sec = token.slice(i + 1);
  throttle_('f_' + mid, 20);
  const m = readAll_('Members').find(function (x) { return x.memberId === mid; });
  if (!m || !m.tokenHash || m.status !== 'active' || hmac_(sec) !== m.tokenHash) { if (m) bump_('f_' + mid); fail('AUTH', '金鑰錯誤或此成員已被停用'); }
  const trip = readAll_('Trips').find(function (t) { return t.tripId === m.tripId; });
  if (!trip) fail('AUTH', '找不到旅程');
  return { me: m, trip: trip };
}
function needAdmin_(ctx) { if (ctx.me.role !== 'admin') fail('FORBIDDEN', '此操作僅限管理者'); }
function writeOp_(p, fn, allowArchived) {
  return lock_(function () {
    const ctx = auth_(p.token);
    if (!allowArchived && ctx.trip.status === 'archived') fail('ARCHIVED', '此旅程已封存，僅供檢視');
    dedupe_(p.requestId);
    const res = fn(ctx);
    markDone_(p.requestId);
    return res;
  });
}
function openOp_(p, fn) { return lock_(function () { dedupe_(p.requestId); const r = fn(); markDone_(p.requestId); return r; }); }
function checkPass_(pass) {
  throttle_('f_pass', 10);
  const real = props_().getProperty('CREATE_PASSCODE');
  if (!real || String(pass || '') !== real) { bump_('f_pass'); fail('PASSCODE', '「建立旅程密碼」錯誤（請洽系統部署者）'); }
}

// ───────────────────────── 旅程 / 成員 / 邀請 ─────────────────────────
function newMember_(tripId, name, role, color, withToken) {
  const id = rid_('m_'), sec = withToken ? secret_() : '';
  const row = { memberId: id, tripId: tripId, memberName: name, color: color, role: role, status: 'active', joinedAt: now_(), tokenHash: withToken ? hmac_(sec) : '', claimedAt: withToken ? now_() : '' };
  appendRows_('Members', [row]);
  return { member: row, token: withToken ? id + '.' + sec : '' };
}
function pickColor_(tripId) {
  const used = readAll_('Members').filter(function (m) { return m.tripId === tripId; }).map(function (m) { return m.color; });
  return COLORS.find(function (c) { return used.indexOf(c) < 0; }) || COLORS[used.length % COLORS.length];
}
function checkTripFields_(t) {
  const out = {
    tripName: str_(t.tripName, 40, '旅程名稱', true), destination: str_(t.destination, 40, '目的地'),
    startDate: String(t.startDate || ''), endDate: String(t.endDate || ''), description: str_(t.description, 200, '說明')
  };
  if (out.startDate && !validDate_(out.startDate)) fail('VALIDATION', '出發日期格式不正確');
  if (out.endDate && !validDate_(out.endDate)) fail('VALIDATION', '回程日期格式不正確');
  if (out.startDate && out.endDate && out.endDate < out.startDate) fail('VALIDATION', '回程日期不可早於出發日期');
  return out;
}
function createTripCore_(t, adminName) {
  const f = checkTripFields_(t), cur = String(t.baseCurrency || 'TWD').toUpperCase();
  if (!/^[A-Z]{3,5}$/.test(cur)) fail('VALIDATION', '結算幣別格式不正確（3～5 個英文字母）');
  const tripId = rid_('t_'), nowS = now_();
  const r = newMember_(tripId, str_(adminName, 20, '你的暱稱', true), 'admin', COLORS[0], true);
  appendRows_('Trips', [Object.assign({ tripId: tripId, baseCurrency: cur, ownerId: r.member.memberId, createdAt: nowS, updatedAt: nowS, status: 'active', version: 1, needsReview: 'N' }, f)]);
  audit_(tripId, r.member.memberId, 'TRIP_CREATE', tripId, f.tripName);
  return { tripId: tripId, token: r.token, memberId: r.member.memberId };
}
function hCreateTrip_(p) {
  return openOp_(p, function () {
    checkPass_(p.passcode);
    const r = createTripCore_(p.trip || {}, p.memberName);
    return { token: r.token, tripId: r.tripId };
  });
}
function hUpdateTrip_(p) {
  return writeOp_(p, function (ctx) {
    needAdmin_(ctx);
    const t = p.trip || {}, f = checkTripFields_(t), patch = Object.assign({}, f);
    if (t.status === 'archived' || t.status === 'active') patch.status = t.status;
    if (t.baseCurrency && String(t.baseCurrency).toUpperCase() !== ctx.trip.baseCurrency) {
      if (readAll_('Expenses').some(function (e) { return e.tripId === ctx.trip.tripId && e.status === 'active'; })) fail('VALIDATION', '已有消費紀錄，無法更改結算幣別');
      const cur = String(t.baseCurrency).toUpperCase();
      if (!/^[A-Z]{3,5}$/.test(cur)) fail('VALIDATION', '結算幣別格式不正確');
      patch.baseCurrency = cur;
    }
    touch_(ctx.trip.tripId, false, patch);
    audit_(ctx.trip.tripId, ctx.me.memberId, 'TRIP_UPDATE', ctx.trip.tripId, JSON.stringify(patch).slice(0, 200));
    return { ok: true };
  }, true);
}
function hAddMember_(p) {
  return writeOp_(p, function (ctx) {
    needAdmin_(ctx);
    const tid = ctx.trip.tripId, name = str_(p.name, 20, '成員名稱', true);
    const ms = readAll_('Members').filter(function (m) { return m.tripId === tid; });
    if (ms.some(function (m) { return m.memberName.toLowerCase() === name.toLowerCase(); })) fail('VALIDATION', '成員名稱重複');
    if (ms.filter(function (m) { return m.status === 'active'; }).length >= MAX_ACTIVE_MEMBERS) fail('LIMIT', '每趟旅程最多 ' + MAX_ACTIVE_MEMBERS + ' 位啟用中的成員');
    const r = newMember_(tid, name, p.role === 'admin' ? 'admin' : 'member', /^#[0-9a-fA-F]{6}$/.test(p.color || '') ? p.color : pickColor_(tid), false);
    audit_(tid, ctx.me.memberId, 'MEMBER_ADD', r.member.memberId, name);
    touch_(tid, true);
    return { memberId: r.member.memberId };
  });
}
function hUpdateMember_(p) {
  return writeOp_(p, function (ctx) {
    needAdmin_(ctx);
    const tid = ctx.trip.tripId, ms = readAll_('Members').filter(function (m) { return m.tripId === tid; });
    const m = ms.find(function (x) { return x.memberId === p.memberId; });
    if (!m) fail('NOT_FOUND', '找不到成員');
    const patch = {};
    if (p.name !== undefined) {
      const name = str_(p.name, 20, '成員名稱', true);
      if (ms.some(function (x) { return x.memberId !== m.memberId && x.memberName.toLowerCase() === name.toLowerCase(); })) fail('VALIDATION', '成員名稱重複');
      patch.memberName = name;
    }
    if (p.color && /^#[0-9a-fA-F]{6}$/.test(p.color)) patch.color = p.color;
    const newRole = p.role === 'admin' || p.role === 'member' ? p.role : m.role;
    const newStatus = p.status === 'inactive' || p.status === 'active' ? p.status : m.status;
    const activeAdmins = ms.filter(function (x) { return x.status === 'active' && x.role === 'admin' && x.memberId !== m.memberId; }).length;
    if (m.status === 'active' && m.role === 'admin' && (newRole !== 'admin' || newStatus !== 'active') && activeAdmins === 0) fail('VALIDATION', '至少要保留一位啟用中的管理者');
    if (newStatus === 'active' && m.status !== 'active' && ms.filter(function (x) { return x.status === 'active'; }).length >= MAX_ACTIVE_MEMBERS) fail('LIMIT', '啟用中成員已達上限 ' + MAX_ACTIVE_MEMBERS + ' 人');
    patch.role = newRole; patch.status = newStatus;
    updateById_('Members', 'memberId', m.memberId, patch);
    audit_(tid, ctx.me.memberId, 'MEMBER_UPDATE', m.memberId, JSON.stringify(patch).slice(0, 200));
    touch_(tid, false);
    return { ok: true };
  });
}
function hResetKey_(p) {
  return writeOp_(p, function (ctx) {
    needAdmin_(ctx);
    const m = readAll_('Members').find(function (x) { return x.memberId === p.memberId && x.tripId === ctx.trip.tripId; });
    if (!m) fail('NOT_FOUND', '找不到成員');
    if (m.status !== 'active') fail('VALIDATION', '請先啟用此成員');
    const sec = secret_();
    updateById_('Members', 'memberId', m.memberId, { tokenHash: hmac_(sec), claimedAt: now_() });
    audit_(ctx.trip.tripId, ctx.me.memberId, 'KEY_RESET', m.memberId, m.memberName);
    touch_(ctx.trip.tripId, false);
    return { token: m.memberId + '.' + sec, memberName: m.memberName };
  });
}
function normCode_(c) { return String(c || '').replace(/[^A-Za-z0-9]/g, '').toUpperCase(); }
function invEffective_(i) { return i.status === 'active' && i.expiresAt < now_() ? 'expired' : i.status; }
function findInvite_(code) {
  throttle_('f_invite', 60);
  const h = hmac_('inv:' + normCode_(code));
  const inv = readAll_('Invitations').find(function (i) { return i.inviteCodeHash === h; });
  if (!inv || invEffective_(inv) !== 'active') { bump_('f_invite'); fail('INVITE', '邀請碼無效、已過期或已被取消'); }
  const trip = readAll_('Trips').find(function (t) { return t.tripId === inv.tripId; });
  if (!trip || trip.status === 'archived') fail('INVITE', '此旅程已封存，無法加入');
  return { inv: inv, trip: trip };
}
function hLookupInvite_(p) {
  const r = findInvite_(p.code);
  const ms = readAll_('Members').filter(function (m) { return m.tripId === r.trip.tripId; });
  return {
    tripName: r.trip.tripName, destination: r.trip.destination,
    unclaimed: ms.filter(function (m) { return m.status === 'active' && !m.tokenHash; }).map(function (m) { return { memberId: m.memberId, memberName: m.memberName }; }),
    slotsLeft: MAX_ACTIVE_MEMBERS - ms.filter(function (m) { return m.status === 'active'; }).length
  };
}
function hJoin_(p) {
  return openOp_(p, function () {
    _cache = {};
    const r = findInvite_(p.code), tid = r.trip.tripId;
    const ms = readAll_('Members').filter(function (m) { return m.tripId === tid; });
    let member, token;
    if (p.claimMemberId) {
      const m = ms.find(function (x) { return x.memberId === p.claimMemberId; });
      if (!m || m.status !== 'active' || m.tokenHash) fail('VALIDATION', '這個名字已被認領或不存在，請重新選擇');
      const sec = secret_();
      updateById_('Members', 'memberId', m.memberId, { tokenHash: hmac_(sec), claimedAt: now_() });
      member = m; token = m.memberId + '.' + sec;
    } else {
      const name = str_(p.newName, 20, '你的暱稱', true);
      if (ms.some(function (m) { return m.memberName.toLowerCase() === name.toLowerCase(); })) fail('VALIDATION', '此暱稱已存在，請換一個，或選擇「我是已建立的成員」');
      if (ms.filter(function (m) { return m.status === 'active'; }).length >= MAX_ACTIVE_MEMBERS) fail('LIMIT', '這趟旅程成員已滿 ' + MAX_ACTIVE_MEMBERS + ' 人');
      const nm = newMember_(tid, name, r.inv.role === 'admin' ? 'admin' : 'member', pickColor_(tid), true);
      member = nm.member; token = nm.token;
    }
    audit_(tid, member.memberId, 'MEMBER_JOIN', member.memberId, member.memberName);
    touch_(tid, true);
    return { token: token, tripName: r.trip.tripName, memberName: member.memberName };
  });
}
function hCreateInvite_(p) {
  return writeOp_(p, function (ctx) {
    needAdmin_(ctx);
    const days = Math.min(30, Math.max(1, parseInt(p.days, 10) || 7)), code = inviteCode_();
    const row = { invitationId: rid_('i_'), tripId: ctx.trip.tripId, inviteCodeHash: hmac_('inv:' + code), role: p.role === 'admin' ? 'admin' : 'member', expiresAt: new Date(Date.now() + days * 86400000).toISOString(), status: 'active', createdAt: now_() };
    appendRows_('Invitations', [row]);
    audit_(ctx.trip.tripId, ctx.me.memberId, 'INVITE_CREATE', row.invitationId, days + ' 天');
    return { invitationId: row.invitationId, code: code, expiresAt: row.expiresAt, role: row.role };
  }, true);
}
function hRevokeInvite_(p) {
  return writeOp_(p, function (ctx) {
    needAdmin_(ctx);
    const i = readAll_('Invitations').find(function (x) { return x.invitationId === p.invitationId && x.tripId === ctx.trip.tripId; });
    if (!i) fail('NOT_FOUND', '找不到邀請碼');
    updateById_('Invitations', 'invitationId', i.invitationId, { status: 'revoked' });
    audit_(ctx.trip.tripId, ctx.me.memberId, 'INVITE_REVOKE', i.invitationId, '');
    return { ok: true };
  }, true);
}
function hListInvites_(p) {
  const ctx = auth_(p.token); needAdmin_(ctx);
  return readAll_('Invitations').filter(function (i) { return i.tripId === ctx.trip.tripId; }).map(function (i) {
    return { invitationId: i.invitationId, role: i.role, expiresAt: i.expiresAt, status: invEffective_(i), createdAt: i.createdAt };
  }).reverse();
}

// ───────────────────────── 消費 ─────────────────────────
function normalizeExpense_(ctx, e, orig) {
  const t = ctx.trip, bd = curDec_(t.baseCurrency);
  const members = readAll_('Members').filter(function (m) { return m.tripId === t.tripId; });
  const byId = {}; members.forEach(function (m) { byId[m.memberId] = m; });
  const act = members.filter(function (m) { return m.status === 'active'; });
  const allow = {}; if (orig) { allow[orig.payerId] = 1; orig.allocIds.forEach(function (i) { allow[i] = 1; }); }
  const okM = function (id) { return byId[id] && (byId[id].status === 'active' || allow[id]); };
  const title = str_(e.title, 60, '消費名稱', true);
  if (CATEGORIES.indexOf(e.category) < 0) fail('VALIDATION', '請選擇消費類別');
  const date = String(e.date || ''); if (!validDate_(date)) fail('VALIDATION', '日期格式不正確');
  const time = e.time ? String(e.time) : '';
  if (time && !/^([01]\d|2[0-3]):[0-5]\d$/.test(time)) fail('VALIDATION', '時間格式不正確');
  const cur = String(e.currency || '').toUpperCase();
  if (!/^[A-Z]{3,5}$/.test(cur)) fail('VALIDATION', '幣別格式不正確（3～5 個英文字母）');
  const cd = curDec_(cur);
  const amountMinor = parseMinor_(e.amount, cd, '金額');
  if (amountMinor <= 0) fail('VALIDATION', '金額必須大於 0');
  const rateMicro = cur === t.baseCurrency ? 1000000 : parseRate_(e.rate);
  if (!okM(e.payerId)) fail('VALIDATION', '付款人無效或已停用');
  if (!orig && ctx.me.role !== 'admin' && e.payerId !== ctx.me.memberId) fail('FORBIDDEN', '一般成員新增消費時，付款人只能是自己；其他人付款的消費請交給管理者新增');
  const convMinor = convertMinor_(amountMinor, rateMicro, cd, bd);
  if (convMinor <= 0) fail('VALIDATION', '換算後的金額為 0，請檢查金額與匯率');
  const type = e.splitType; let ids, weights;
  if (type === 'equal') {
    ids = act.map(function (m) { return m.memberId; });
    if (orig) orig.allocIds.forEach(function (i) { if (byId[i] && ids.indexOf(i) < 0) ids.push(i); });
    weights = ids.map(function () { return 1; });
  } else if (type === 'selected') {
    ids = uniq_(Array.isArray(e.participants) ? e.participants : []);
    if (!ids.length) fail('VALIDATION', '請至少選擇一位分攤成員');
    ids.forEach(function (i) { if (!okM(i)) fail('VALIDATION', '分攤成員無效或已停用'); });
    weights = ids.map(function () { return 1; });
  } else if (type === 'personal') { ids = [e.payerId]; weights = [1]; }
  else if (type === 'custom') {
    const ca = e.customAmounts || {}; ids = []; weights = [];
    Object.keys(ca).forEach(function (id) {
      if (String(ca[id]).trim() === '') return;
      if (!okM(id)) fail('VALIDATION', '分攤成員無效或已停用');
      const w = parseMinor_(ca[id], cd, '分攤金額'); if (w > 0) { ids.push(id); weights.push(w); }
    });
    if (!ids.length) fail('VALIDATION', '請輸入各成員的分攤金額');
    const sum = weights.reduce(function (a, b) { return a + b; }, 0);
    if (sum !== amountMinor) fail('VALIDATION', '自訂分攤合計 ' + fromMinor_(sum, cd) + ' 與消費金額 ' + fromMinor_(amountMinor, cd) + ' 不符（差 ' + fromMinor_(amountMinor - sum, cd) + '）');
  } else fail('VALIDATION', '請選擇分帳方式');
  const pos = ids.map(function (id, i) { return { id: id, w: weights[i], o: members.findIndex(function (m) { return m.memberId === id; }) }; }).sort(function (a, b) { return a.o - b.o; });
  ids = pos.map(function (x) { return x.id; });
  const alloc = distribute_(convMinor, pos.map(function (x) { return x.w; }));
  return { title: title, category: e.category, date: date, time: time, cur: cur, cd: cd, bd: bd, amountMinor: amountMinor, rateMicro: rateMicro, convMinor: convMinor, payerId: e.payerId, splitType: type, note: str_(e.note, 200, '備註'), ids: ids, alloc: alloc };
}
function allocRows_(tid, eid, n) {
  return n.ids.map(function (mid, i) { return { allocationId: rid_('a_'), expenseId: eid, tripId: tid, memberId: mid, allocatedAmount: fromMinor_(n.alloc[i], n.bd) }; });
}
function uploadReceipt_(tripId, expenseId, r) {
  const m = /^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+\/=]+)$/.exec(String(r.dataUrl || ''));
  if (!m) fail('RECEIPT', '收據格式不支援（僅限 JPG / PNG / WebP）');
  const bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > MAX_RECEIPT_BYTES) fail('RECEIPT', '收據照片超過 3 MB 上限');
  const b = function (i) { return bytes[i] & 0xff; };
  const okMagic = (m[1] === 'image/jpeg' && b(0) === 0xff && b(1) === 0xd8) || (m[1] === 'image/png' && b(0) === 0x89 && b(1) === 0x50) || (m[1] === 'image/webp' && b(0) === 0x52 && b(1) === 0x49);
  if (!okMagic) fail('RECEIPT', '檔案內容與圖片格式不符');
  const ext = m[1] === 'image/png' ? 'png' : (m[1] === 'image/webp' ? 'webp' : 'jpg');
  const rid = rid_('r_');
  let file;
  try {
    const folder = DriveApp.getFolderById(props_().getProperty('RECEIPT_FOLDER_ID'));
    file = folder.createFile(Utilities.newBlob(bytes, m[1], tripId + '_' + expenseId + '_' + rid + '.' + ext));
  } catch (err) { fail('RECEIPT', '收據上傳到 Google Drive 失敗，消費未儲存，請稍後重試'); }
  return { file: file, row: { receiptId: rid, tripId: tripId, expenseId: expenseId, driveFileId: file.getId(), fileName: str_(r.fileName || ('receipt.' + ext), 80, '檔名'), mimeType: m[1], createdAt: now_() } };
}
function trash_(file) { try { file.setTrashed(true); } catch (e) { console.warn('trash failed'); } }
function expenseOut_(e, allocs, receipts) {
  const rc = e.receiptId ? receipts.find(function (r) { return r.receiptId === e.receiptId; }) : null;
  return {
    expenseId: e.expenseId, title: e.title, category: e.category, expenseDate: e.expenseDate, expenseTime: e.expenseTime, amount: e.amount, currency: e.currency,
    exchangeRate: e.exchangeRate, convertedAmount: e.convertedAmount, payerId: e.payerId, splitType: e.splitType, note: e.note, receiptId: e.receiptId,
    receiptName: rc ? rc.fileName : '', createdBy: e.createdBy, createdAt: e.createdAt, updatedAt: e.updatedAt, version: e.version,
    allocations: allocs.filter(function (a) { return a.expenseId === e.expenseId; }).map(function (a) { return { memberId: a.memberId, amount: a.allocatedAmount }; })
  };
}
function addExpense_(ctx, e) {
  const tid = ctx.trip.tripId, n = normalizeExpense_(ctx, e, null), id = rid_('e_'), nowS = now_();
  let rec = null;
  if (e.receipt && e.receipt.action === 'set') rec = uploadReceipt_(tid, id, e.receipt);
  try {
    appendRows_('ExpenseAllocations', allocRows_(tid, id, n));
    if (rec) appendRows_('Receipts', [rec.row]);
    appendRows_('Expenses', [{ expenseId: id, tripId: tid, title: n.title, category: n.category, expenseDate: n.date, expenseTime: n.time, amount: fromMinor_(n.amountMinor, n.cd), currency: n.cur, exchangeRate: n.rateMicro / 1e6, convertedAmount: fromMinor_(n.convMinor, n.bd), payerId: n.payerId, splitType: n.splitType, note: n.note, receiptId: rec ? rec.row.receiptId : '', createdAt: nowS, updatedAt: nowS, createdBy: ctx.me.memberId, version: 1, status: 'active' }]);
    audit_(tid, ctx.me.memberId, 'EXPENSE_ADD', id, n.title + ' ' + fromMinor_(n.amountMinor, n.cd) + ' ' + n.cur);
    touch_(tid, true);
  } catch (err) {
    try { deleteWhere_('ExpenseAllocations', 'expenseId', id); deleteWhere_('Expenses', 'expenseId', id); if (rec) deleteWhere_('Receipts', 'receiptId', rec.row.receiptId); } catch (x) { }
    if (rec) trash_(rec.file);
    if (err instanceof AppError) throw err;
    fail('WRITE', '寫入 Google Sheets 失敗，消費未儲存，請重試');
  }
  return { expenseId: id };
}
function updateExpense_(ctx, e) {
  const tid = ctx.trip.tripId;
  const cur = readAll_('Expenses').find(function (x) { return x.expenseId === e.expenseId && x.tripId === tid && x.status === 'active'; });
  if (!cur) fail('NOT_FOUND', '找不到這筆消費（可能已被其他成員刪除）');
  // 所有啟用中的成員都可編輯消費（刪除仍限管理者）；每次編輯都會在操作紀錄留下「誰改了什麼」
  const oldAllocs = readAll_('ExpenseAllocations').filter(function (a) { return a.expenseId === cur.expenseId; });
  if (Number(e.version) !== cur.version) fail('CONFLICT', '這筆消費剛剛已被其他成員修改，請重新讀取最新資料後再確認修改。', { latest: expenseOut_(cur, oldAllocs, readAll_('Receipts')) });
  const n = normalizeExpense_(ctx, e, { payerId: cur.payerId, allocIds: oldAllocs.map(function (a) { return a.memberId; }) });
  const act = e.receipt && e.receipt.action;
  let rec = null, receiptId = cur.receiptId;
  if (act === 'set') { rec = uploadReceipt_(tid, cur.expenseId, e.receipt); receiptId = rec.row.receiptId; } else if (act === 'remove') receiptId = '';
  try {
    deleteWhere_('ExpenseAllocations', 'expenseId', cur.expenseId);
    appendRows_('ExpenseAllocations', allocRows_(tid, cur.expenseId, n));
    if (rec) appendRows_('Receipts', [rec.row]);
    updateById_('Expenses', 'expenseId', cur.expenseId, { title: n.title, category: n.category, expenseDate: n.date, expenseTime: n.time, amount: fromMinor_(n.amountMinor, n.cd), currency: n.cur, exchangeRate: n.rateMicro / 1e6, convertedAmount: fromMinor_(n.convMinor, n.bd), payerId: n.payerId, splitType: n.splitType, note: n.note, receiptId: receiptId, updatedAt: now_(), version: cur.version + 1 });
    const nameOf = function (id) { const m = readAll_('Members').find(function (x) { return x.memberId === id; }); return m ? m.memberName : id; };
    let detail = n.title + '：' + cur.amount + ' ' + cur.currency + ' → ' + fromMinor_(n.amountMinor, n.cd) + ' ' + n.cur;
    if (cur.payerId !== n.payerId) detail += '；付款人 ' + nameOf(cur.payerId) + ' → ' + nameOf(n.payerId);
    if (cur.title !== n.title) detail += '；原名稱 ' + cur.title;
    audit_(tid, ctx.me.memberId, 'EXPENSE_EDIT', cur.expenseId, detail);
    touch_(tid, true);
  } catch (err) {
    try { deleteWhere_('ExpenseAllocations', 'expenseId', cur.expenseId); appendRows_('ExpenseAllocations', oldAllocs); if (rec) deleteWhere_('Receipts', 'receiptId', rec.row.receiptId); } catch (x) { }
    if (rec) trash_(rec.file);
    if (err instanceof AppError) throw err;
    fail('WRITE', '寫入 Google Sheets 失敗，已還原原本的資料，請重試');
  }
  if (cur.receiptId && (act === 'set' || act === 'remove')) {
    const old = readAll_('Receipts').find(function (r) { return r.receiptId === cur.receiptId; });
    if (old) { try { trash_(DriveApp.getFileById(old.driveFileId)); } catch (x) { } deleteWhere_('Receipts', 'receiptId', old.receiptId); }
  }
  return { expenseId: cur.expenseId, version: cur.version + 1 };
}
function hSaveExpense_(p) {
  return writeOp_(p, function (ctx) { const e = p.expense || {}; return e.expenseId ? updateExpense_(ctx, e) : addExpense_(ctx, e); });
}
function hDeleteExpense_(p) {
  return writeOp_(p, function (ctx) {
    needAdmin_(ctx);
    const tid = ctx.trip.tripId;
    const cur = readAll_('Expenses').find(function (x) { return x.expenseId === p.expenseId && x.tripId === tid && x.status === 'active'; });
    if (!cur) fail('NOT_FOUND', '找不到這筆消費（可能已被刪除）');
    if (Number(p.version) !== cur.version) fail('CONFLICT', '這筆消費剛剛已被其他成員修改，請重新讀取後再確認是否刪除。');
    updateById_('Expenses', 'expenseId', cur.expenseId, { status: 'deleted', updatedAt: now_(), version: cur.version + 1 });
    audit_(tid, ctx.me.memberId, 'EXPENSE_DELETE', cur.expenseId, cur.title + ' ' + cur.amount + ' ' + cur.currency);
    touch_(tid, true);
    return { ok: true };
  });
}
function hGetReceipt_(p) {
  const ctx = auth_(p.token);
  const r = readAll_('Receipts').find(function (x) { return x.receiptId === p.receiptId && x.tripId === ctx.trip.tripId; });
  if (!r) fail('NOT_FOUND', '找不到收據');
  let blob;
  try { blob = DriveApp.getFileById(r.driveFileId).getBlob(); } catch (e) { fail('RECEIPT', '收據檔案無法讀取（可能已被移除）'); }
  return { fileName: r.fileName, dataUrl: 'data:' + r.mimeType + ';base64,' + Utilities.base64Encode(blob.getBytes()) };
}

// ───────────────────────── 快照 / 同步 / 結算 ─────────────────────────
function snapshot_(ctx) {
  const t = ctx.trip, tid = t.tripId;
  const members = readAll_('Members').filter(function (m) { return m.tripId === tid; });
  const exps = readAll_('Expenses').filter(function (e) { return e.tripId === tid && e.status === 'active'; });
  const allocs = readAll_('ExpenseAllocations').filter(function (a) { return a.tripId === tid; });
  const rcs = readAll_('Receipts').filter(function (r) { return r.tripId === tid; });
  const pays = readAll_('Settlements').filter(function (s) { return s.tripId === tid; });
  const bd = curDec_(t.baseCurrency), k = Math.pow(10, bd);
  const bal = computeBalances_(t, members, exps, allocs, pays);
  const warnings = [];
  if (!bal.balanced) warnings.push('帳務加總異常（應收應付不相等），請檢查資料');
  exps.forEach(function (e) {
    const s = allocs.filter(function (a) { return a.expenseId === e.expenseId; }).reduce(function (a, x) { return a + Math.round(x.allocatedAmount * k); }, 0);
    if (s !== Math.round(e.convertedAmount * k)) warnings.push('消費「' + e.title + '」的分攤明細與金額不符');
  });
  const user = function (m) { return { memberId: m.memberId, memberName: m.memberName, color: m.color, role: m.role, status: m.status, joinedAt: m.joinedAt, claimed: !!m.tokenHash }; };
  return {
    me: { memberId: ctx.me.memberId, role: ctx.me.role, memberName: ctx.me.memberName },
    trip: { tripId: tid, tripName: t.tripName, destination: t.destination, startDate: t.startDate, endDate: t.endDate, baseCurrency: t.baseCurrency, description: t.description, status: t.status, version: t.version, updatedAt: t.updatedAt, needsReview: t.needsReview === 'Y', createdAt: t.createdAt },
    members: members.map(user),
    expenses: exps.map(function (e) { return expenseOut_(e, allocs, rcs); }).sort(function (a, b) { return (b.expenseDate + b.expenseTime + b.createdAt) < (a.expenseDate + a.expenseTime + a.createdAt) ? -1 : 1; }),
    balances: bal.rows.map(function (r) { return { memberId: r.memberId, paid: fromMinor_(r.paid, bd), owed: fromMinor_(r.owed, bd), net: fromMinor_(r.net, bd), sent: fromMinor_(r.sent, bd), received: fromMinor_(r.received, bd), adj: fromMinor_(r.adj, bd) }; }),
    plan: bal.plan.map(function (x) { return { fromId: x.fromId, toId: x.toId, amount: fromMinor_(x.amount, bd) }; }),
    payments: pays.filter(function (s) { return s.status !== 'void'; }).map(function (s) { return { settlementId: s.settlementId, fromMemberId: s.fromMemberId, toMemberId: s.toMemberId, amount: s.amount, currency: s.currency, status: s.status, paidAt: s.paidAt, paidBy: s.paidBy }; }).reverse(),
    warnings: warnings, serverTime: now_()
  };
}
function hSnapshot_(p) { return snapshot_(auth_(p.token)); }
function hVersion_(p) { const c = auth_(p.token); return { version: c.trip.version, updatedAt: c.trip.updatedAt, needsReview: c.trip.needsReview === 'Y' }; }
function hMarkPaid_(p) {
  return writeOp_(p, function (ctx) {
    const t = ctx.trip, tid = t.tripId, bd = curDec_(t.baseCurrency);
    if (t.needsReview === 'Y') fail('NEEDS_REVIEW', '帳務已變動，需先由管理者確認新的結算方案後才能標記付款');
    if (ctx.me.memberId !== p.fromId && ctx.me.role !== 'admin') fail('FORBIDDEN', '只能標記自己的付款（或由管理者代為標記）');
    const amt = parseMinor_(p.amount, bd, '金額');
    const members = readAll_('Members').filter(function (m) { return m.tripId === tid; });
    const exps = readAll_('Expenses').filter(function (e) { return e.tripId === tid && e.status === 'active'; });
    const allocs = readAll_('ExpenseAllocations').filter(function (a) { return a.tripId === tid; });
    const pays = readAll_('Settlements').filter(function (s) { return s.tripId === tid; });
    const bal = computeBalances_(t, members, exps, allocs, pays);
    if (!bal.plan.some(function (x) { return x.fromId === p.fromId && x.toId === p.toId && x.amount === amt; })) fail('PLAN_CHANGED', '結算方案已更新，這筆轉帳已不在目前方案中，請重新整理後再操作');
    const row = { settlementId: rid_('s_'), tripId: tid, fromMemberId: p.fromId, toMemberId: p.toId, amount: fromMinor_(amt, bd), currency: t.baseCurrency, status: 'paid', paidAt: now_(), updatedAt: now_(), paidBy: ctx.me.memberId };
    appendRows_('Settlements', [row]);
    audit_(tid, ctx.me.memberId, 'PAY_MARK', row.settlementId, p.fromId + '→' + p.toId + ' ' + row.amount);
    touch_(tid, false);
    return { settlementId: row.settlementId };
  });
}
function hVoidPayment_(p) {
  return writeOp_(p, function (ctx) {
    const s = readAll_('Settlements').find(function (x) { return x.settlementId === p.settlementId && x.tripId === ctx.trip.tripId && x.status === 'paid'; });
    if (!s) fail('NOT_FOUND', '找不到這筆付款紀錄');
    if (ctx.me.role !== 'admin' && s.paidBy !== ctx.me.memberId) fail('FORBIDDEN', '只有管理者或原標記人可以取消付款紀錄');
    updateById_('Settlements', 'settlementId', s.settlementId, { status: 'void', updatedAt: now_() });
    audit_(ctx.trip.tripId, ctx.me.memberId, 'PAY_VOID', s.settlementId, '');
    touch_(ctx.trip.tripId, false);
    return { ok: true };
  });
}
function hAckReview_(p) {
  return writeOp_(p, function (ctx) {
    needAdmin_(ctx);
    touch_(ctx.trip.tripId, false, { needsReview: 'N' });
    audit_(ctx.trip.tripId, ctx.me.memberId, 'REVIEW_ACK', ctx.trip.tripId, '管理者確認新的結算方案');
    return { ok: true };
  }, true);
}
function hListAudit_(p) {
  const ctx = auth_(p.token); needAdmin_(ctx);
  const names = {}; readAll_('Members').forEach(function (m) { names[m.memberId] = m.memberName; });
  return readAll_('AuditLogs').filter(function (l) { return l.tripId === ctx.trip.tripId; }).slice(-200).reverse().map(function (l) { return { createdAt: l.createdAt, operator: names[l.operatorId] || l.operatorId, action: l.action, detail: l.detail }; });
}

// ───────────────────────── 備份 / 匯入 / 匯出 ─────────────────────────
function hExportTrip_(p) {
  const ctx = auth_(p.token); needAdmin_(ctx);
  const tid = ctx.trip.tripId, f = function (n) { return readAll_(n).filter(function (r) { return r.tripId === tid; }); };
  const members = f('Members').map(function (m) { const c = Object.assign({}, m); delete c.tokenHash; delete c.claimedAt; return c; });
  const receipts = f('Receipts'), pkg = { trip: ctx.trip, members: members, expenses: f('Expenses'), allocations: f('ExpenseAllocations'), settlements: f('Settlements'), receipts: receipts };
  if (p.includeImages) {
    pkg.images = receipts.map(function (r) { try { return { receiptId: r.receiptId, mimeType: r.mimeType, base64: Utilities.base64Encode(DriveApp.getFileById(r.driveFileId).getBlob().getBytes()) }; } catch (e) { return null; } }).filter(Boolean);
  }
  audit_(tid, ctx.me.memberId, 'EXPORT', tid, p.includeImages ? '含收據圖片' : '');
  return { app: 'TravelSplitter', schemaVersion: SCHEMA_VERSION, exportedAt: now_(), appVersion: APP_VERSION, trips: [pkg] };
}
function validateImport_(obj) {
  const issues = [], warns = [], summaries = [];
  if (!obj || obj.app !== 'TravelSplitter') issues.push('這不是 Travel Splitter 匯出的備份檔');
  else if (typeof obj.schemaVersion !== 'number' || obj.schemaVersion > SCHEMA_VERSION) issues.push('備份檔版本（' + obj.schemaVersion + '）高於系統支援的版本（' + SCHEMA_VERSION + '）');
  const trips = obj && Array.isArray(obj.trips) ? obj.trips : [];
  if (!trips.length) issues.push('備份檔中沒有旅程資料');
  const seen = {}, existing = readAll_('Trips');
  const dup = function (id, tag) { if (seen[id]) issues.push(tag + '發現重複的 ID：' + id); seen[id] = 1; };
  trips.forEach(function (pk, ti) {
    const tag = '旅程 #' + (ti + 1) + '：';
    const t = pk && pk.trip;
    if (!t || !t.tripId || !t.tripName || !/^[A-Z]{3,5}$/.test(t.baseCurrency || '')) { issues.push(tag + '旅程基本資料不完整'); return; }
    dup(t.tripId, tag);
    const ms = Array.isArray(pk.members) ? pk.members : [], ex = Array.isArray(pk.expenses) ? pk.expenses : [], al = Array.isArray(pk.allocations) ? pk.allocations : [];
    if (!ms.length || ms.length > 16) issues.push(tag + '成員數量不合理');
    const mid = {}; ms.forEach(function (m) { if (!m.memberId || !m.memberName) issues.push(tag + '成員資料不完整'); else { dup(m.memberId, tag); mid[m.memberId] = 1; } });
    if (ms.filter(function (m) { return m.status === 'active'; }).length > MAX_ACTIVE_MEMBERS) issues.push(tag + '啟用中成員超過 ' + MAX_ACTIVE_MEMBERS + ' 人');
    const bd = curDec_(t.baseCurrency), k = Math.pow(10, bd), eid = {};
    ex.forEach(function (e) {
      if (!e.expenseId) { issues.push(tag + '消費缺少 ID'); return; }
      dup(e.expenseId, tag); eid[e.expenseId] = e;
      if (e.tripId !== t.tripId) issues.push(tag + '消費「' + e.title + '」不屬於此旅程');
      if (!mid[e.payerId]) issues.push(tag + '消費「' + e.title + '」的付款人不存在');
      if (!(Number(e.amount) > 0) || !(Number(e.convertedAmount) > 0) || !/^[A-Z]{3,5}$/.test(e.currency || '')) issues.push(tag + '消費「' + e.title + '」金額或幣別不正確');
    });
    const sums = {};
    al.forEach(function (a) {
      if (!a.allocationId) { issues.push(tag + '分攤明細缺少 ID'); return; }
      dup(a.allocationId, tag);
      if (!eid[a.expenseId]) { issues.push(tag + '分攤明細指向不存在的消費'); return; }
      if (!mid[a.memberId]) issues.push(tag + '分攤明細指向不存在的成員');
      sums[a.expenseId] = (sums[a.expenseId] || 0) + Math.round(Number(a.allocatedAmount) * k);
    });
    ex.forEach(function (e) { if (e.status === 'active' && e.expenseId && sums[e.expenseId] !== Math.round(Number(e.convertedAmount) * k)) issues.push(tag + '消費「' + e.title + '」的分攤總和與金額不符'); });
    (pk.settlements || []).forEach(function (s) { if (!mid[s.fromMemberId] || !mid[s.toMemberId]) issues.push(tag + '付款紀錄的成員不存在'); });
    if (existing.some(function (x) { return x.tripId === t.tripId; })) warns.push(tag + '系統內已有相同 ID 的旅程，將以「新旅程」匯入，不會覆蓋原資料');
    const imgs = (pk.images || []).length;
    if ((pk.receipts || []).length && !imgs) warns.push(tag + '備份檔不含收據圖片，收據不會還原');
    summaries.push({ tripName: t.tripName, baseCurrency: t.baseCurrency, members: ms.map(function (m) { return { memberId: m.memberId, memberName: m.memberName, role: m.role, status: m.status }; }), activeExpenses: ex.filter(function (e) { return e.status === 'active'; }).length, allocations: al.length, payments: (pk.settlements || []).filter(function (s) { return s.status === 'paid'; }).length, receiptImages: imgs });
  });
  return { issues: issues, warnings: warns, summaries: summaries, trips: trips };
}
function hPreviewImport_(p) {
  checkPass_(p.passcode);
  let obj; try { obj = JSON.parse(p.json); } catch (e) { fail('IMPORT', 'JSON 格式錯誤，無法解析（' + String(e.message).slice(0, 60) + '）'); }
  const v = validateImport_(obj);
  return { ok: v.issues.length === 0, issues: v.issues, warnings: v.warnings, summaries: v.summaries };
}
function hCommitImport_(p) {
  return openOp_(p, function () {
    checkPass_(p.passcode);
    let obj; try { obj = JSON.parse(p.json); } catch (e) { fail('IMPORT', 'JSON 格式錯誤'); }
    const v = validateImport_(obj);
    if (v.issues.length) fail('IMPORT', '備份檔檢查未通過：' + v.issues.slice(0, 3).join('；'));
    const claims = Array.isArray(p.claims) ? p.claims : [], out = [];
    v.trips.forEach(function (pk, ti) {
      const t = pk.trip, claimOld = claims[ti];
      if (!pk.members.some(function (m) { return m.memberId === claimOld && m.status === 'active'; })) fail('IMPORT', '請為「' + t.tripName + '」選擇你在旅程中的身分（需為啟用中的成員）');
      const nt = rid_('t_'), mmap = {}, emap = {}, nowS = now_();
      const mrows = pk.members.map(function (m) {
        mmap[m.memberId] = rid_('m_');
        const claim = m.memberId === claimOld, sec = claim ? secret_() : '';
        if (claim) out.push({ tripName: t.tripName, token: mmap[m.memberId] + '.' + sec });
        return { memberId: mmap[m.memberId], tripId: nt, memberName: str_(m.memberName, 20, '成員名稱'), color: m.color || COLORS[0], role: claim ? 'admin' : (m.role === 'admin' ? 'admin' : 'member'), status: m.status === 'inactive' ? 'inactive' : 'active', joinedAt: m.joinedAt || nowS, tokenHash: claim ? hmac_(sec) : '', claimedAt: claim ? nowS : '' };
      });
      pk.expenses.forEach(function (e) { emap[e.expenseId] = rid_('e_'); });
      const imgBy = {}; (pk.images || []).forEach(function (i) { imgBy[i.receiptId] = i; });
      const rmap = {}, rrows = [], files = [];
      (pk.receipts || []).forEach(function (r) {
        const img = imgBy[r.receiptId]; if (!img || !emap[r.expenseId]) return;
        const up = uploadReceipt_(nt, emap[r.expenseId], { dataUrl: 'data:' + img.mimeType + ';base64,' + img.base64, fileName: r.fileName });
        rmap[r.receiptId] = up.row.receiptId; rrows.push(up.row); files.push(up.file);
      });
      try {
        appendRows_('Trips', [{ tripId: nt, tripName: str_(t.tripName, 30, '旅程名稱') + '（還原）', destination: str_(t.destination, 40, '目的地'), startDate: t.startDate || '', endDate: t.endDate || '', baseCurrency: t.baseCurrency, description: str_(t.description, 200, '說明'), ownerId: mmap[claimOld], createdAt: nowS, updatedAt: nowS, status: 'active', version: 1, needsReview: 'N' }]);
        appendRows_('Members', mrows);
        appendRows_('Expenses', pk.expenses.map(function (e) { return { expenseId: emap[e.expenseId], tripId: nt, title: e.title, category: e.category, expenseDate: e.expenseDate, expenseTime: e.expenseTime || '', amount: Number(e.amount), currency: e.currency, exchangeRate: Number(e.exchangeRate), convertedAmount: Number(e.convertedAmount), payerId: mmap[e.payerId], splitType: e.splitType, note: e.note || '', receiptId: rmap[e.receiptId] || '', createdAt: e.createdAt || nowS, updatedAt: e.updatedAt || nowS, createdBy: mmap[e.createdBy] || mmap[claimOld], version: 1, status: e.status === 'deleted' ? 'deleted' : 'active' }; }));
        appendRows_('ExpenseAllocations', pk.allocations.map(function (a) { return { allocationId: rid_('a_'), expenseId: emap[a.expenseId], tripId: nt, memberId: mmap[a.memberId], allocatedAmount: Number(a.allocatedAmount) }; }));
        appendRows_('Settlements', (pk.settlements || []).map(function (s) { return { settlementId: rid_('s_'), tripId: nt, fromMemberId: mmap[s.fromMemberId], toMemberId: mmap[s.toMemberId], amount: Number(s.amount), currency: s.currency, status: s.status === 'paid' ? 'paid' : 'void', paidAt: s.paidAt || '', updatedAt: nowS, paidBy: mmap[s.paidBy] || mmap[claimOld] }; }));
        appendRows_('Receipts', rrows);
        audit_(nt, mmap[claimOld], 'TRIP_IMPORT', nt, '由備份還原：' + t.tripName);
      } catch (err) {
        ['Trips', 'Members', 'Expenses', 'ExpenseAllocations', 'Settlements', 'Receipts'].forEach(function (n) { try { deleteWhere_(n, 'tripId', nt); } catch (x) { } });
        files.forEach(trash_);
        fail('WRITE', '還原失敗，已清除未完成的資料，請重試');
      }
    });
    return { imported: out };
  });
}
function hBackupSheet_(p) {
  const ctx = auth_(p.token); needAdmin_(ctx);
  const tid = ctx.trip.tripId, name = 'TravelSplitter備份_' + ctx.trip.tripName + '_' + now_().slice(0, 16).replace(/[:T]/g, '-');
  const nss = SpreadsheetApp.create(name);
  Object.keys(SCHEMA).forEach(function (n) {
    const cols = SCHEMA[n].filter(function (c) { return c !== 'tokenHash' && c !== 'inviteCodeHash'; });
    const rows = readAll_(n).filter(function (r) { return r.tripId === tid; }).map(function (r) { return cols.map(function (c) { return r[c]; }); });
    const sh = nss.insertSheet(n); sh.getRange(1, 1, 1, cols.length).setValues([cols]);
    if (rows.length) sh.getRange(2, 1, rows.length, cols.length).setValues(rows);
  });
  const d = nss.getSheetByName('工作表1') || nss.getSheetByName('Sheet1'); if (d) nss.deleteSheet(d);
  try { DriveApp.getFileById(nss.getId()).moveTo(DriveApp.getFolderById(props_().getProperty('BACKUP_FOLDER_ID'))); } catch (e) { }
  audit_(tid, ctx.me.memberId, 'BACKUP_SHEET', nss.getId(), name);
  return { name: name };
}
/** 整個資料庫的備份（給部署者）：可手動執行，或執行 installDailyBackupTrigger() 設定每日自動備份，保留最近 14 份。 */
function backupWholeDatabase() {
  const cc = CacheService.getScriptCache(); if (cc.get('bk_recent')) return; cc.put('bk_recent', '1', 1800);
  const p = props_(), folder = DriveApp.getFolderById(p.getProperty('BACKUP_FOLDER_ID'));
  DriveApp.getFileById(p.getProperty('SPREADSHEET_ID')).makeCopy('資料庫自動備份_' + now_().slice(0, 10), folder);
  const files = folder.getFiles(), list = [];
  while (files.hasNext()) { const f = files.next(); if (f.getName().indexOf('資料庫自動備份_') === 0) list.push(f); }
  list.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  list.slice(14).forEach(function (f) { f.setTrashed(true); });
}
function installDailyBackupTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'backupWholeDatabase') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('backupWholeDatabase').timeBased().everyDays(1).atHour(3).create();
  Logger.log('已設定每天凌晨 3 點自動備份整個資料庫');
}

// ───────────────────────── 測試旅程（獨立新旅程，不會覆蓋任何正式資料） ─────────────────────────
function hSeedDemo_(p) {
  return openOp_(p, function () {
    checkPass_(p.passcode);
    const stamp = now_().slice(5, 16).replace('T', ' ');
    const a = createTripCore_({ tripName: '【測試】日本東京五日自由行 ' + stamp, destination: '日本東京', startDate: '2026-12-01', endDate: '2026-12-05', baseCurrency: 'TWD', description: '系統自動建立的測試旅程，可隨時封存。' }, 'A');
    const tk = { A: a.token }, ids = { A: a.memberId };
    ['B', 'C', 'D'].forEach(function (n) { const r = newMember_(a.tripId, n, 'member', pickColor_(a.tripId), true); tk[n] = r.token; ids[n] = r.member.memberId; });
    const ctx = auth_(tk.A), exp = function (title, cat, amt, payer, type, parts, custom) { addExpense_(ctx, { title: title, category: cat, date: '2026-12-02', time: '12:00', amount: String(amt), currency: 'JPY', rate: '0.22', payerId: ids[payer], splitType: type, participants: (parts || []).map(function (x) { return ids[x]; }), customAmounts: custom || {}, note: '測試資料' }); };
    exp('住宿費', '住宿', 12000, 'A', 'equal');
    exp('餐費', '餐飲', 8000, 'B', 'selected', ['A', 'B', 'C']);
    exp('交通費', '交通', 4000, 'C', 'equal');
    exp('個人購物費', '購物', 3000, 'D', 'personal');
    const cu = {}; cu[ids.A] = '2000'; cu[ids.C] = '2000'; cu[ids.D] = '2000';
    exp('門票費', '門票', 6000, 'A', 'custom', null, cu);
    return { tripId: a.tripId, keys: tk };
  });
}

// ───────────────────────── 路由表 ─────────────────────────
function hInit_() { return { appVersion: APP_VERSION, webAppUrl: ScriptApp.getService().getUrl(), categories: CATEGORIES, maxMembers: MAX_ACTIVE_MEMBERS }; }
const HANDLERS = {
  init: hInit_, createTrip: hCreateTrip_, lookupInvite: hLookupInvite_, join: hJoin_, snapshot: hSnapshot_, version: hVersion_,
  updateTrip: hUpdateTrip_, addMember: hAddMember_, updateMember: hUpdateMember_, resetKey: hResetKey_,
  createInvite: hCreateInvite_, revokeInvite: hRevokeInvite_, listInvites: hListInvites_,
  saveExpense: hSaveExpense_, deleteExpense: hDeleteExpense_, getReceipt: hGetReceipt_,
  markPaid: hMarkPaid_, voidPayment: hVoidPayment_, ackReview: hAckReview_, listAudit: hListAudit_,
  exportTrip: hExportTrip_, previewImport: hPreviewImport_, commitImport: hCommitImport_, backupSheet: hBackupSheet_, seedDemo: hSeedDemo_
};

/** 在編輯器執行：只測試計算邏輯（不會動到任何資料），結果看「執行記錄」 */
function runSelfTest() {
  const eq = function (a, b, m) { if (JSON.stringify(a) !== JSON.stringify(b)) throw new Error('❌ ' + m + '：期望 ' + JSON.stringify(b) + '，實際 ' + JSON.stringify(a)); Logger.log('✅ ' + m); };
  eq(convertMinor_(12000, 220000, 0, 0), 2640, '12000 JPY × 0.22 = 2640 TWD');
  eq(distribute_(1760, [1, 1, 1]), [587, 587, 586], '1760 三人分攤無尾差');
  eq(distribute_(1320, [2000, 2000, 2000]), [440, 440, 440], '自訂分攤');
  eq(optimize_([{ id: 'A', amt: 2053 }, { id: 'B', amt: 293 }, { id: 'C', amt: -1026 }, { id: 'D', amt: -1320 }]).length, 3, '四人最佳化轉帳 3 筆');
  eq(optimize_([{ id: 'A', amt: 100 }, { id: 'B', amt: -100 }, { id: 'C', amt: 50 }, { id: 'D', amt: -50 }]).length, 2, '兩組獨立零和 → 2 筆');
  Logger.log('🎉 全部通過');
}
