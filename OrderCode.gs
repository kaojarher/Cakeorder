/**
 * 西點預訂系統 · 後端（Google 試算表 + Apps Script）
 *
 * 使用方式：在你的 Google 試算表選「擴充功能 → Apps Script」，貼上本檔，
 * 先執行一次 setup()（會建立「商品」「訂單」「設定」三個分頁並完成授權），再部署成網頁應用程式。
 *
 * 重點
 *  - 價格、庫存（每日限量）、時段容量全部由伺服器依試算表資料判定，網頁無法竄改價格。
 *  - 訂單編號 = 日期 + 當日流水號，於 LockService 鎖定下核發，保證唯一。
 *  - 店家直接在「訂單」分頁修改「狀態」欄，顧客用「訂單編號 + 電話末三碼」即可查詢進度。
 */
const TZ = 'Asia/Taipei';
const SH = { p: '商品', o: '訂單', s: '設定' };
const STATUS = ['待確認', '已確認', '製作中', '可取貨', '已完成', '已取消'];
const P_HEAD = ['ID', '名稱', '英文名稱', '價格', '分類', '說明', '圖片網址', '每日限量', '上架'];
const O_HEAD = ['訂單編號', '下單時間', '取貨日期', '取貨時段', '姓名', '電話', '品項', '金額', '備註', '狀態', '店家備註', '明細JSON'];
const S_DEFAULT = [
  ['shop_name', '○○西點工坊', '店名（中文）'],
  ['shop_name_en', '', '店名（英文，可留空）'],
  ['notice', '所有商品皆為預訂製作，請於取貨時現場付款。', '首頁公告'],
  ['logo_url', '', 'LOGO 圖片網址（可留空）'],
  ['accepting', 'Y', '是否接單（Y / N）'],
  ['lead_days', '2', '最早可預訂：幾天後取貨（0 = 當天）'],
  ['max_days', '21', '最多可提前幾天預訂'],
  ['closed_weekdays', '1', '公休星期（0=日 1=一 … 6=六，多個用逗號）'],
  ['closed_dates', '', '額外公休日期（格式 2026-12-25，多個用逗號）'],
  ['slots', '10:00-12:00,12:00-14:00,14:00-16:00,16:00-18:00', '取貨時段（逗號分隔）'],
  ['slot_capacity', '5', '每個時段最多接幾筆訂單'],
  ['max_orders_per_phone_per_day', '2', '同一電話、同一取貨日最多訂單數'],
  ['notify_email', '', '新訂單通知 Email（可留空）']
];
const P_SAMPLE = [
  ['P01', '巴斯克乳酪蛋糕（6吋）', 'Basque Cheesecake 6"', 520, '蛋糕', '焦香外皮、綿密內裡（範例商品，請自行修改）', '', 5, 'Y'],
  ['P02', '草莓鮮奶油蛋糕', 'Strawberry Shortcake', 680, '蛋糕', '季節草莓與輕盈鮮奶油（範例）', '', 3, 'Y'],
  ['P03', '法式泡芙（6入）', 'Cream Puffs (6 pcs)', 240, '小點心', '酥脆外殼、卡士達內餡（範例）', '', 10, 'Y'],
  ['P04', '肉桂捲', 'Cinnamon Roll', 85, '麵包', '現烤肉桂香氣（範例）', '', 20, 'Y'],
  ['P05', '檸檬塔', 'Lemon Tart', 120, '小點心', '酸甜清爽（範例，每日限量 0 = 不限量）', '', 0, 'Y']
];

/* ================= 入口 ================= */
function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  try {
    if (p.action === 'menu') out = menu_();
    else if (p.action === 'avail') out = avail_(p);
    else if (p.action === 'order') out = order_(p);
    else if (p.action === 'lookup') out = lookup_(p);
    else out = { ok: true, msg: 'order api ready' };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  const text = JSON.stringify(out);
  const cb = p.callback;
  if (cb && /^[\w$.]+$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + text + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.JSON);
}

/* ================= 工具 ================= */
const pad_ = function (n, w) { return String(n).padStart(w, '0'); };
const yes_ = function (v) { return /^(y|yes|是|true|1|v|✓)$/i.test(String(v).trim()); };
const num_ = function (v, d) { const n = Number(v); return isNaN(n) || String(v).trim() === '' ? d : n; };
function safe_(s) { s = String(s == null ? '' : s).replace(/[\r\n\t]+/g, ' ').trim(); return /^[=+\-@]/.test(s) ? ' ' + s : s; }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function addDays_(ymd, n) {
  const a = ymd.split('-').map(Number), t = new Date(Date.UTC(a[0], a[1] - 1, a[2] + n));
  return t.getUTCFullYear() + '-' + pad_(t.getUTCMonth() + 1, 2) + '-' + pad_(t.getUTCDate(), 2);
}
function weekday_(ymd) { const a = ymd.split('-').map(Number); return new Date(Date.UTC(a[0], a[1] - 1, a[2])).getUTCDay(); }
function list_(s) { return String(s || '').split(',').map(function (x) { return x.trim(); }).filter(Boolean); }

function sheet_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('找不到分頁「' + name + '」，請先在 Apps Script 執行一次 setup()');
  return sh;
}
function settings_() {
  const o = {};
  S_DEFAULT.forEach(function (r) { o[r[0]] = r[1]; });
  sheet_(SH.s).getDataRange().getDisplayValues().forEach(function (r, i) { if (i > 0 && r[0]) o[String(r[0]).trim()] = String(r[1]).trim(); });
  return o;
}
function products_() {
  return sheet_(SH.p).getDataRange().getDisplayValues().slice(1).filter(function (r) { return String(r[0]).trim() && String(r[1]).trim(); })
    .map(function (r) {
      return { id: String(r[0]).trim(), name: r[1], en: r[2], price: num_(r[3], 0), cat: r[4], desc: r[5], img: r[6], limit: num_(r[7], 0), on: yes_(r[8]) };
    });
}
function orders_() {
  return sheet_(SH.o).getDataRange().getDisplayValues().slice(1).filter(function (r) { return r[0]; }).map(function (r) {
    return { no: r[0], time: r[1], date: r[2], slot: r[3], name: r[4], phone: r[5], text: r[6], total: num_(r[7], 0), note: r[8], status: r[9] || '待確認', json: r[11] };
  });
}
function lines_(o) { try { return JSON.parse(o.json) || []; } catch (e) { return []; } }
function checkDate_(date, S) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || addDays_(date, 0) !== date) return '取貨日期格式不正確';
  const t = today_();
  if (date < addDays_(t, num_(S.lead_days, 0)) || date > addDays_(t, num_(S.max_days, 30))) return '此日期不開放預訂';
  if (list_(S.closed_weekdays).map(Number).indexOf(weekday_(date)) >= 0 || list_(S.closed_dates).indexOf(date) >= 0) return '當日公休，無法預訂';
  return '';
}

/* ================= 查詢 API ================= */
function menu_() {
  const S = settings_();
  return {
    ok: true, today: today_(),
    s: { shop_name: S.shop_name, shop_name_en: S.shop_name_en, notice: S.notice, logo_url: S.logo_url, accepting: yes_(S.accepting) ? 'Y' : 'N',
         lead_days: num_(S.lead_days, 0), max_days: num_(S.max_days, 30), closed_weekdays: S.closed_weekdays, closed_dates: S.closed_dates, slots: S.slots },
    products: products_().filter(function (p) { return p.on; }).map(function (p) { delete p.on; return p; })
  };
}

function avail_(p) {
  const date = String(p.date || ''), S = settings_(), bad = checkDate_(date, S);
  if (bad) return { ok: false, error: bad };
  const used = {}, slotUsed = {};
  orders_().forEach(function (o) {
    if (o.date !== date || o.status === '已取消') return;
    slotUsed[o.slot] = (slotUsed[o.slot] || 0) + 1;
    lines_(o).forEach(function (l) { used[l.id] = (used[l.id] || 0) + Number(l.q || 0); });
  });
  const remain = {};
  products_().forEach(function (pr) { remain[pr.id] = pr.limit > 0 ? Math.max(0, pr.limit - (used[pr.id] || 0)) : null; });
  const cap = num_(S.slot_capacity, 5), slots = {};
  list_(S.slots).forEach(function (s) { slots[s] = Math.max(0, cap - (slotUsed[s] || 0)); });
  return { ok: true, date: date, remain: remain, slots: slots };
}

function lookup_(p) {
  const no = String(p.no || '').trim(), last3 = String(p.last3 || '').replace(/\D/g, '');
  if (!no || last3.length !== 3) return { ok: false, error: 'not_found' };
  const hit = orders_().filter(function (o) { return o.no === no && String(o.phone).slice(-3) === last3; })[0];
  if (!hit) return { ok: false, error: 'not_found' };
  return { ok: true, no: hit.no, time: hit.time, date: hit.date, slot: hit.slot, name: hit.name, total: hit.total, status: hit.status, note: hit.note, items: lines_(hit) };
}

/* ================= 下單 ================= */
function order_(p) {
  const name = safe_(p.name).slice(0, 20), phone = String(p.phone || '').replace(/\D/g, ''), note = safe_(p.note).slice(0, 100);
  const date = String(p.date || ''), slot = String(p.slot || '');
  if (!name) throw new Error('請填寫姓名');
  if (!/^09\d{8}$/.test(phone)) throw new Error('請填寫正確的手機號碼（09 開頭共 10 碼）');
  const want = {};
  String(p.items || '').split(';').forEach(function (t) {
    const m = t.match(/^([\w-]{1,20}):(\d{1,2})$/);
    if (m) want[m[1]] = (want[m[1]] || 0) + Number(m[2]);
  });
  const ids = Object.keys(want);
  if (!ids.length) throw new Error('購物車是空的');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const S = settings_();
    if (!yes_(S.accepting)) throw new Error('目前暫停接單');
    const bad = checkDate_(date, S);
    if (bad) throw new Error(bad);
    if (list_(S.slots).indexOf(slot) < 0) throw new Error('取貨時段不正確');

    const prods = {};
    products_().forEach(function (x) { if (x.on) prods[x.id] = x; });
    const all = orders_().filter(function (o) { return o.date === date && o.status !== '已取消'; });

    if (all.filter(function (o) { return o.phone === phone; }).length >= num_(S.max_orders_per_phone_per_day, 2))
      throw new Error('此電話在該取貨日的訂單數已達上限，請改選其他日期或電話洽詢店家');
    if (all.filter(function (o) { return o.slot === slot; }).length >= num_(S.slot_capacity, 5))
      throw new Error('此取貨時段已額滿，請改選其他時段');

    const used = {};
    all.forEach(function (o) { lines_(o).forEach(function (l) { used[l.id] = (used[l.id] || 0) + Number(l.q || 0); }); });

    const items = []; let total = 0, qty = 0;
    ids.forEach(function (id) {
      const pr = prods[id], q = want[id];
      if (!pr) throw new Error('有商品已下架或不存在，請重新整理頁面');
      if (pr.limit > 0 && (used[id] || 0) + q > pr.limit)
        throw new Error('「' + pr.name + '」該日剩餘 ' + Math.max(0, pr.limit - (used[id] || 0)) + ' 份，請調整數量');
      items.push({ id: id, n: pr.name, q: q, p: pr.price });
      total += pr.price * q; qty += q;
    });
    if (qty > 60) throw new Error('單筆訂單數量過多，請分次下單或電話洽詢');

    const props = PropertiesService.getScriptProperties();
    const day = Utilities.formatDate(new Date(), TZ, 'yyMMdd'), key = 'SEQ_' + day;
    const seq = Number(props.getProperty(key) || '0') + 1;
    if (seq > 999) throw new Error('今日訂單已達上限');
    props.setProperty(key, String(seq));
    const no = day + '-' + pad_(seq, 3);

    const text = items.map(function (i) { return i.n + ' x' + i.q; }).join('；');
    const row = [no, Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'), date, slot, name, phone, text, total, note, '待確認', '', JSON.stringify(items)];
    const sh = sheet_(SH.o), r = sh.getLastRow() + 1, rng = sh.getRange(r, 1, 1, row.length);
    rng.setNumberFormat('@'); sh.getRange(r, 8).setNumberFormat('0');
    rng.setValues([row]);

    try {
      if (S.notify_email) MailApp.sendEmail(S.notify_email, '【新訂單】' + no + '　' + date + ' ' + slot,
        '姓名：' + name + '\n電話：' + phone + '\n取貨：' + date + ' ' + slot + '\n品項：' + text + '\n金額：NT$ ' + total + '\n備註：' + note);
    } catch (e) {}
    return { ok: true, no: no, total: total, date: date, slot: slot, status: '待確認', items: items };
  } finally {
    lock.releaseLock();
  }
}

/* ================= 初始化 ================= */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  function ensure(name, head) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) { sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold'); sh.setFrozenRows(1); }
    return sh;
  }
  const ps = ensure(SH.p, P_HEAD), os = ensure(SH.o, O_HEAD), ss2 = ensure(SH.s, ['設定項', '值', '說明']);
  if (ps.getLastRow() === 1) ps.getRange(2, 1, P_SAMPLE.length, P_HEAD.length).setValues(P_SAMPLE);
  if (ss2.getLastRow() === 1) ss2.getRange(2, 1, S_DEFAULT.length, 3).setNumberFormat('@').setValues(S_DEFAULT);
  os.getRange(2, 1, 2000, 7).setNumberFormat('@');
  os.getRange(2, 9, 2000, 4).setNumberFormat('@');
  os.getRange(2, 10, 2000, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).setAllowInvalid(false).build());
  ps.getRange(2, 1, 500, 1).setNumberFormat('@');
  Logger.log('完成：已建立「商品」「訂單」「設定」分頁。請修改商品與設定後，部署為網頁應用程式。');
}
