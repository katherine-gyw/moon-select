/**
 * 订单后台 —— 贴到 Google 表格的 Apps Script 里（扩展程序 → Apps Script）
 *
 * 流程：
 *  1. 顾客点「去付款」     → 新增一行，状态「待付款」，送货名额保留 HOLD_MINUTES 分钟
 *  2. 顾客付款后点「我已付款」→ 生成订单号，状态改为「待核实」，名额正式占用
 *  3. 你在银行 App 核对到账 → 把状态改成「已确认」
 *     没收到钱 / 顾客取消   → 把状态改成「取消」，名额自动释放
 *
 * 「待付款」超过保留时间没有付款，名额自动释放（那一行留着，方便你查）。
 */

const CAPACITY = 6;          // 每个时段最多几单
const HOLD_MINUTES = 30;     // 付款页保留名额的分钟数（和网站设置保持一致）
const SHEET_NAME = '订单';
const HEADERS = ['下单时间', '订单号', '状态', '付款备注', '应付总计', '送货日期', '时段代码', '送货时段',
  '姓名', '电话', '取货方式', '地址', '确认方式', '邮箱', '商品', '商品合计', '运费', '备注', '保留至', '付款时间'];
const C = Object.fromEntries(HEADERS.map((h, i) => [h, i]));
const TEXT_COLS = ['订单号', '付款备注', '送货日期', '时段代码', '电话'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    TEXT_COLS.forEach(n => sh.getRange(1, C[n] + 1, sh.getMaxRows(), 1).setNumberFormat('@'));
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['待付款', '待核实', '已确认', '已送达', '取消', '已释放'], true).build();
    sh.getRange(2, C['状态'] + 1, sh.getMaxRows() - 1, 1).setDataValidation(rule);
  }
  return sh;
}

// 这一行是否占用名额
function occupies_(r, now) {
  const st = String(r[C['状态']]).trim();
  if (!r[C['送货日期']] || !r[C['时段代码']]) return false;          // 自取单不占名额
  if (st === '取消' || st === '已释放') return false;
  if (st === '待付款') return Number(r[C['保留至']]) > now;          // 保留中
  return true;                                                      // 待核实 / 已确认 / 已送达
}

function rows_() { return sheet_().getDataRange().getValues(); }

function counts_(v, exceptRow) {
  const now = Date.now(), c = {};
  for (let i = 1; i < v.length; i++) {
    if (i === exceptRow || !occupies_(v[i], now)) continue;
    const k = v[i][C['送货日期']] + '|' + v[i][C['时段代码']];
    c[k] = (c[k] || 0) + 1;
  }
  return c;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, cap: CAPACITY, counts: counts_(rows_()) });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const o = JSON.parse(e.postData.contents);
    if (o.action === 'hold') return json_(hold_(o));
    if (o.action === 'confirm') return json_(confirm_(o));
    if (o.action === 'release') return json_(release_(o));
    return json_({ ok: false, reason: 'unknown_action' });
  } finally {
    lock.releaseLock();
  }
}

function findRef_(v, ref) {
  for (let i = v.length - 1; i >= 1; i--) if (String(v[i][C['付款备注']]) === String(ref)) return i;
  return -1;
}

function hold_(o) {
  const s = x => String(x == null ? '' : x).slice(0, 2000);
  if (!/^[A-Z0-9]{6}$/.test(o.ref || '')) return { ok: false, reason: 'bad_ref' };
  const isDelivery = o.ship !== '自取';
  if (isDelivery) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(o.date || '') || !o.slot) return { ok: false, reason: 'bad_slot' };
    if ((counts_(rows_())[o.date + '|' + o.slot] || 0) >= CAPACITY) return { ok: false, reason: 'full' };
  }
  const expires = Date.now() + HOLD_MINUTES * 60000;
  const row = new Array(HEADERS.length).fill('');
  row[C['下单时间']] = new Date();
  row[C['状态']] = '待付款';
  row[C['付款备注']] = s(o.ref);
  row[C['应付总计']] = Number(o.total) || 0;
  row[C['送货日期']] = isDelivery ? s(o.date) : '';
  row[C['时段代码']] = isDelivery ? s(o.slot) : '';
  row[C['送货时段']] = s(o.slotLabel);
  row[C['姓名']] = s(o.name);
  row[C['电话']] = s(o.phone);
  row[C['取货方式']] = s(o.ship);
  row[C['地址']] = s(o.addr);
  row[C['确认方式']] = o.via === 'email' ? 'Email' : 'WhatsApp';
  row[C['邮箱']] = s(o.email);
  row[C['商品']] = s(o.items);
  row[C['商品合计']] = Number(o.subtotal) || 0;
  row[C['运费']] = Number(o.fee) || 0;
  row[C['备注']] = s(o.note);
  row[C['保留至']] = expires;
  sheet_().appendRow(row);
  return { ok: true, expires: expires };
}

function confirm_(o) {
  const sh = sheet_(), v = rows_(), i = findRef_(v, o.ref);
  if (i < 0) return { ok: false, reason: 'not_found' };
  const r = v[i];
  if (r[C['订单号']]) return { ok: true, orderNo: String(r[C['订单号']]) };   // 重复点击
  const now = Date.now();
  // 保留已过期：重新检查名额
  if (r[C['送货日期']] && Number(r[C['保留至']]) <= now) {
    const k = r[C['送货日期']] + '|' + r[C['时段代码']];
    if ((counts_(v, i)[k] || 0) >= CAPACITY) return { ok: false, reason: 'full' };
  }
  const orderNo = nextOrderNo_(v);
  sh.getRange(i + 1, C['订单号'] + 1).setValue(orderNo);
  sh.getRange(i + 1, C['状态'] + 1).setValue('待核实');
  sh.getRange(i + 1, C['付款时间'] + 1).setValue(new Date());
  return { ok: true, orderNo: orderNo };
}

function release_(o) {
  const sh = sheet_(), v = rows_(), i = findRef_(v, o.ref);
  if (i >= 0 && String(v[i][C['状态']]) === '待付款') sh.getRange(i + 1, C['状态'] + 1).setValue('已释放');
  return { ok: true };
}

// 订单号：SC + 年月日 + 当天序号，例如 SC261201-003
function nextOrderNo_(v) {
  const day = Utilities.formatDate(new Date(), 'Asia/Singapore', 'yyMMdd');
  const prefix = 'SC' + day + '-';
  let n = 0;
  for (let i = 1; i < v.length; i++) if (String(v[i][C['订单号']]).indexOf(prefix) === 0) n++;
  return prefix + String(n + 1).padStart(3, '0');
}
