/**
 * 订单后台 —— 贴到 Google 表格的 Apps Script 里（扩展程序 → Apps Script）
 *
 * 流程：
 *  1. 顾客点「去付款」      → 新增一行，状态「待付款」
 *  2. 顾客付款后点「我已付款」→ 生成订单号，状态改为「待核实」，并给你发一封新订单邮件
 *  3. 你在银行 App 核对到账  → 把状态改成「已确认」，并与顾客约定送货时间（通常 2–3 天）
 *     送到后改成「已送达」；没收到钱 / 顾客取消 → 改成「取消」
 *
 * 顾客没付款就离开的「待付款」行会留着，方便你查；可以直接删掉或改成「已释放」。
 */

const SHEET_NAME = '订单';
const NOTIFY_EMAIL = 'sams.choice.sg@gmail.com';   // 新订单通知发到这个邮箱（多个用逗号隔开）
const HEADERS = ['下单时间', '订单号', '状态', '付款备注', '应付总计', '姓名', '电话', '取货方式', '地址',
  '确认方式', 'WhatsApp', '邮箱', '商品', '商品合计', '运费', '备注', '付款时间'];
const C = Object.fromEntries(HEADERS.map((h, i) => [h, i]));
const TEXT_COLS = ['订单号', '付款备注', '电话', 'WhatsApp'];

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

function rows_() { return sheet_().getDataRange().getValues(); }

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true });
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

// 顾客进入付款页：记录一张「待付款」订单
function hold_(o) {
  const s = x => String(x == null ? '' : x).slice(0, 2000);
  if (!/^[A-Z0-9]{6}$/.test(o.ref || '')) return { ok: false, reason: 'bad_ref' };
  const row = new Array(HEADERS.length).fill('');
  row[C['下单时间']] = new Date();
  row[C['状态']] = '待付款';
  row[C['付款备注']] = s(o.ref);
  row[C['应付总计']] = Number(o.total) || 0;
  row[C['姓名']] = s(o.name);
  row[C['电话']] = s(o.phone);
  row[C['取货方式']] = s(o.ship);
  row[C['地址']] = s(o.addr);
  row[C['确认方式']] = o.via === 'email' ? 'Email' : 'WhatsApp';
  row[C['WhatsApp']] = s(o.wa);
  row[C['邮箱']] = s(o.email);
  row[C['商品']] = s(o.items);
  row[C['商品合计']] = Number(o.subtotal) || 0;
  row[C['运费']] = Number(o.fee) || 0;
  row[C['备注']] = s(o.note);
  sheet_().appendRow(row);
  return { ok: true };
}

// 顾客点「我已付款」：生成订单号
function confirm_(o) {
  const sh = sheet_(), v = rows_(), i = findRef_(v, o.ref);
  if (i < 0) return { ok: false, reason: 'not_found' };
  const r = v[i];
  if (r[C['订单号']]) return { ok: true, orderNo: String(r[C['订单号']]) };   // 重复点击
  const orderNo = nextOrderNo_(v);
  sh.getRange(i + 1, C['订单号'] + 1).setValue(orderNo);
  sh.getRange(i + 1, C['状态'] + 1).setValue('待核实');
  sh.getRange(i + 1, C['付款时间'] + 1).setValue(new Date());
  r[C['订单号']] = orderNo;
  try { notify_(r, sh.getParent().getUrl()); } catch (err) { console.error('notify failed', err); }  // 邮件失败不影响下单
  return { ok: true, orderNo: orderNo };
}

// 新订单邮件通知
function notify_(r, sheetUrl) {
  const get = k => String(r[C[k]] == null ? '' : r[C[k]]).trim();
  const money = k => 'S$' + (Number(r[C[k]]) || 0).toFixed(2);
  const fee = Number(r[C['运费']]) || 0;
  const contact = get('确认方式') === 'Email' ? 'Email: ' + get('邮箱') : 'WhatsApp: ' + get('WhatsApp');
  const lines = [
    '订单号：' + get('订单号'),
    '状态：待核实（请在银行 App 核对到账）',
    '',
    '应付总计：' + money('应付总计') + '（商品 ' + money('商品合计') + ' + 运费 ' + (fee ? money('运费') : '免运费') + '）',
    'PayNow 付款备注：' + get('付款备注'),
    '',
    '姓名：' + get('姓名'),
    '电话：' + get('电话'),
    '确认方式：' + contact,
    '取货方式：' + get('取货方式'),
    get('地址') ? '地址：' + get('地址') : null,
    '',
    '商品：',
    get('商品'),
    get('备注') ? '\n备注：' + get('备注') : null,
    '',
    '订单表格：' + sheetUrl,
  ].filter(x => x !== null);
  const opts = { name: "明月优选 Moon's Choice" };
  if (get('确认方式') === 'Email' && get('邮箱')) opts.replyTo = get('邮箱');   // 直接回复即可联系顾客
  MailApp.sendEmail(NOTIFY_EMAIL,
    '新订单 ' + get('订单号') + ' · ' + money('应付总计') + ' · ' + get('姓名'),
    lines.join('\n'), opts);
}

// 顾客从付款页返回修改订单：作废那一行
function release_(o) {
  const sh = sheet_(), v = rows_(), i = findRef_(v, o.ref);
  if (i >= 0 && String(v[i][C['状态']]) === '待付款') sh.getRange(i + 1, C['状态'] + 1).setValue('已释放');
  return { ok: true };
}

// 订单号：SC + 年月日 + 当天序号，例如 MC261201-003
function nextOrderNo_(v) {
  const day = Utilities.formatDate(new Date(), 'Asia/Singapore', 'yyMMdd');
  const prefix = 'MC' + day + '-';
  let n = 0;
  for (let i = 1; i < v.length; i++) if (String(v[i][C['订单号']]).indexOf(prefix) === 0) n++;
  return prefix + String(n + 1).padStart(3, '0');
}
