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
 *
 * 「产品总表」：商品资料（名称、分类、网站售价、重量、Shopee 规格 ID）。改售价、重量后网站自动更新
 * 「进货记录」：所有进货花费。选商品、填数量和单价，总花费自动算；勾选「已入库」后数量自动加进库存
 * 「库存」：所有库存数量的唯一记录：
 *  - 第一次用：表格菜单「明月优选 → 同步商品列表到产品总表和库存表」，自动列出网站所有商品和规格
 *  - 网站实时读取这里的数量和重量（按总重量算运费）；顾客付款后自动扣减，订单改成「取消」自动加回
 *  - 补货 / 盘点时，直接改「库存数量」这一格，改动会自动记到「库存记录」，并推送到 Shopee
 *  - 没列在库存表里的商品不限库存
 *
 * Shopee 自动同步：见 shopee-sync.gs（同一个 Apps Script 项目里新建这个文件）
 */

const SHEET_NAME = '订单';          // 所有订单（网站 + Shopee），「来源」列区分
const NOTIFY_EMAIL = 'moon.select.sg@gmail.com';   // 新订单通知发到这个邮箱（多个用逗号隔开）
const PRODUCT_SHEET = '产品总表';   // 只放商品资料：名称、分类、网站售价、重量、Shopee 规格 ID
const STOCK_SHEET = '库存';         // 只放库存数量
const LOG_SHEET = '库存记录';
const SHOP_URL = 'https://katherine-gyw.github.io/moon-select/';
const HOLD_MINUTES = 30;   // 付款页有效时间：这段时间内商品为顾客预留
const HEADERS = ['下单时间', '订单号', '状态', '付款备注', '应付总计', '姓名', '电话', '取货方式', '地址',
  '确认方式', 'WhatsApp', '邮箱', '商品', '商品合计', '运费', '备注', '付款时间', '明细', '库存已扣', '来源'];
const PRODUCT_HEADERS = ['商品ID', '规格', '商品名称', '分类', '网站售价(S$)', '重量(kg)', 'Shopee规格ID'];
const PC = { id: 0, variant: 1, name: 2, cat: 3, price: 4, weight: 5, model: 6 };
const STOCK_HEADERS = ['商品ID', '规格', '商品名称', '库存数量', '更新时间', '待推送Shopee'];
const LOG_HEADERS = ['时间', '商品ID', '规格', '商品名称', '变动', '变动后', '原因'];
const SC = { id: 0, variant: 1, name: 2, qty: 3, time: 4, dirty: 5 };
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
      .requireValueInList(['待付款', '待核实', '已确认', '待发货', '已发货', '已送达', '取消', '退货', '已释放'], true).build();
    sh.getRange(2, C['状态'] + 1, sh.getMaxRows() - 1, 1).setDataValidation(rule);
  } else if (sh.getLastColumn() < HEADERS.length) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');   // 旧表补上新列
  }
  return sh;
}

function simpleSheet_(name, headers, textCols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    (textCols || []).forEach(c => sh.getRange(1, c + 1, sh.getMaxRows(), 1).setNumberFormat('@'));
  } else if (sh.getLastColumn() < headers.length) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');   // 旧表补上新列
  }
  return sh;
}
const productSheet_ = () => simpleSheet_(PRODUCT_SHEET, PRODUCT_HEADERS, [PC.id, PC.variant, PC.model]);
const stockSheet_ = () => simpleSheet_(STOCK_SHEET, STOCK_HEADERS, [SC.id, SC.variant]);
const logSheet_ = () => simpleSheet_(LOG_SHEET, LOG_HEADERS, [1, 2]);

// ---------- 进货记录：所有进货花费 ----------
const PURCHASE_SHEET = '进货记录';
const PURCHASE_HEADERS = ['日期', '商品（下拉选择，杂费可留空）', '商品ID', '规格', '数量', '单价', '币种', '汇率（留空=当天汇率）',
  '商品金额(S$)', '运费/杂费(S$)', '总花费(S$)', '采购渠道', '备注', '已入库', '入库标记'];
const PU = { date: 0, prod: 1, id: 2, variant: 3, qty: 4, price: 5, cur: 6, rate: 7, amt: 8, extra: 9, total: 10, from: 11, note: 12, inb: 13, flag: 14 };

function purchaseSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(PURCHASE_SHEET);
  if (sh) return sh;
  sh = ss.insertSheet(PURCHASE_SHEET);
  sh.appendRow(PURCHASE_HEADERS);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, PURCHASE_HEADERS.length).setFontWeight('bold');
  const n = sh.getMaxRows() - 1, col = c => sh.getRange(2, c + 1, n, 1);
  col(PU.date).setNumberFormat('yyyy-mm-dd');
  col(PU.id).setNumberFormat('@');
  col(PU.cur).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['RMB', 'SGD'], true).build());
  col(PU.inb).insertCheckboxes();
  // 自动计算：商品金额 = 数量 × 单价 × 汇率（SGD 不换算；币种留空按 RMB；汇率留空用当天 RMB→SGD 汇率）
  sh.getRange(2, PU.amt + 1).setFormula('=ARRAYFORMULA(IF(E2:E="","",ROUND(E2:E*F2:F*IF(G2:G="SGD",1,IF(H2:H="",GOOGLEFINANCE("CURRENCY:CNYSGD"),H2:H)),2)))');
  sh.getRange(2, PU.total + 1).setFormula('=ARRAYFORMULA(IF((E2:E="")*(J2:J=""),"",IF(I2:I="",0,I2:I)+IF(J2:J="",0,J2:J)))');
  col(PU.amt).setNumberFormat('0.00'); col(PU.extra).setNumberFormat('0.00'); col(PU.total).setNumberFormat('0.00');
  sh.hideColumns(PU.flag + 1);
  refreshPurchaseList_(sh);
  return sh;
}

// 进货表「商品」列的下拉选项：商品名称 [规格]
const prodLabel_ = p => String(p.name).slice(0, 60) + ' [' + p.variant + ']';
function refreshPurchaseList_(sh) {
  sh = sh || purchaseSheet_();
  const pm = productMap_(), list = Object.keys(pm).map(k => prodLabel_(pm[k]));
  if (!list.length) return;
  sh.getRange(2, PU.prod + 1, sh.getMaxRows() - 1, 1)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(true).build());
}

// 进货表被编辑时：选了商品 → 自动填商品ID和规格；勾选「已入库」→ 数量加进库存（取消勾选则扣回）
function purchaseEdit_(sh, row, col) {
  const v = sh.getRange(row, 1, 1, PURCHASE_HEADERS.length).getValues()[0];
  if (col === PU.prod + 1) {
    const pm = productMap_(), hit = Object.keys(pm).map(k => pm[k]).find(p => prodLabel_(p) === String(v[PU.prod]));
    sh.getRange(row, PU.id + 1, 1, 2).setValues([[hit ? hit.id : '', hit ? hit.variant : '']]);
    if (!v[PU.date]) sh.getRange(row, PU.date + 1).setValue(new Date());
    return;
  }
  if (col !== PU.inb + 1) return;
  const ticked = v[PU.inb] === true, done = v[PU.flag] === 'Y';
  const line = [{ id: String(v[PU.id]), variant: String(v[PU.variant]), qty: Math.floor(Number(v[PU.qty]) || 0) }];
  if (!line[0].id || line[0].qty <= 0) return;
  const when = Utilities.formatDate(v[PU.date] instanceof Date ? v[PU.date] : new Date(), 'Asia/Singapore', 'yyyy-MM-dd');
  if (ticked && !done) { adjust_(line, +1, '进货入库 ' + when); sh.getRange(row, PU.flag + 1).setValue('Y'); }
  if (!ticked && done) { adjust_(line, -1, '撤销进货入库 ' + when); sh.getRange(row, PU.flag + 1).setValue(''); }
}
const key_ = (id, variant) => String(id).trim() + '|' + String(variant).trim();

function rows_() { return sheet_().getDataRange().getValues(); }

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  if (e && e.parameter && e.parameter.code && e.parameter.shop_id) return shopeeAuthCallback_(e);   // Shopee 授权回调
  if (e && e.parameter && e.parameter.action === 'stock') { const pm = productMap_(); return json_({ ok: true, stock: available_(), weight: pick_(pm, 'weight'), price: pick_(pm, 'price') }); }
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
  const lines = cleanLines_(o.lines);
  const avail = available_(), want = {};
  lines.forEach(l => { const k = key_(l.id, l.variant); want[k] = (want[k] || 0) + l.qty; });
  const short = Object.keys(want).filter(k => k in avail && avail[k] < want[k]);
  if (short.length) return { ok: false, reason: 'stock', stock: avail };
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
  row[C['来源']] = '网站';
  row[C['明细']] = JSON.stringify(lines);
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
  let warn = [];
  try {
    warn = adjust_(parseLines_(r[C['明细']]), -1, '网站订单 ' + orderNo);
    sh.getRange(i + 1, C['库存已扣'] + 1).setValue('Y');
  } catch (err) { console.error('stock failed', err); }
  try { notify_(r, sh.getParent().getUrl(), warn); } catch (err) { console.error('notify failed', err); }  // 邮件失败不影响下单
  return { ok: true, orderNo: orderNo };
}

// 新订单邮件通知
function notify_(r, sheetUrl, warn) {
  const get = k => String(r[C[k]] == null ? '' : r[C[k]]).trim();
  const money = k => 'S$' + (Number(r[C[k]]) || 0).toFixed(2);
  const fee = Number(r[C['运费']]) || 0;
  const contact = get('确认方式') === 'Email' ? 'Email: ' + get('邮箱') : 'WhatsApp: ' + get('WhatsApp');
  const lines = [
    '订单号：' + get('订单号'),
    '状态：待核实（请在银行 App 核对到账）',
    (warn && warn.length) ? '\n⚠ 库存不足（扣减后为负数，请核实是否有货）：' + warn.join('；') : null,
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
  const opts = { name: "明月优选 Moon Select" };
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

// ---------- 库存 ----------
function cleanLines_(a) {
  return (Array.isArray(a) ? a : []).slice(0, 100).map(l => ({
    id: String(l && l.id || '').slice(0, 40), variant: String(l && l.variant || '').slice(0, 200),
    qty: Math.max(0, Math.floor(Number(l && l.qty) || 0)),
  })).filter(l => l.id && l.qty > 0);
}
function parseLines_(x) { try { return cleanLines_(JSON.parse(x || '[]')); } catch (e) { return []; } }

// 产品总表：{ key: { row, name, cat, price, weight, model } }
function productMap_() {
  const v = productSheet_().getDataRange().getValues(), m = {};
  for (let i = 1; i < v.length; i++) {
    if (!String(v[i][PC.id]).trim()) continue;
    m[key_(v[i][PC.id], v[i][PC.variant])] = { row: i + 1, id: String(v[i][PC.id]).trim(), variant: String(v[i][PC.variant]).trim(),
      name: v[i][PC.name], cat: v[i][PC.cat], price: Number(v[i][PC.price]) || 0, weight: Number(v[i][PC.weight]) || 0,
      model: String(v[i][PC.model]).trim() };
  }
  return m;
}
function pick_(pm, f) {
  const out = {};
  Object.keys(pm).forEach(k => { if (pm[k][f] > 0) out[k] = pm[k][f]; });
  return out;
}

// 库存表：{ key: { row, qty, name, model } }（Shopee 规格 ID 取自产品总表）
function stockMap_() {
  const v = stockSheet_().getDataRange().getValues(), m = {}, pm = productMap_();
  for (let i = 1; i < v.length; i++) {
    if (!String(v[i][SC.id]).trim()) continue;
    m[key_(v[i][SC.id], v[i][SC.variant])] = { row: i + 1, qty: Number(v[i][SC.qty]) || 0, name: v[i][SC.name],
      id: String(v[i][SC.id]).trim(), variant: String(v[i][SC.variant]).trim(),
      dirty: v[i][SC.dirty] === 'Y' };
    const p = pm[key_(v[i][SC.id], v[i][SC.variant])];
    m[key_(v[i][SC.id], v[i][SC.variant])].model = p ? p.model : '';
  }
  return m;
}

// 可卖数量 = 库存数量 − 正在付款页（未超时）的预留
function available_() {
  const m = stockMap_(), out = {};
  Object.keys(m).forEach(k => out[k] = m[k].qty);
  const v = rows_(), cutoff = Date.now() - HOLD_MINUTES * 60000;
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][C['状态']]) !== '待付款' || String(v[i][C['来源']]) === 'Shopee') continue;   // Shopee 订单已直接扣库存
    const t = v[i][C['下单时间']];
    if (!(t instanceof Date) || t.getTime() < cutoff) continue;
    parseLines_(v[i][C['明细']]).forEach(l => { const k = key_(l.id, l.variant); if (k in out) out[k] -= l.qty; });
  }
  Object.keys(out).forEach(k => out[k] = Math.max(0, out[k]));
  return out;
}

// 按订单明细加 / 减库存，写入库存记录；返回扣成负数的商品
// fromShopee = 这次变动来自 Shopee 订单（Shopee 自己已经扣过，不需要再推送给 Shopee）
function adjust_(lines, sign, reason, fromShopee) {
  if (!lines.length) return [];
  const sh = stockSheet_(), m = stockMap_(), log = [], warn = [], now = new Date();
  lines.forEach(l => {
    const s = m[key_(l.id, l.variant)];
    if (!s) return;                        // 没列入库存表 = 不限库存
    s.qty += sign * l.qty;
    sh.getRange(s.row, SC.qty + 1, 1, 2).setValues([[s.qty, now]]);
    if (!fromShopee) sh.getRange(s.row, SC.dirty + 1).setValue('Y');
    log.push([now, s.id, s.variant, s.name, sign * l.qty, s.qty, reason]);
    if (s.qty < 0) warn.push(s.name + ' [' + s.variant + '] ' + s.qty);
  });
  if (log.length) { const lg = logSheet_(); lg.getRange(lg.getLastRow() + 1, 1, log.length, LOG_HEADERS.length).setValues(log); }
  return warn;
}

// 表格菜单
function onOpen() {
  SpreadsheetApp.getUi().createMenu('明月优选')
    .addItem('同步商品列表到产品总表和库存表', 'syncProducts')
    .addItem('打开 / 更新进货记录表', 'setupPurchases')
    .addSeparator()
    .addItem('Shopee ① 填写开发者信息', 'shopeeSetup')
    .addItem('Shopee ② 授权连接店铺', 'shopeeConnect')
    .addItem('Shopee ③ 自动匹配规格 ID', 'shopeeMatchModels')
    .addItem('Shopee ④ 把库存表数量全部推送到 Shopee', 'shopeePushAll')
    .addItem('Shopee ⑤ 开启自动同步（每 5 分钟）', 'shopeeEnable')
    .addItem('Shopee 立即同步一次', 'shopeeSync')
    .addItem('Shopee 停止自动同步', 'shopeeDisable')
    .addToUi();
}

// 从网站读取所有商品和规格，把库存表里没有的加进去（已有的不改动）
function syncProducts() {
  const txt = UrlFetchApp.fetch(SHOP_URL + 'products.js?t=' + Date.now()).getContentText();
  const list = JSON.parse(txt.slice(txt.indexOf('['), txt.lastIndexOf(']') + 1));
  const CAT = { meat: '肉脯卤味', fruitnut: '果干坚果', snack: '饼干零食', drink: '饮品', ready: '方便速食', pantry: '粮油调味' };
  const psh = productSheet_(), pm = productMap_(), ssh = stockSheet_(), sm = stockMap_(), now = new Date(), addP = [], addS = [];
  list.forEach(p => (p.v || []).forEach(v => {
    const k = key_(p.id, v.n);
    if (!(k in pm)) addP.push([String(p.id), v.n, p.name, CAT[p.cat] || p.cat || '', Number(v.p) || '', '', '']);
    if (!(k in sm)) addS.push([String(p.id), v.n, p.name, Number(v.s) || 0, now, '']);
  }));
  if (addP.length) psh.getRange(psh.getLastRow() + 1, 1, addP.length, PRODUCT_HEADERS.length).setValues(addP);
  if (addS.length) ssh.getRange(ssh.getLastRow() + 1, 1, addS.length, STOCK_HEADERS.length).setValues(addS);
  refreshPurchaseList_();
  const msg = (addP.length || addS.length)
    ? '产品总表新增 ' + addP.length + ' 个规格，库存表新增 ' + addS.length + ' 个规格。\n请在「产品总表」填写每个规格的「重量(kg)」（网站按总重量算运费），并在「库存」表按实际库存核对数量。'
    : '产品总表和库存表都已是最新，没有新商品。';
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { console.log(msg); }
}

// 你在表格里手动修改时：
//  - 订单状态改成「取消」→ 自动加回库存；从「取消」改回 → 重新扣减
//  - 改「库存数量」→ 记到库存记录，并标记待推送 Shopee
function setupPurchases() {
  const sh = purchaseSheet_();
  refreshPurchaseList_(sh);
  SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(sh);
}

function onEdit(e) {
  const r = e.range, sh = r.getSheet(), name = sh.getName();
  if (r.getNumRows() !== 1 || r.getNumColumns() !== 1 || r.getRow() < 2) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (name === SHEET_NAME && r.getColumn() === C['状态'] + 1 &&
        sh.getRange(r.getRow(), C['来源'] + 1).getValue() !== 'Shopee') {   // Shopee 订单的库存由同步自动处理
      const row = r.getRow(), flag = sh.getRange(row, C['库存已扣'] + 1);
      const no = sh.getRange(row, C['订单号'] + 1).getValue();
      const lines = parseLines_(sh.getRange(row, C['明细'] + 1).getValue());
      if (e.value === '取消' && flag.getValue() === 'Y') {
        adjust_(lines, +1, '订单取消 ' + no); flag.setValue('');
      } else if (['待核实', '已确认', '已送达'].indexOf(e.value) >= 0 && no && flag.getValue() !== 'Y') {
        adjust_(lines, -1, '订单恢复 ' + no); flag.setValue('Y');
      }
    }
    if (name === PURCHASE_SHEET) purchaseEdit_(sh, r.getRow(), r.getColumn());
    if (name === STOCK_SHEET && r.getColumn() === SC.qty + 1) {
      const row = r.getRow(), v = sh.getRange(row, 1, 1, STOCK_HEADERS.length).getValues()[0];
      const nv = Number(e.value) || 0, ov = Number(e.oldValue) || 0;
      sh.getRange(row, SC.time + 1).setValue(new Date());
      sh.getRange(row, SC.dirty + 1).setValue('Y');   // 下次同步时推送给 Shopee
      logSheet_().appendRow([new Date(), v[SC.id], v[SC.variant], v[SC.name], nv - ov, nv, '手动修改']);
    }
  } finally {
    lock.releaseLock();
  }
}

// 订单号：MC + 年月日 + 当天序号，例如 MC261201-003
function nextOrderNo_(v) {
  const day = Utilities.formatDate(new Date(), 'Asia/Singapore', 'yyMMdd');
  const prefix = 'MC' + day + '-';
  let n = 0;
  for (let i = 1; i < v.length; i++) if (String(v[i][C['订单号']]).indexOf(prefix) === 0) n++;
  return prefix + String(n + 1).padStart(3, '0');
}
