/**
 * Shopee 库存自动同步（和 order-backend.gs 放在同一个 Apps Script 项目里）
 *
 * 「库存」表是唯一的总库存：
 *  - 网站卖出   → 库存表自动扣减 → 推送新数量到 Shopee
 *  - Shopee 卖出 → 每 5 分钟拉取 Shopee 新订单 → 写进「订单」表（来源 Shopee）→ 库存表扣减（Shopee 自己已扣，不用再推）
 *  - Shopee 订单取消 → 库存表加回
 *  - 你手动改库存数量（补货、盘点）→ 推送到 Shopee
 *
 * 注意：开启同步后，请只在「库存」表里改库存，不要在 Shopee 卖家中心直接改，
 *       否则会被库存表的数量覆盖。
 *
 * 需要 Shopee Open Platform 开发者账号（open.shopee.com），拿到 Partner ID 和 Partner Key。
 */

const SHOPEE_HOST = 'https://partner.shopeemobile.com';
// Shopee 订单状态 → 订单表里的状态
const SHOPEE_STATUS = { UNPAID: '待付款', READY_TO_SHIP: '待发货', PROCESSED: '待发货', RETRY_SHIP: '待发货', IN_CANCEL: '待发货',
  SHIPPED: '已发货', TO_CONFIRM_RECEIVE: '已发货', COMPLETED: '已送达', CANCELLED: '取消', TO_RETURN: '退货' };
const SHOPEE_LOG_SHEET = 'Shopee同步日志';
const P_ = PropertiesService.getScriptProperties();

// ---------- 菜单功能 ----------

function shopeeSetup() {
  const ui = SpreadsheetApp.getUi();
  const a = ui.prompt('Shopee 开发者信息', '请输入 Partner ID（数字）', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  const b = ui.prompt('Shopee 开发者信息', '请输入 Partner Key', ui.ButtonSet.OK_CANCEL);
  if (b.getSelectedButton() !== ui.Button.OK) return;
  P_.setProperties({ PARTNER_ID: a.getResponseText().trim(), PARTNER_KEY: b.getResponseText().trim() });
  ui.alert('已保存。下一步：菜单「Shopee ② 授权连接店铺」。');
}

function shopeeConnect() {
  const url = ScriptApp.getService().getUrl();
  if (!url) { SpreadsheetApp.getUi().alert('请先把这个 Apps Script 部署成网页应用（部署 → 新部署 → 网页应用）。'); return; }
  const path = '/api/v2/shop/auth_partner', ts = now_();
  const link = SHOPEE_HOST + path + '?partner_id=' + pid_() + '&timestamp=' + ts + '&sign=' + sign_(path + ts) +
    '&redirect=' + encodeURIComponent(url);
  const html = HtmlService.createHtmlOutput('<p style="font-family:sans-serif">用你的 Shopee 卖家账号登录并授权：</p>' +
    '<p><a href="' + link + '" target="_blank" style="font-size:16px">👉 点这里授权 Shopee 店铺</a></p>' +
    '<p style="font-family:sans-serif;color:#666;font-size:13px">授权完成后页面会显示「连接成功」，然后回到表格继续第 ③ 步。</p>').setWidth(420).setHeight(180);
  SpreadsheetApp.getUi().showModalDialog(html, '连接 Shopee');
}

// 授权回调（由 doGet 调用）
function shopeeAuthCallback_(e) {
  try {
    const path = '/api/v2/auth/token/get', ts = now_();
    const j = fetchJson_(SHOPEE_HOST + path + '?partner_id=' + pid_() + '&timestamp=' + ts + '&sign=' + sign_(path + ts), 'post',
      { code: e.parameter.code, shop_id: Number(e.parameter.shop_id), partner_id: pid_() });
    saveToken_(j, e.parameter.shop_id);
    log_('授权成功，店铺 ID ' + e.parameter.shop_id);
    return HtmlService.createHtmlOutput('<h2 style="font-family:sans-serif">✅ 连接成功</h2><p style="font-family:sans-serif">可以关闭这个页面，回到表格继续。</p>');
  } catch (err) {
    return HtmlService.createHtmlOutput('<h2 style="font-family:sans-serif">❌ 连接失败</h2><pre>' + String(err) + '</pre>');
  }
}

// 按规格名称自动找到每一行对应的 Shopee 规格 ID
function shopeeMatchModels() {
  const sh = productSheet_(), m = productMap_(), byItem = {};
  Object.keys(m).forEach(k => (byItem[m[k].id] = byItem[m[k].id] || []).push(m[k]));
  let ok = 0; const miss = [];
  Object.keys(byItem).forEach(itemId => {
    const rows = byItem[itemId];
    let models;
    try { models = modelsOf_(itemId); } catch (err) { rows.forEach(r => miss.push(r.name + ' [' + r.variant + ']：' + err.message)); return; }
    rows.forEach(r => {
      let hit = null;
      if (models.length === 1 && rows.length === 1) hit = models[0];
      else hit = models.find(x => norm_(x.name) === norm_(r.variant)) || null;
      if (hit) { sh.getRange(r.row, PC.model + 1).setValue(String(hit.id)); ok++; }
      else miss.push(r.name.slice(0, 30) + ' [' + r.variant + ']（Shopee 规格：' + models.map(x => x.name).join(' / ') + '）');
    });
  });
  const msg = '已匹配 ' + ok + ' 个规格。' + (miss.length ? '\n\n以下没有匹配上，请在「产品总表」的「Shopee规格ID」列手动填写：\n' + miss.slice(0, 30).join('\n') : '');
  log_(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { console.log(msg); }
}

// 把库存表所有数量推送到 Shopee（第一次核对好库存后用）
function shopeePushAll() {
  const sh = stockSheet_(), n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, SC.dirty + 1, n, 1).setValue('Y');
  const r = pushStock_();
  const msg = '推送完成：成功 ' + r.ok + ' 个规格' + (r.fail.length ? '，失败 ' + r.fail.length + ' 个：\n' + r.fail.slice(0, 20).join('\n') : '。');
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { console.log(msg); }
}

function shopeeEnable() {
  if (!P_.getProperty('LAST_ORDER_SYNC')) P_.setProperty('LAST_ORDER_SYNC', String(now_()));   // 只同步开启之后的新订单
  shopeeDisable(true);
  ScriptApp.newTrigger('shopeeSync').timeBased().everyMinutes(5).create();
  log_('已开启自动同步（每 5 分钟）');
  try { SpreadsheetApp.getUi().alert('已开启：每 5 分钟自动同步一次。\n从现在起的 Shopee 新订单会自动扣减库存表。'); } catch (e) {}
}

function shopeeDisable(silent) {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'shopeeSync').forEach(t => ScriptApp.deleteTrigger(t));
  if (silent !== true) { log_('已停止自动同步'); try { SpreadsheetApp.getUi().alert('已停止自动同步。'); } catch (e) {} }
}

// 定时任务：先拉 Shopee 订单扣库存，再把其他来源的变动推送给 Shopee
function shopeeSync() {
  try { pullOrders_(); } catch (err) { log_('拉取订单失败：' + err.message); }
  try { const r = pushStock_(); if (r.ok || r.fail.length) log_('推送库存：成功 ' + r.ok + (r.fail.length ? '，失败 ' + r.fail.join('；') : '')); }
  catch (err) { log_('推送库存失败：' + err.message); }
}

// ---------- 订单 ----------

function pullOrders_() {
  const to = now_();
  let from = Number(P_.getProperty('LAST_ORDER_SYNC')) || to;
  from = Math.max(from - 600, to - 14 * 86400);           // 往前多看 10 分钟防漏单；Shopee 最多查 15 天
  const sns = [];
  let cursor = '';
  do {
    const j = api_('get', '/api/v2/order/get_order_list', { time_range_field: 'update_time', time_from: from, time_to: to,
      page_size: 100, cursor: cursor, response_optional_fields: 'order_status' });
    (j.response.order_list || []).forEach(o => sns.push(o.order_sn));
    cursor = j.response.more ? j.response.next_cursor : '';
  } while (cursor);

  const details = [];
  for (let i = 0; i < sns.length; i += 50) {
    const j = api_('get', '/api/v2/order/get_order_detail', { order_sn_list: sns.slice(i, i + 50).join(','),
      response_optional_fields: 'item_list,order_status,total_amount,buyer_username' });
    (j.response.order_list || []).forEach(o => details.push(o));
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    applyOrders_(details);
    P_.setProperty('LAST_ORDER_SYNC', String(to));
  } finally { lock.releaseLock(); }
}

// Shopee 订单写进「订单」表（来源 = Shopee），并按状态扣减 / 加回库存（每张订单只扣一次）
function applyOrders_(orders) {
  if (!orders.length) return;
  const osh = sheet_(), v = osh.getDataRange().getValues(), seen = {};
  for (let i = 1; i < v.length; i++) if (String(v[i][C['来源']]) === 'Shopee') seen[String(v[i][C['订单号']])] = i + 1;
  const m = stockMap_(), byModel = {};
  Object.keys(m).forEach(k => { if (m[k].model !== '') byModel[m[k].id + '#' + m[k].model] = m[k]; });

  orders.forEach(o => {
    const sn = String(o.order_sn), st = String(o.order_status), cancelled = st === 'CANCELLED';
    const zh = SHOPEE_STATUS[st] || st;
    const lines = [], miss = [], text = [];
    let sub = 0;
    (o.item_list || []).forEach(it => {
      const s = byModel[String(it.item_id) + '#' + String(it.model_id || 0)];
      const qty = Number(it.model_quantity_purchased) || 0;
      sub += (Number(it.model_discounted_price) || 0) * qty;
      text.push((it.item_name || it.item_id) + (it.model_name ? ' [' + it.model_name + ']' : '') + ' ×' + qty);
      if (s) lines.push({ id: s.id, variant: s.variant, qty: qty });
      else miss.push((it.item_name || it.item_id) + ' [' + (it.model_name || it.model_id) + '] ×' + qty);
    });
    if (miss.length) log_('订单 ' + sn + ' 有商品不在库存表 / 没填规格 ID，未扣减：' + miss.join('；'));
    const row = seen[sn];
    if (!row) {
      const deduct = !cancelled && lines.length > 0;
      if (deduct) adjust_(lines, -1, 'Shopee 订单 ' + sn, true);
      const r = new Array(HEADERS.length).fill('');
      r[C['下单时间']] = o.create_time ? new Date(o.create_time * 1000) : new Date();
      r[C['订单号']] = sn;
      r[C['状态']] = zh;
      r[C['应付总计']] = Number(o.total_amount) || '';
      r[C['姓名']] = o.buyer_username || '';
      r[C['取货方式']] = 'Shopee 物流';
      r[C['商品']] = text.join('\n');
      r[C['商品合计']] = sub ? +sub.toFixed(2) : '';
      r[C['备注']] = 'Shopee 状态：' + st;
      r[C['明细']] = JSON.stringify(lines);
      r[C['库存已扣']] = deduct ? 'Y' : '';
      r[C['来源']] = 'Shopee';
      osh.appendRow(r);
      seen[sn] = osh.getLastRow();
    } else {
      const flag = osh.getRange(row, C['库存已扣'] + 1);
      if (cancelled && flag.getValue() === 'Y') {
        adjust_(parseLines_(osh.getRange(row, C['明细'] + 1).getValue()), +1, 'Shopee 订单取消 ' + sn, false);   // 加回后要推送给 Shopee
        flag.setValue('');
      }
      osh.getRange(row, C['状态'] + 1).setValue(zh);
      osh.getRange(row, C['备注'] + 1).setValue('Shopee 状态：' + st);
    }
  });
}

// ---------- 推送库存 ----------

function pushStock_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let todo;
  try {
    const m = stockMap_();
    todo = Object.keys(m).map(k => m[k]).filter(s => s.dirty && s.model !== '');
  } finally { lock.releaseLock(); }
  if (!todo.length) return { ok: 0, fail: [] };

  const byItem = {};
  todo.forEach(s => (byItem[s.id] = byItem[s.id] || []).push(s));
  const done = [], fail = [];
  Object.keys(byItem).forEach(itemId => {
    const rows = byItem[itemId];
    try {
      const j = api_('post', '/api/v2/product/update_stock', null, {
        item_id: Number(itemId),
        stock_list: rows.map(s => ({ model_id: Number(s.model), seller_stock: [{ stock: Math.max(0, s.qty) }] })),
      });
      const failed = {};
      ((j.response && j.response.failure_list) || []).forEach(f => { failed[String(f.model_id)] = f.failed_reason || 'failed'; });
      rows.forEach(s => {
        if (failed[s.model]) fail.push(s.name.slice(0, 20) + ' [' + s.variant + ']：' + failed[s.model]);
        else done.push(s);
      });
    } catch (err) { rows.forEach(s => fail.push(s.name.slice(0, 20) + ' [' + s.variant + ']：' + err.message)); }
  });

  // 推送成功后清掉「待推送」——推送期间数量又变了的不清，下次再推
  lock.waitLock(20000);
  try {
    const sh = stockSheet_(), m2 = stockMap_();
    done.forEach(s => { const c = m2[key_(s.id, s.variant)]; if (c && c.qty === s.qty) sh.getRange(c.row, SC.dirty + 1).setValue(''); });
  } finally { lock.releaseLock(); }
  return { ok: done.length, fail: fail };
}

// ---------- Shopee API ----------

function modelsOf_(itemId) {
  const j = api_('get', '/api/v2/product/get_model_list', { item_id: itemId });
  const tv = (j.response && j.response.tier_variation) || [], models = (j.response && j.response.model) || [];
  if (!models.length) return [{ id: 0, name: '' }];                 // 没有规格的商品，规格 ID 为 0
  return models.map(x => ({
    id: x.model_id,
    name: x.model_name || (x.tier_index || []).map((ix, t) => tv[t] && tv[t].option_list[ix] ? tv[t].option_list[ix].option : '').join(','),
  }));
}

function api_(method, path, query, body) {
  const token = token_(), shop = P_.getProperty('SHOP_ID'), ts = now_();
  const q = Object.assign({ partner_id: pid_(), timestamp: ts, access_token: token, shop_id: shop,
    sign: sign_(path + ts + token + shop) }, query || {});
  const qs = Object.keys(q).filter(k => q[k] !== '' && q[k] != null).map(k => k + '=' + encodeURIComponent(q[k])).join('&');
  return fetchJson_(SHOPEE_HOST + path + '?' + qs, method, body);
}

function fetchJson_(url, method, body) {
  const opt = { method: method, muteHttpExceptions: true, contentType: 'application/json' };
  if (body) opt.payload = JSON.stringify(body);
  const res = UrlFetchApp.fetch(url, opt);
  let j;
  try { j = JSON.parse(res.getContentText()); } catch (e) { throw new Error('HTTP ' + res.getResponseCode() + ' ' + res.getContentText().slice(0, 200)); }
  if (j.error) throw new Error(j.error + ' ' + (j.message || ''));
  return j;
}

function token_() {
  const exp = Number(P_.getProperty('TOKEN_EXPIRE')) || 0;
  if (!P_.getProperty('REFRESH_TOKEN')) throw new Error('还没有授权连接 Shopee 店铺（菜单第 ② 步）');
  if (Date.now() < exp - 10 * 60000) return P_.getProperty('ACCESS_TOKEN');
  const path = '/api/v2/auth/access_token/get', ts = now_();
  const j = fetchJson_(SHOPEE_HOST + path + '?partner_id=' + pid_() + '&timestamp=' + ts + '&sign=' + sign_(path + ts), 'post',
    { refresh_token: P_.getProperty('REFRESH_TOKEN'), shop_id: Number(P_.getProperty('SHOP_ID')), partner_id: pid_() });
  saveToken_(j, P_.getProperty('SHOP_ID'));
  return j.access_token;
}

function saveToken_(j, shopId) {
  P_.setProperties({ ACCESS_TOKEN: j.access_token, REFRESH_TOKEN: j.refresh_token, SHOP_ID: String(shopId),
    TOKEN_EXPIRE: String(Date.now() + (Number(j.expire_in) || 14400) * 1000) });
}

function pid_() {
  const p = Number(P_.getProperty('PARTNER_ID'));
  if (!p) throw new Error('还没有填写 Shopee 开发者信息（菜单第 ① 步）');
  return p;
}

function sign_(rest) {
  const bytes = Utilities.computeHmacSha256Signature(String(pid_()) + rest, P_.getProperty('PARTNER_KEY'));
  return bytes.map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}

const now_ = () => Math.floor(Date.now() / 1000);
const norm_ = s => String(s || '').toLowerCase().replace(/[\s,，、/|_\-()（）\[\]]+/g, '');

function log_(msg) {
  const sh = simpleSheet_(SHOPEE_LOG_SHEET, ['时间', '内容'], []);
  sh.appendRow([new Date(), String(msg).slice(0, 5000)]);
  if (sh.getLastRow() > 2000) sh.deleteRows(2, 500);
}
