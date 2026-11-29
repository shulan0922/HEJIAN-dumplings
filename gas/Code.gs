/**
 * 島餃製造所｜線上訂單 → Google Sheet
 * 部署方式請見 README.md。
 *
 * 分頁：
 *   訂單      每張訂單一列（狀態可直接在下拉選單改）
 *   訂單明細  每個品項一列
 *   菜單      伺服器端的價格來源（以此為準，不信任瀏覽器傳來的價格）
 *   設定      免運門檻、運費、通知信箱、接單開關、門市名單
 */

const SHEET_ORDERS = '訂單';
const SHEET_ITEMS = '訂單明細';
const SHEET_MENU = '菜單';
const SHEET_SETTINGS = '設定';
const TZ = 'Asia/Taipei';
const STATUSES = ['新訂單', '製作中', '可取餐', '已完成', '已取消'];
const MODES = { takeaway: '外帶自取', dinein: '門市內用', delivery: '冷凍宅配' };

const ORDER_HEADERS = ['訂單編號', '建立時間', '狀態', '用餐方式', '取餐門市', '姓名', '手機', '宅配地址', '品項', '小計', '運費', '總計', '備註'];
const ITEM_HEADERS = ['訂單編號', '品項ID', '品名', '單價', '數量', '小計'];
const MENU_HEADERS = ['品項ID', '分類', '品名', '單價', '單位', '上架'];

// 首次執行 setup() 時寫入的預設菜單（之後以「菜單」分頁為準）
const MENU_SEED = [
  ["classic", "pan", "招牌鮮肉鍋貼", 80, "10 顆", true],
  ["chive", "pan", "韭香鮮肉鍋貼", 85, "10 顆", true],
  ["spicy", "pan", "椒麻招牌鍋貼", 95, "10 顆", true],
  ["cabbage", "dumpling", "高麗菜鮮肉水餃", 80, "10 顆", true],
  ["shrimp", "dumpling", "鮮蝦豬肉水餃", 120, "8 顆", true],
  ["veggie", "dumpling", "田園蔬食水餃", 85, "10 顆", true],
  ["soup", "soup", "暖心酸辣湯", 45, "1 碗", true],
  ["corn", "soup", "金黃玉米濃湯", 40, "1 碗", true],
  ["tea", "soup", "焙香烏龍冷茶", 35, "500 ml", true],
  ["cucumber", "side", "蒜香拍黃瓜", 40, "1 份", true],
  ["tofu", "side", "家常滷豆干", 35, "1 份", true],
  ["kimchi", "side", "手作黃金泡菜", 45, "1 份", true],
  ["gift", "gift", "招牌招財鍋貼禮盒", 580, "50 入", true]
];

const SETTINGS_SEED = [
  ['免運門檻', 1200],
  ['宅配運費', 150],
  ['通知信箱', ''],
  ['接單開關', 'TRUE'],
  ['門市', '大安旗艦店,信義概念店']
];

/* ───────── 第一次使用：在編輯器選 setup 並按「執行」 ───────── */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);

  const orders = getOrCreate_(ss, SHEET_ORDERS);
  writeHeader_(orders, ORDER_HEADERS);
  orders.getRange('A:A').setNumberFormat('@');
  orders.getRange('G:G').setNumberFormat('@');
  orders.getRange('B:B').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  orders.setColumnWidths(1, ORDER_HEADERS.length, 110);
  orders.setColumnWidth(9, 320);
  orders.setColumnWidth(13, 200);
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(false).build();
  orders.getRange('C2:C5000').setDataValidation(rule);
  const cf = orders.getConditionalFormatRules();
  const colors = { '新訂單': '#ffe3d4', '製作中': '#fff2c9', '可取餐': '#d9f2d9', '已完成': '#e6e6e6', '已取消': '#f3d4d4' };
  Object.keys(colors).forEach(function (k) {
    cf.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(k).setBackground(colors[k]).setRanges([orders.getRange('C2:C5000')]).build());
  });
  orders.setConditionalFormatRules(cf);

  const items = getOrCreate_(ss, SHEET_ITEMS);
  writeHeader_(items, ITEM_HEADERS);
  items.getRange('A:A').setNumberFormat('@');

  const menu = getOrCreate_(ss, SHEET_MENU);
  writeHeader_(menu, MENU_HEADERS);
  if (menu.getLastRow() < 2) menu.getRange(2, 1, MENU_SEED.length, MENU_HEADERS.length).setValues(MENU_SEED);

  const set = getOrCreate_(ss, SHEET_SETTINGS);
  if (set.getLastRow() < 1) set.getRange(1, 1, SETTINGS_SEED.length, 2).setValues(SETTINGS_SEED);
  set.setColumnWidth(1, 120); set.setColumnWidth(2, 320);

  const first = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (first && ss.getSheets().length > 1 && first.getLastRow() === 0) ss.deleteSheet(first);
  ss.setActiveSheet(orders);
  SpreadsheetApp.getUi().alert('設定完成！請到「設定」分頁填入通知信箱（可留白），然後部署為網頁應用程式。');
}

/* ───────── Web App 進入點 ───────── */
function doGet() {
  return json_({ ok: true, service: 'island-dumplings-orders' });
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    return json_(createOrder_(body));
  } catch (err) {
    console.error(err);
    return json_({ ok: false, message: '系統忙碌中，請稍後再試' });
  }
}

/* ───────── 建立訂單（純邏輯，方便測試） ───────── */
function createOrder_(body) {
  if (body.website) return { ok: true, orderNo: '-', total: 0 };           // 防機器人：隱藏欄位被填寫

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = readSettings_(ss);
  if (String(cfg['接單開關']).toUpperCase() === 'FALSE') return fail_('目前暫停線上接單，請稍後再試或直接來電');

  const mode = String(body.fulfillment || '');
  if (!MODES[mode]) return fail_('用餐方式不正確');
  const name = clean_(body.name, 40);
  if (!name) return fail_('請填寫聯絡姓名');
  const phone = String(body.phone || '').trim();
  if (!/^09\d{8}$/.test(phone)) return fail_('請輸入 09 開頭的 10 碼手機號碼');
  const address = clean_(body.address, 150);
  const note = clean_(body.note, 100);
  let store = '';
  if (mode === 'delivery') {
    if (!address) return fail_('請填寫宅配地址');
  } else {
    store = String(body.store || '');
    const stores = String(cfg['門市'] || '').split(/[,，]/).map(function (x) { return x.trim(); }).filter(Boolean);
    if (stores.length && stores.indexOf(store) < 0) return fail_('請選擇取餐門市');
  }

  // 品項：以菜單分頁的價格為準
  const menu = readMenu_(ss);
  const raw = Array.isArray(body.items) ? body.items : [];
  if (!raw.length || raw.length > 30) return fail_('購物車是空的');
  const seen = {}, lines = [];
  let subtotal = 0;
  for (let i = 0; i < raw.length; i++) {
    const id = String(raw[i].id || ''), qty = Number(raw[i].qty);
    const m = menu[id];
    if (!m || !m.active) return fail_('有品項已下架，請重新整理頁面');
    if (!Number.isInteger(qty) || qty < 1 || qty > 99) return fail_('品項數量不正確');
    if (seen[id]) return fail_('品項重複，請重新整理頁面');
    seen[id] = true;
    if (mode === 'delivery' && m.category !== 'gift') return fail_('宅配僅限冷凍禮盒');
    lines.push({ id: id, name: m.name, price: m.price, qty: qty, sum: m.price * qty });
    subtotal += m.price * qty;
  }
  const threshold = Number(cfg['免運門檻']) || 0, fee = Number(cfg['宅配運費']) || 0;
  const shipping = mode === 'delivery' && subtotal < threshold ? fee : 0;
  const total = subtotal + shipping;
  if (body.clientTotal !== undefined && Number(body.clientTotal) !== total) {
    return fail_('價格已更新，請重新整理頁面後再下單');
  }

  // 同一手機 10 分鐘最多 5 張，避免被洗單
  const cache = CacheService.getScriptCache(), rlKey = 'rl_' + phone;
  const hits = Number(cache.get(rlKey) || 0);
  if (hits >= 5) return fail_('送出次數過多，請稍後再試');
  cache.put(rlKey, String(hits + 1), 600);

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let orderNo;
  try {
    const now = new Date();
    const day = Utilities.formatDate(now, TZ, 'yyyyMMdd');
    const props = PropertiesService.getScriptProperties();
    const key = 'seq_' + day;
    const seq = Number(props.getProperty(key) || 0) + 1;
    props.setProperty(key, String(seq));
    orderNo = 'DJ' + day + '-' + ('000' + seq).slice(-3);

    const summary = lines.map(function (l) { return l.name + ' × ' + l.qty; }).join('、');
    ss.getSheetByName(SHEET_ORDERS).appendRow([orderNo, now, STATUSES[0], MODES[mode], store, name, phone, address, summary, subtotal, shipping, total, note]);
    const rows = lines.map(function (l) { return [orderNo, l.id, l.name, l.price, l.qty, l.sum]; });
    const items = ss.getSheetByName(SHEET_ITEMS);
    items.getRange(items.getLastRow() + 1, 1, rows.length, ITEM_HEADERS.length).setValues(rows);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  notify_(cfg['通知信箱'], orderNo, MODES[mode], store, name, phone, address, lines, shipping, total, note);
  return { ok: true, orderNo: orderNo, subtotal: subtotal, shipping: shipping, total: total };
}

/* ───────── 工具 ───────── */
function notify_(to, orderNo, mode, store, name, phone, address, lines, shipping, total, note) {
  if (!to) return;
  try {
    const list = lines.map(function (l) { return '・' + l.name + ' × ' + l.qty + '　NT$ ' + l.sum; }).join('\n');
    const where = store ? '取餐門市：' + store : '宅配地址：' + address;
    MailApp.sendEmail({
      to: to,
      subject: '【新訂單】' + orderNo + '｜' + mode + '｜NT$ ' + total,
      body: '有一筆新的線上訂單\n\n訂單編號：' + orderNo + '\n用餐方式：' + mode + '\n' + where + '\n姓名：' + name + '\n手機：' + phone +
        '\n\n' + list + '\n運費：NT$ ' + shipping + '\n總計：NT$ ' + total + (note ? '\n備註：' + note : '') +
        '\n\n請到 Google Sheet 的「訂單」分頁更新狀態。'
    });
  } catch (err) {
    console.error('通知信寄送失敗', err);      // 寄信失敗不影響訂單
  }
}

function readSettings_(ss) {
  const out = {}, sh = ss.getSheetByName(SHEET_SETTINGS);
  if (!sh || sh.getLastRow() < 1) return out;
  sh.getRange(1, 1, sh.getLastRow(), 2).getValues().forEach(function (r) { if (r[0]) out[String(r[0]).trim()] = r[1]; });
  return out;
}

function readMenu_(ss) {
  const out = {}, sh = ss.getSheetByName(SHEET_MENU);
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, MENU_HEADERS.length).getValues().forEach(function (r) {
    if (!r[0]) return;
    out[String(r[0]).trim()] = { category: String(r[1]).trim(), name: String(r[2]).trim(), price: Number(r[3]), active: String(r[5]).toUpperCase() !== 'FALSE' };
  });
  return out;
}

// 去頭尾空白、限制長度，並避免以 = + - @ 開頭被試算表當成公式執行
function clean_(v, max) {
  let s = String(v === undefined || v === null ? '' : v).trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function fail_(message) { return { ok: false, message: message }; }
function json_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function getOrCreate_(ss, name) { return ss.getSheetByName(name) || ss.insertSheet(name); }
function writeHeader_(sh, headers) {
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#352a23').setFontColor('#ffffff');
  sh.setFrozenRows(1);
}
