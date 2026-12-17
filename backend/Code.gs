/**
 * ٹی سٹور — آن لائن آرڈر کا سرور (گوگل ایپس اسکرپٹ)
 * یہ فائل گوگل شیٹ کے اندر Extensions > Apps Script میں پیسٹ کریں۔
 * نیچے والا پن ضرور بدلیں، اور یہی پن ایپ کی ترتیبات میں لکھیں۔
 */
const SHOP_KEY = '1234';

function doGet(e) { return out_(route_(e && e.parameter ? e.parameter : {})); }
function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (x) {}
  return out_(route_(p));
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function route_(p) {
  try {
    const a = p.action;
    if (a === 'ping') return { ok: true, keyOk: p.key === SHOP_KEY };
    if (a === 'catalog') return { ok: true, catalog: getCatalog_() };
    if (a === 'order') return placeOrder_(p.order);
    if (a === 'my') return myOrders_(p.phone);
    if (!a) return { ok: true, msg: 'Tea Store server is running' };
    if (p.key !== SHOP_KEY) return { ok: false, error: 'غلط پن' };
    if (a === 'publish') { writeChunks_('Catalog', typeof p.catalog === 'string' ? p.catalog : JSON.stringify(p.catalog)); return { ok: true }; }
    if (a === 'orders') return { ok: true, orders: listOrders_() };
    if (a === 'update') return updateOrder_(p);
    if (a === 'backup') { writeChunks_('Backup', p.data || ''); return { ok: true }; }
    if (a === 'restore') return { ok: true, data: readChunks_('Backup') };
    return { ok: false, error: 'نامعلوم کام' };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

/* ---------- شیٹ ---------- */
function ss_() {
  let s = SpreadsheetApp.getActiveSpreadsheet();
  if (s) return s;
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  s = SpreadsheetApp.create('Tea Store Data');
  props.setProperty('SHEET_ID', s.getId());
  return s;
}
const ORDER_HEAD = ['آرڈر نمبر', 'تاریخ', 'نام', 'فون', 'پتہ', 'علاقہ', 'اشیاء', 'ڈیلیوری', 'کل رقم', 'ادائیگی', 'ٹرانزیکشن', 'ادائیگی کی حالت', 'حالت', 'نوٹ', 'JSON'];
function sheet_(name, head) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); if (head) sh.appendRow(head); }
  return sh;
}
function writeChunks_(name, str) {
  const sh = sheet_(name);
  sh.clear();
  const size = 45000, rows = [];
  for (let i = 0; i < str.length; i += size) rows.push([str.substring(i, i + size)]);
  if (!rows.length) rows.push(['']);
  sh.getRange(1, 1, rows.length, 1).setNumberFormat('@').setValues(rows);
}
function readChunks_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh || sh.getLastRow() < 1) return '';
  return sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(function (r) { return r[0]; }).join('');
}
function getCatalog_() {
  const s = readChunks_('Catalog');
  return s ? JSON.parse(s) : null;
}
const phoneKey_ = function (p) { return String(p || '').replace(/\D/g, '').slice(-10); };
const W_ = function (g) {
  g = Math.round(g);
  const n = { 1000: '1 کلو', 500: 'آدھا کلو', 250: 'ایک پاؤ', 125: 'آدھا پاؤ', 750: 'تین پاؤ' };
  if (n[g]) return n[g];
  if (g >= 1000) return (g / 1000).toFixed(g % 100 ? 3 : 1).replace(/\.?0+$/, '') + ' کلو';
  return g + ' گرام';
};

/* ---------- نیا آرڈر ---------- */
function placeOrder_(o) {
  if (typeof o === 'string') o = JSON.parse(o);
  if (!o || !o.lines || !o.lines.length) return { ok: false, error: 'آرڈر خالی ہے' };
  if (!o.name || !phoneKey_(o.phone) || phoneKey_(o.phone).length < 10) return { ok: false, error: 'نام اور درست فون نمبر لکھیں' };
  if (!o.address) return { ok: false, error: 'پتہ لکھیں' };
  const cat = getCatalog_();
  if (!cat) return { ok: false, error: 'دکان کی ریٹ لسٹ ابھی آن لائن نہیں' };
  const items = {};
  cat.items.forEach(function (i) { items[i.id] = i; });
  const lines = [];
  let sub = 0;
  o.lines.forEach(function (l) {
    const it = items[l.id];
    if (!it) throw new Error('ایک چیز اب دستیاب نہیں، صفحہ دوبارہ کھولیں');
    let grams = 0, packs = 0, amount, qtyText;
    if (it.kind === 'pack') {
      packs = Math.max(1, Math.round(Number(l.packs) || 0));
      grams = packs * (it.packG || 0);
      amount = Math.round(it.price * packs);
      qtyText = packs + ' پیکٹ';
    } else {
      grams = Math.round(Number(l.grams) || 0);
      if (grams < 50) throw new Error('مقدار درست نہیں');
      amount = Math.round(it.price * grams / 1000);
      qtyText = W_(grams);
    }
    sub += amount;
    lines.push({ id: it.id, name: it.name, kind: it.kind, grams: grams, packs: packs, qtyText: qtyText, rate: it.price, amount: amount });
  });
  const areas = (cat.shop && cat.shop.areas) || [];
  const area = areas.filter(function (a) { return a.name === o.area; })[0] || areas[0] || { name: '', charge: 0 };
  const delivery = Number(area.charge) || 0;
  const minOrder = Number(cat.shop && cat.shop.minOrder) || 0;
  if (sub < minOrder) return { ok: false, error: 'کم از کم آرڈر ' + minOrder + ' روپے کا ہونا چاہیے' };
  const payMethod = ['cod', 'jazz', 'easy'].indexOf(o.payMethod) >= 0 ? o.payMethod : 'cod';

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const props = PropertiesService.getScriptProperties();
    const no = Number(props.getProperty('ORDER_SEQ') || 1000) + 1;
    props.setProperty('ORDER_SEQ', String(no));
    const rec = {
      no: no, date: new Date().toISOString(), name: String(o.name).slice(0, 80), phone: String(o.phone).slice(0, 20),
      address: String(o.address).slice(0, 250), area: area.name, lines: lines, sub: sub, delivery: delivery, total: sub + delivery,
      payMethod: payMethod, txn: String(o.txn || '').slice(0, 40), payStatus: payMethod === 'cod' ? '' : 'pending',
      status: 'new', note: String(o.note || '').slice(0, 250)
    };
    sheet_('Orders', ORDER_HEAD).appendRow([
      rec.no, new Date(), rec.name, "'" + rec.phone, rec.address, rec.area,
      lines.map(function (l) { return l.name + ' ' + l.qtyText; }).join('، '),
      rec.delivery, rec.total, payMethod, rec.txn, rec.payStatus, rec.status, rec.note, JSON.stringify(rec)
    ]);
    return { ok: true, no: no, total: rec.total, order: rec };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- آرڈرز کی فہرست ---------- */
function rows_() {
  const sh = sheet_('Orders', ORDER_HEAD);
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, ORDER_HEAD.length).getValues();
}
function rowToOrder_(r) {
  let o = {};
  try { o = JSON.parse(r[14]); } catch (x) {}
  o.no = Number(r[0]);
  o.payStatus = r[11];
  o.status = r[12];
  return o;
}
function listOrders_() {
  return rows_().slice(-300).map(rowToOrder_);
}
function myOrders_(phone) {
  const k = phoneKey_(phone);
  if (k.length < 10) return { ok: false, error: 'درست فون نمبر لکھیں' };
  const list = rows_().filter(function (r) { return phoneKey_(r[3]) === k; }).slice(-20).map(rowToOrder_);
  return { ok: true, orders: list };
}
function updateOrder_(p) {
  const sh = sheet_('Orders', ORDER_HEAD);
  const data = rows_();
  for (let i = 0; i < data.length; i++) {
    if (Number(data[i][0]) === Number(p.no)) {
      if (p.status) sh.getRange(i + 2, 13).setValue(p.status);
      if (p.payStatus) sh.getRange(i + 2, 12).setValue(p.payStatus);
      return { ok: true };
    }
  }
  return { ok: false, error: 'آرڈر نہیں ملا' };
}
