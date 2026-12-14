/**
 * Google Apps Script for the ELA MENTARI rate card.
 * - Public: the order form appends a row to the "Pesanan" tab.
 * - Admin (password = Script property ADMIN_KEY): read orders, save invoices to the "Invoice" tab.
 * Setup steps: see SETUP-SHEET.md in this repository.
 */
const ORDER_HEAD = ['Waktu', 'ID pesanan', 'Nama', 'Instansi / akun', 'Kontak', 'Paket', 'Jumlah video', 'Topik / materi', 'Tenggat', 'Bahasa', 'Status'];
const INV_HEAD = ['Disimpan', 'Nomor', 'Jenis', 'Tanggal', 'Jatuh tempo', 'Klien', 'Instansi', 'Kontak', 'Item', 'Mata uang', 'Subtotal', 'Diskon', 'Total', 'Ditagih', 'ID pesanan', 'Status bayar'];
const TYPE = { quote: 'Penawaran', dp: 'Invoice DP 50%', final: 'Invoice pelunasan', full: 'Invoice lunas 100%' };
const ORDER_STATUS = { quote: 'Penawaran dikirim', dp: 'Menunggu DP', final: 'Menunggu pelunasan', full: 'Menunggu pembayaran' };
const PKG = ['basic', 'standard', 'premium', 'akademik', 'unsure'];

// Run once from the editor (select "setup", then Run) to grant access and create the tabs.
function setup() {
  sheet_('Pesanan', ORDER_HEAD);
  sheet_('Invoice', INV_HEAD);
  Logger.log('Sheet ready: ' + book_().getUrl());
}

// Works both when the script is bound to a Sheet and when it is standalone.
function book_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.create('ELA MENTARI – Pesanan & Invoice');
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

function sheet_(name, head) {
  const ss = book_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(head);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
  }
  return sh;
}

// Text from the public form: trimmed, limited, and never read as a formula.
function txt_(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, service: 'ratecard' });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, err: 'bad' }); }

  try {
    if (d.action === 'order') return order_(d);
    const key = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
    if (!key || d.key !== key) { Utilities.sleep(800); return json_({ ok: false, err: 'auth' }); }
    if (d.action === 'login') return json_({ ok: true });
    if (d.action === 'orders') return orders_();
    if (d.action === 'invoice') return invoice_(d);
    return json_({ ok: false, err: 'bad' });
  } catch (err) {
    return json_({ ok: false, err: 'server: ' + err.message });
  }
}

function order_(d) {
  if (d.website) return json_({ ok: true, id: '' });            // spam trap
  const name = txt_(d.name, 100), contact = txt_(d.contact, 150);
  if (!name || !contact) return json_({ ok: false, err: 'missing' });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const id = 'ORD-' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyMMdd-HHmmss');
    const qty = Math.min(100, Math.max(1, parseInt(d.qty, 10) || 1));
    sheet_('Pesanan', ORDER_HEAD).appendRow([
      new Date(), id, name, txt_(d.org, 150), contact,
      PKG.indexOf(d.pkg) >= 0 ? d.pkg : 'unsure', qty,
      txt_(d.topic, 800), txt_(d.deadline, 20), d.lang === 'en' ? 'en' : 'id', 'Baru'
    ]);
    return json_({ ok: true, id: id });
  } finally {
    lock.releaseLock();
  }
}

function orders_() {
  const v = sheet_('Pesanan', ORDER_HEAD).getDataRange().getValues();
  v.shift();
  const rows = v.slice(-40).reverse().map(function (r) {
    return { time: r[0], id: r[1], name: r[2], org: r[3], contact: r[4], pkg: r[5], qty: r[6], topic: r[7],
             deadline: r[8] instanceof Date ? Utilities.formatDate(r[8], 'Asia/Jakarta', 'yyyy-MM-dd') : r[8],
             lang: r[9], status: r[10] };
  });
  return json_({ ok: true, rows: rows });
}

function invoice_(d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_('Invoice', INV_HEAD);
    const no = txt_(d.no, 60);
    const row = [new Date(), no, TYPE[d.type] || d.type, txt_(d.date, 20), txt_(d.due, 20), txt_(d.cname, 100),
                 txt_(d.corg, 150), txt_(d.ccontact, 150), txt_(d.items, 1000), txt_(d.cur, 3),
                 Number(d.sub) || 0, Number(d.disc) || 0, Number(d.total) || 0, Number(d.billed) || 0,
                 txt_(d.orderId, 40)];
    const nos = sh.getRange(1, 2, sh.getLastRow(), 1).getValues().map(function (r) { return String(r[0]); });
    const at = nos.indexOf(no);
    let updated = false;
    if (at > 0) {
      sh.getRange(at + 1, 1, 1, row.length).setValues([row]);   // keeps the "Status bayar" column
      updated = true;
    } else {
      sh.appendRow(row.concat(['Belum dibayar']));
    }
    if (d.orderId) {
      const os = sheet_('Pesanan', ORDER_HEAD);
      const ids = os.getRange(1, 2, os.getLastRow(), 1).getValues().map(function (r) { return String(r[0]); });
      const oi = ids.indexOf(String(d.orderId));
      if (oi > 0) os.getRange(oi + 1, 11).setValue(ORDER_STATUS[d.type] || 'Invoice dibuat');
    }
    return json_({ ok: true, updated: updated });
  } finally {
    lock.releaseLock();
  }
}
