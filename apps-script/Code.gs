/**
 * ELA MENTARI – catatan invoice, klien dan uang masuk.
 * Kalkulator invoice (invoice.html) mengirim tiap invoice ke sini.
 * Rupiah → tab "Invoice IDR", dolar → tab "Invoice USD".
 * Tab "Klien" dan "Ringkasan" terisi otomatis.
 *
 * Kata sandi: isi ADMIN_KEY di bawah (atau Script property ADMIN_KEY).
 * Setelah menempel kode: jalankan setup sekali, lalu Deploy → Manage deployments → New version.
 */
const ADMIN_KEY = '';

const PAID = 'Sudah dibayar', UNPAID = 'Belum dibayar', QUOTE = 'Penawaran', CANCEL = 'Batal';
const STATUS = [UNPAID, PAID, QUOTE, CANCEL];
const TYPE = { quote: 'Penawaran', dp: 'DP 50%', final: 'Pelunasan 50%', full: 'Lunas 100%' };
// A Disimpan | B Nomor | C Jenis | D Tanggal | E Jatuh tempo | F Klien | G Instansi | H Kontak | I Item | J Subtotal | K Diskon | L Total | M Ditagih | N Status bayar
const INV_HEAD = ['Disimpan', 'Nomor', 'Jenis', 'Tanggal', 'Jatuh tempo', 'Klien', 'Instansi', 'Kontak', 'Item',
                  'Subtotal', 'Diskon', 'Total', 'Ditagih', 'Status bayar'];
const CLIENT_HEAD = ['Nama', 'Instansi', 'Kontak', 'Invoice pertama', 'Invoice terakhir',
                     'Diterima IDR', 'Diterima USD', 'Belum dibayar IDR', 'Belum dibayar USD'];
const MONTHS = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
const FMT = { IDR: '"Rp"#,##0', USD: '"$"#,##0.00' };

/** Jalankan sekali dari editor: memberi izin dan menyiapkan semua tab. */
function setup() {
  PropertiesService.getScriptProperties().deleteProperty('SEP');
  invSheet_('IDR');
  invSheet_('USD');
  const ss = book_(), old = ss.getSheetByName('Ringkasan');
  if (old) ss.deleteSheet(old);            // dibuat ulang dengan rumus yang benar
  summarySheet_();
  const kl = clientSheet_();
  for (let r = 2; r <= kl.getLastRow(); r++) clientFormulas_(kl, r);
  Logger.log('Sheet siap: ' + ss.getUrl() + ' (pemisah rumus "' + sep_() + '")');
}

// Pemisah argumen rumus mengikuti format Sheet: "," (mis. Inggris) atau ";" (mis. Indonesia).
function sep_() {
  const props = PropertiesService.getScriptProperties();
  let v = props.getProperty('SEP');
  if (v) return v;
  const ss = book_(), t = ss.insertSheet('_tes_rumus');
  t.getRange('A1').setFormula('=IF(TRUE,1,2)');
  SpreadsheetApp.flush();
  v = t.getRange('A1').getDisplayValue() === '1' ? ',' : ';';
  ss.deleteSheet(t);
  props.setProperty('SEP', v);
  return v;
}

// Semua koma di rumus di file ini adalah pemisah argumen.
function fx_(f) {
  return f.replace(/,/g, sep_());
}

function book_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.create('ELA MENTARI – Invoice & Klien');
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

function newSheet_(name, head) {
  const ss = book_();
  let sh = ss.getSheetByName(name);
  if (sh) return { sh: sh, created: false };
  sh = ss.insertSheet(name);
  sh.appendRow(head);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#353031').setFontColor('#fff9f1');
  return { sh: sh, created: true };
}

function invSheet_(cur) {
  const r = newSheet_('Invoice ' + cur, INV_HEAD), sh = r.sh;
  if (r.created) {
    sh.getRange('A2:A').setNumberFormat('d mmm yyyy hh:mm');
    sh.getRange('D2:E').setNumberFormat('d mmm yyyy');
    sh.getRange('J2:M').setNumberFormat(FMT[cur]);
    sh.getRange('N2:N').setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).setAllowInvalid(false).build());
    sh.setColumnWidth(9, 320);
  }
  return sh;
}

function clientSheet_() {
  const r = newSheet_('Klien', CLIENT_HEAD), sh = r.sh;
  if (r.created) {
    sh.getRange('D2:E').setNumberFormat('d mmm yyyy');
    sh.getRange('F2:F').setNumberFormat(FMT.IDR); sh.getRange('H2:H').setNumberFormat(FMT.IDR);
    sh.getRange('G2:G').setNumberFormat(FMT.USD); sh.getRange('I2:I').setNumberFormat(FMT.USD);
  }
  return sh;
}

function summarySheet_() {
  const ss = book_();
  if (ss.getSheetByName('Ringkasan')) return ss.getSheetByName('Ringkasan');
  const sh = ss.insertSheet('Ringkasan', 0);
  const sum = function (cur, status, extra) {
    return "SUMIFS('Invoice " + cur + "'!$M:$M,'Invoice " + cur + "'!$N:$N,\"" + status + "\"" + (extra || '') + ')';
  };
  const yr = function (cur) {
    return ",'Invoice " + cur + "'!$D:$D,\">=\"&DATE($B$1,1,1),'Invoice " + cur + "'!$D:$D,\"<\"&DATE($B$1+1,1,1)";
  };
  sh.getRange('A1:B1').setValues([['Tahun', new Date().getFullYear()]]);
  sh.getRange('A3:C3').setValues([['', 'Rupiah (IDR)', 'Dolar (USD)']]);
  sh.getRange('A4:A8').setValues([['Uang diterima (semua)'], ['Belum dibayar'], ['Uang diterima tahun ini'], ['Jumlah invoice'], ['Jumlah klien']]);
  sh.getRange('B4').setFormula(fx_('=' + sum('IDR', PAID)));
  sh.getRange('C4').setFormula(fx_('=' + sum('USD', PAID)));
  sh.getRange('B5').setFormula(fx_('=' + sum('IDR', UNPAID)));
  sh.getRange('C5').setFormula(fx_('=' + sum('USD', UNPAID)));
  sh.getRange('B6').setFormula(fx_('=' + sum('IDR', PAID, yr('IDR'))));
  sh.getRange('C6').setFormula(fx_('=' + sum('USD', PAID, yr('USD'))));
  sh.getRange('B7').setFormula("=COUNTA('Invoice IDR'!$B$2:$B)");
  sh.getRange('C7').setFormula("=COUNTA('Invoice USD'!$B$2:$B)");
  sh.getRange('B8').setFormula('=COUNTA(Klien!$A$2:$A)');
  sh.getRange('A10:C10').setValues([['Bulan (tahun di B1)', 'Diterima IDR', 'Diterima USD']]);
  for (let m = 1; m <= 12; m++) {
    const row = 10 + m;
    sh.getRange(row, 1).setValue(MONTHS[m - 1]);
    ['IDR', 'USD'].forEach(function (cur, i) {
      sh.getRange(row, 2 + i).setFormula(fx_('=' + sum(cur, PAID,
        ",'Invoice " + cur + "'!$D:$D,\">=\"&DATE($B$1," + m + ",1),'Invoice " + cur + "'!$D:$D,\"<\"&DATE($B$1," + (m + 1) + ",1)")));
    });
  }
  sh.getRange('B4:B6').setNumberFormat(FMT.IDR); sh.getRange('C4:C6').setNumberFormat(FMT.USD);
  sh.getRange('B11:B22').setNumberFormat(FMT.IDR); sh.getRange('C11:C22').setNumberFormat(FMT.USD);
  sh.getRange('A3:C3').setFontWeight('bold'); sh.getRange('A10:C10').setFontWeight('bold');
  sh.getRange('A1').setFontWeight('bold');
  sh.getRange('B4:C4').setFontWeight('bold').setBackground('#ffb347');
  sh.setColumnWidth(1, 220); sh.setColumnWidth(2, 160); sh.setColumnWidth(3, 160);
  return sh;
}

// Teks dari halaman: dipotong, dan tidak pernah dibaca sebagai rumus.
function txt_(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function day_(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : '';
}

function out_(o, cb) {
  const body = JSON.stringify(o);
  if (cb && /^[A-Za-z_$][\w$]{0,60}$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + body + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!p.p) return out_({ ok: true, service: 'ratecard' }, p.callback);
  let d;
  try { d = JSON.parse(p.p); } catch (err) { return out_({ ok: false, err: 'bad' }, p.callback); }
  return out_(handle_(d), p.callback);
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, err: 'bad' }); }
  return out_(handle_(d));
}

function handle_(d) {
  try {
    const key = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY') || ADMIN_KEY;
    if (!key || d.key !== key) { Utilities.sleep(800); return { ok: false, err: 'auth' }; }
    if (d.action === 'ping') return { ok: true, url: book_().getUrl(), sheet: book_().getName() };
    if (d.action === 'invoice') return invoice_(d);
    return { ok: false, err: 'bad' };
  } catch (err) {
    return { ok: false, err: 'server: ' + err.message };
  }
}

function invoice_(d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cur = d.cur === 'USD' ? 'USD' : 'IDR';
    const sh = invSheet_(cur);
    clientSheet_(); summarySheet_();
    const no = txt_(d.no, 60), jenis = TYPE[d.type] || txt_(d.type, 30), name = txt_(d.cname, 100);
    const status = d.type === 'quote' ? QUOTE : (d.paid ? PAID : UNPAID);
    const row = [new Date(), no, jenis, day_(d.date), day_(d.due), name, txt_(d.corg, 150), txt_(d.ccontact, 150),
                 txt_(d.items, 1000), Number(d.sub) || 0, Number(d.disc) || 0, Number(d.total) || 0, Number(d.billed) || 0, status];

    // Satu baris per nomor + jenis: DP dan pelunasan tercatat terpisah, menyimpan ulang memperbarui baris yang sama.
    const last = sh.getLastRow();
    let at = -1;
    if (last > 1) {
      const keys = sh.getRange(2, 2, last - 1, 2).getValues();
      for (let i = 0; i < keys.length; i++) if (String(keys[i][0]) === no && String(keys[i][1]) === jenis) { at = i + 2; break; }
    }
    if (at > 0) sh.getRange(at, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);

    if (name) client_(name, txt_(d.corg, 150), txt_(d.ccontact, 150), day_(d.date));
    return { ok: true, tab: 'Invoice ' + cur, updated: at > 0, url: book_().getUrl(), sheet: book_().getName() };
  } finally {
    lock.releaseLock();
  }
}

function client_(name, org, contact, date) {
  const sh = clientSheet_();
  const last = sh.getLastRow();
  let at = -1;
  if (last > 1) {
    const names = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < names.length; i++) if (String(names[i][0]).toLowerCase() === name.toLowerCase()) { at = i + 2; break; }
  }
  if (at > 0) {
    if (org) sh.getRange(at, 2).setValue(org);
    if (contact) sh.getRange(at, 3).setValue(contact);
    if (date) sh.getRange(at, 5).setValue(date);
    return;
  }
  const r = last + 1;
  sh.getRange(r, 1, 1, 9).setValues([[name, org, contact, date, date, '', '', '', '']]);
  clientFormulas_(sh, r);
}

function clientFormulas_(sh, r) {
  const f = function (cur, status) {
    return fx_("=SUMIFS('Invoice " + cur + "'!$M:$M,'Invoice " + cur + "'!$F:$F,$A" + r + ",'Invoice " + cur + "'!$N:$N,\"" + status + '")');
  };
  sh.getRange(r, 6, 1, 4).setFormulas([[f('IDR', PAID), f('USD', PAID), f('IDR', UNPAID), f('USD', UNPAID)]]);
}
