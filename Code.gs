/**
 * BACKEND KAS ANGGOTA — Google Apps Script
 * Cara pakai: lihat petunjuk di chat / README. Jalankan setup() sekali.
 */
const HEAD = {
  Anggota: ['ID','Nama','Tipe','Iuran','Mulai','HP','Alamat','PIN','Status'],
  Pembayaran: ['NoKuitansi','Tanggal','AnggotaID','Nama','Tipe','Periode','Jumlah','Metode','Catatan','Dicatat'],
  Kas: ['ID','Tanggal','Jenis','Kategori','Keterangan','Jumlah'],
  Pengaturan: ['Kunci','Nilai']
};
const TZ = Session.getScriptTimeZone();
const PUBLIC_KEYS = ['nama_organisasi','pon_anchor','pon_interval','tampil_saldo_anggota'];

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(n) { return ss_().getSheetByName(n); }

/** Jalankan SEKALI dari editor Apps Script untuk membuat semua sheet. */
function setup() {
  Object.keys(HEAD).forEach(function (n) {
    var sh = sheet_(n) || ss_().insertSheet(n);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, HEAD[n].length).setValues([HEAD[n]])
        .setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
    sh.getRange(1, 1, sh.getMaxRows(), HEAD[n].length).setNumberFormat('@');
  });
  var s = sheet_('Pengaturan');
  if (s.getLastRow() < 2) {
    s.getRange(2, 1, 6, 2).setValues([
      ['nama_organisasi', 'Kas Anggota'],
      ['admin_user', 'admin'],
      ['admin_pin', '123456'],
      ['pon_anchor', ''],
      ['pon_interval', '35'],
      ['tampil_saldo_anggota', 'ya']
    ]);
  }
}

function read_(n) {
  var v = sheet_(n).getDataRange().getValues();
  var h = v.shift();
  return v.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    var o = {};
    h.forEach(function (k, i) {
      var x = r[i];
      if (x instanceof Date) x = Utilities.formatDate(x, TZ, 'yyyy-MM-dd');
      o[k] = x;
    });
    if (o.Iuran !== undefined) o.Iuran = Number(o.Iuran) || 0;
    if (o.Jumlah !== undefined) o.Jumlah = Number(o.Jumlah) || 0;
    return o;
  });
}

function settings_() {
  var o = {};
  read_('Pengaturan').forEach(function (r) { o[r.Kunci] = String(r.Nilai); });
  return o;
}
function pub_(s) {
  var o = {};
  PUBLIC_KEYS.forEach(function (k) { o[k] = s[k] || ''; });
  return o;
}

function auth_(b, s) {
  var id = String(b.id || '').trim().toLowerCase(), pin = String(b.pin || '');
  if (id && id === String(s.admin_user).toLowerCase() && pin === String(s.admin_pin)) return { role: 'admin' };
  var m = read_('Anggota').filter(function (a) { return String(a.ID).toLowerCase() === id; })[0];
  if (m && String(m.PIN) === pin && String(m.Status || 'aktif') !== 'nonaktif') return { role: 'anggota', me: m };
  throw new Error('Login gagal: ID atau PIN salah');
}

function doGet() {
  return ContentService.createTextOutput('Kas Anggota API aktif').setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  var out;
  try {
    var b = JSON.parse(e.postData.contents);
    out = handle_(b);
  } catch (err) {
    out = { error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(b) {
  var s = settings_();
  var a = auth_(b, s);
  var act = b.action;
  if (act === 'login' || act === 'bootstrap') return bootstrap_(a, s);

  if (a.role !== 'admin') throw new Error('Hanya admin');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (act === 'addAnggota') return addAnggota_(b);
    if (act === 'updateAnggota') return updateAnggota_(b);
    if (act === 'addKas') return addKas_(b);
    if (act === 'delKas') return delKas_(b);
    if (act === 'addPembayaran') return addPembayaran_(b);
    if (act === 'saveSettings') return saveSettings_(b);
  } finally {
    lock.releaseLock();
  }
  throw new Error('Aksi tidak dikenal');
}

function saldo_() {
  var iur = read_('Pembayaran').reduce(function (t, x) { return t + x.Jumlah; }, 0);
  var k = read_('Kas'), masuk = 0, keluar = 0;
  k.forEach(function (x) { if (x.Jenis === 'masuk') masuk += x.Jumlah; else keluar += x.Jumlah; });
  return iur + masuk - keluar;
}

function bootstrap_(a, s) {
  if (a.role === 'admin') {
    var p = pub_(s); p.admin_user = s.admin_user;
    return { role: 'admin', settings: p, anggota: read_('Anggota'), pembayaran: read_('Pembayaran'), kas: read_('Kas') };
  }
  var me = a.me; var id = String(me.ID);
  var mine = read_('Pembayaran').filter(function (x) { return String(x.AnggotaID) === id; });
  var safe = {}; Object.keys(me).forEach(function (k) { if (k !== 'PIN') safe[k] = me[k]; });
  var out = { role: 'anggota', settings: pub_(s), me: safe, pembayaran: mine };
  if (String(s.tampil_saldo_anggota) === 'ya') out.saldo = saldo_();
  return out;
}

function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }

function addAnggota_(b) {
  if (!b.nama) throw new Error('Nama wajib diisi');
  var rows = read_('Anggota'), max = 0;
  rows.forEach(function (r) { var n = parseInt(String(r.ID).replace(/\D/g, ''), 10); if (n > max) max = n; });
  var id = 'A' + ('000' + (max + 1)).slice(-3);
  var pin = String(b.pin || Math.floor(1000 + Math.random() * 9000));
  var sh = sheet_('Anggota');
  sh.getRange(sh.getLastRow() + 1, 1, 1, 9).setValues([[
    id, b.nama, b.tipe === 'pon' ? 'pon' : 'bulanan', Number(b.iuran) || 0,
    b.mulai || today_(), b.hp || '', b.alamat || '', pin, 'aktif'
  ]]);
  return { ok: true, id: id, pin: pin };
}

function updateAnggota_(b) {
  var sh = sheet_('Anggota'), v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][0]) === String(b.id)) {
      var row = [b.id, b.nama, b.tipe === 'pon' ? 'pon' : 'bulanan', Number(b.iuran) || 0,
        b.mulai || v[i][4], b.hp || '', b.alamat || '', String(b.pin || v[i][7]), b.status === 'nonaktif' ? 'nonaktif' : 'aktif'];
      sh.getRange(i + 1, 1, 1, 9).setValues([row]);
      return { ok: true };
    }
  }
  throw new Error('Anggota tidak ditemukan');
}

function addKas_(b) {
  var jml = Number(b.jumlah);
  if (!(jml > 0)) throw new Error('Jumlah harus lebih dari 0');
  var sh = sheet_('Kas');
  var id = 'K' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
  sh.getRange(sh.getLastRow() + 1, 1, 1, 6).setValues([[
    id, b.tanggal || today_(), b.jenis === 'keluar' ? 'keluar' : 'masuk', b.kategori || '', b.keterangan || '', jml
  ]]);
  return { ok: true };
}

function delKas_(b) {
  var sh = sheet_('Kas'), v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][0]) === String(b.id)) { sh.deleteRow(i + 1); return { ok: true }; }
  }
  throw new Error('Data kas tidak ditemukan');
}

function addPembayaran_(b) {
  var m = read_('Anggota').filter(function (a) { return String(a.ID) === String(b.anggotaId); })[0];
  if (!m) throw new Error('Anggota tidak ditemukan');
  if (!b.periods || !b.periods.length) throw new Error('Pilih minimal satu periode');
  var per = Number(b.jumlah);
  if (!(per > 0)) throw new Error('Jumlah harus lebih dari 0');
  var pay = read_('Pembayaran');
  var paid = {};
  pay.forEach(function (p) { if (String(p.AnggotaID) === String(m.ID)) paid[String(p.Periode)] = 1; });
  b.periods.forEach(function (p) { if (paid[p]) throw new Error('Periode ' + p + ' sudah dibayar'); });
  var tgl = b.tanggal || today_();
  var yr = tgl.slice(0, 4);
  var nos = {};
  pay.forEach(function (p) { nos[p.NoKuitansi] = 1; });
  var seq = Object.keys(nos).filter(function (n) { return n.indexOf('KW-' + yr) === 0; }).length + 1;
  var no = 'KW-' + yr + '-' + ('0000' + seq).slice(-4);
  var now = new Date().toISOString();
  var rows = b.periods.map(function (p) {
    return [no, tgl, m.ID, m.Nama, m.Tipe, p, per, b.metode || 'Tunai', b.catatan || '', now];
  });
  var sh = sheet_('Pembayaran');
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, 10).setValues(rows);
  return { ok: true, no: no };
}

function saveSettings_(b) {
  var allowed = PUBLIC_KEYS.concat(['admin_pin']);
  var sh = sheet_('Pengaturan'), v = sh.getDataRange().getValues();
  allowed.forEach(function (k) {
    if (b[k] === undefined || b[k] === null) return;
    if (k === 'admin_pin' && String(b[k]).length < 4) return;
    var found = false;
    for (var i = 1; i < v.length; i++) {
      if (v[i][0] === k) { sh.getRange(i + 1, 2).setValue(String(b[k])); found = true; break; }
    }
    if (!found) sh.getRange(sh.getLastRow() + 1, 1, 1, 2).setValues([[k, String(b[k])]]);
  });
  return { ok: true };
}
