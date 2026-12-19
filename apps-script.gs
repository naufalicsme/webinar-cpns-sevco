/**
 * Penerima pendaftaran Webinar Sevco → Google Sheet + Meta Conversions API (Lead)
 * Proyek Apps Script "Pendaftar Webinar Sevco" di akun naufalicsme.
 * Token CAPI TIDAK ditulis di kode: tempel di Sheet tab "Pengaturan" sel B2
 *   (token dari Events Manager → pixel Sevco → Settings → Conversions API)
 */
var SHEET_ID = '1TEWY0VYNZDAIvP-kA8OlJ-Q5VX5XAUdSbKk-69sLV2U';
var PIXEL_ID = '2400155904151372';
var KOLOM = ['waktu','nama','whatsapp','email','status','incaran','kota','pertanyaan',
  'utm_source','utm_medium','utm_campaign','utm_content','utm_term','fbclid','halaman','perangkat',
  'event_id','capi'];

// form=beacukai (LP /webinar-beacukai) → tab "Pendaftar Bea Cukai"; selain itu → tab "Pendaftar"
var TAB = { beacukai: 'Pendaftar Bea Cukai' };
var JUDUL = { beacukai: 'Webinar CPNS Bea Cukai' };

function lembar_(nama) {
  nama = nama || 'Pendaftar';
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName(nama) || ss.insertSheet(nama);
  if (sh.getLastRow() === 0) { sh.appendRow(KOLOM); sh.setFrozenRows(1); }
  var head = sh.getRange(1, 1, 1, KOLOM.length).getValues()[0];
  if (head.join() !== KOLOM.join()) sh.getRange(1, 1, 1, KOLOM.length).setValues([KOLOM]);
  return sh;
}

function sha_(v) {
  v = String(v || '').trim().toLowerCase();
  if (!v) return null;
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, v, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

function pengaturan_() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName('Pengaturan');
  if (!sh) {
    sh = ss.insertSheet('Pengaturan');
    sh.getRange('A1:B1').setValues([['Nama', 'Nilai']]).setFontWeight('bold');
    sh.getRange('A2:A3').setValues([['CAPI_TOKEN'], ['CAPI_TEST_CODE (opsional)']]);
    sh.getRange('C2').setValue('<- tempel token Conversions API pixel Sevco di B2');
    sh.setColumnWidth(1, 200); sh.setColumnWidth(2, 360);
  }
  return sh;
}

function setelan_(baris) {
  var v = String(pengaturan_().getRange('B' + baris).getValue() || '').trim();
  return v;
}

function capi_(p) {
  var token = setelan_(2) || PropertiesService.getScriptProperties().getProperty('CAPI_TOKEN');
  if (!token) return 'token belum diisi';
  var hp = String(p.whatsapp || '').replace(/\D/g, '').replace(/^0/, '62');
  var nama = String(p.nama || '').trim().split(/\s+/);
  var ud = {
    em: [sha_(p.email)], ph: [sha_(hp)],
    fn: [sha_(nama[0])], ln: [sha_(nama.length > 1 ? nama[nama.length - 1] : '')],
    ct: [sha_(String(p.kota || '').replace(/\s+/g, ''))], country: [sha_('id')],
    client_user_agent: p.perangkat || undefined, fbp: p.fbp || undefined, fbc: p.fbc || undefined
  };
  Object.keys(ud).forEach(function (k) {
    if (Array.isArray(ud[k]) && !ud[k][0]) delete ud[k];
    if (ud[k] === undefined) delete ud[k];
  });
  var body = { data: [{
    event_name: 'Lead', event_time: Math.floor(Date.now() / 1000), event_id: p.event_id || undefined,
    action_source: 'website', event_source_url: p.halaman || 'https://lolos-cpns.com/webinar-gratis/',
    user_data: ud, custom_data: { content_name: JUDUL[p.form] || 'Webinar CPNS Bea Cukai & Pajak' }
  }] };
  var tes = setelan_(3);
  if (tes) body.test_event_code = tes;
  var r = UrlFetchApp.fetch('https://graph.facebook.com/v24.0/' + PIXEL_ID + '/events?access_token=' + encodeURIComponent(token),
    { method: 'post', contentType: 'application/json', payload: JSON.stringify(body), muteHttpExceptions: true });
  var j = {}; try { j = JSON.parse(r.getContentText()); } catch (e) {}
  return r.getResponseCode() === 200 ? 'ok ' + (j.events_received || '') : 'gagal ' + r.getResponseCode() + ' ' + ((j.error || {}).message || '').slice(0, 120);
}

function doPost(e) {
  var p = e.parameter || {};
  p.waktu = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
  var c; try { c = capi_(p); } catch (err) { c = 'error ' + String(err).slice(0, 120); }
  p.capi = c;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = lembar_(TAB[p.form]);
    var row = KOLOM.map(function (k) { return k === 'whatsapp' && p[k] ? "'" + p[k] : (p[k] || ''); });
    sh.appendRow(row);
  } finally { lock.releaseLock(); }
  return ContentService.createTextOutput('ok');
}

function doGet() { return ContentService.createTextOutput('Endpoint pendaftaran Sevco aktif'); }

function siapkan() { lembar_(); lembar_(TAB.beacukai); pengaturan_(); }
