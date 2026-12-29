/** BACKEND - Scanner Kupon Zakat. Jalankan setup() satu kali. */
const PIN_ADMIN = 'ganti-pin-admin';     // ubah sebelum setup()
const PIN_PETUGAS = 'ganti-pin-petugas'; // ubah sebelum setup()

const SHEETS = {
  Penerima: ['id','kode','nama','kategori','alamat','hp','bantuan','status','waktu','petugas'],
  Kategori: ['nama'],
  Log: ['waktu','kode','nama','petugas','hasil']
};

function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(SHEETS).forEach(n => {
    const sh = ss.getSheetByName(n) || ss.insertSheet(n);
    sh.getRange(1, 1, sh.getMaxRows(), SHEETS[n].length).setNumberFormat('@');
    sh.getRange(1, 1, 1, SHEETS[n].length).setValues([SHEETS[n]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  if (!rows_('Kategori').length)
    ['Mustahiq Zakat','Yatim','Bantuan Konsumtif','Bantuan Jompo','Bantuan Guru Ngaji','Lainnya']
      .forEach(k => append_('Kategori', [{ nama: k }]));
  PropertiesService.getScriptProperties().setProperties({ PIN_ADMIN, PIN_PETUGAS });
}

function doGet() { return out_({ ok: true, pesan: 'API aktif' }); }

function doPost(e) {
  try {
    const q = JSON.parse(e.postData.contents);
    const p = PropertiesService.getScriptProperties();
    const role = q.pin === p.getProperty('PIN_ADMIN') ? 'admin'
      : q.pin === p.getProperty('PIN_PETUGAS') ? 'petugas' : null;
    if (!role) { Utilities.sleep(2000); throw new Error('PIN salah'); }
    if (q.action === 'login') return out_({ ok: true, role });
    if (q.action === 'scan') return out_(locked_(() => scan_(q.data)));
    if (role !== 'admin') throw new Error('Hanya untuk admin');

    const actions = { list: list_, save: save_, remove: remove_, reset: reset_,
      import: import_, addKategori: addKategori_, delKategori: delKategori_,
      saveTemplate: saveTemplate_ };
    if (!actions[q.action]) throw new Error('Aksi tidak dikenal');
    const result = q.action === 'list' ? list_() : locked_(() => actions[q.action](q.data));
    return out_(Object.assign({ ok: true }, result));
  } catch (err) {
    return out_({ ok: false, pesan: err.message });
  }
}

function scan_(d) {
  const all = rows_('Penerima');
  const r = all.find(x => x.kode === String(d.kode).trim());
  const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
  const log = hasil => append_('Log', [{ waktu: now, kode: d.kode, nama: r ? r.nama : '-', petugas: d.petugas, hasil }]);
  if (!r) { log('TIDAK TERDAFTAR'); return { ok: true, hasil: 'invalid' }; }
  if (r.status === 'SUDAH') { log('GANDA'); return { ok: true, hasil: 'ganda', penerima: r }; }
  Object.assign(r, { status: 'SUDAH', waktu: now, petugas: d.petugas });
  update_(r);
  log('DISALURKAN');
  return { ok: true, hasil: 'valid', penerima: r };
}

function list_() {
  const id = PropertiesService.getScriptProperties().getProperty('TEMPLATE_ID');
  return { ok: true,
    penerima: rows_('Penerima'),
    kategori: rows_('Kategori').map(k => k.nama),
    template: id ? JSON.parse(DriveApp.getFileById(id).getBlob().getDataAsString()) : null };
}

function baru_(d) {
  if (!String(d.nama || '').trim()) throw new Error('Nama wajib diisi');
  return { id: Utilities.getUuid(),
    kode: 'ZK-' + Utilities.getUuid().replace(/-/g, '').slice(0, 12).toUpperCase(),
    nama: d.nama, kategori: d.kategori || 'Lainnya', alamat: d.alamat || '',
    hp: d.hp || '', bantuan: d.bantuan || '', status: 'BELUM', waktu: '', petugas: '' };
}

function save_(d) {
  if (!d.id) { append_('Penerima', [baru_(d)]); return {}; }
  const r = find_(d.id);
  ['nama','kategori','alamat','hp','bantuan'].forEach(k => r[k] = d[k]);
  update_(r);
  return {};
}

function import_(list) {
  const data = list.filter(d => String(d.nama || '').trim()).map(baru_);
  const ada = rows_('Kategori').map(k => k.nama);
  [...new Set(data.map(d => d.kategori))].filter(k => !ada.includes(k))
    .forEach(k => append_('Kategori', [{ nama: k }]));
  append_('Penerima', data);
  return { jumlah: data.length };
}

function remove_(d) { sheet_('Penerima').deleteRow(find_(d.id)._row); return {}; }

function reset_(d) { // d.id = satu orang, 'all' = periode baru
  rows_('Penerima').filter(r => d.id === 'all' || r.id === d.id)
    .forEach(r => update_(Object.assign(r, { status: 'BELUM', waktu: '', petugas: '' })));
  return {};
}

function addKategori_(d) {
  if (d.nama && !rows_('Kategori').some(k => k.nama === d.nama)) append_('Kategori', [d]);
  return {};
}

function delKategori_(d) {
  if (rows_('Penerima').some(r => r.kategori === d.nama)) throw new Error('Kategori masih dipakai');
  const k = rows_('Kategori').find(x => x.nama === d.nama);
  if (k) sheet_('Kategori').deleteRow(k._row);
  return {};
}

function saveTemplate_(t) {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('TEMPLATE_ID');
  const json = JSON.stringify(t);
  if (id) DriveApp.getFileById(id).setContent(json);
  else p.setProperty('TEMPLATE_ID', DriveApp.createFile('template-kupon.json', json).getId());
  return {};
}

/* ---- util ---- */
function sheet_(n) { return SpreadsheetApp.getActive().getSheetByName(n); }
function rows_(n) {
  return sheet_(n).getDataRange().getDisplayValues().slice(1).map((v, i) => {
    const o = { _row: i + 2 };
    SHEETS[n].forEach((h, j) => o[h] = v[j]);
    return o;
  }).filter(o => o[SHEETS[n][0]]);
}
function clean_(v) { v = String(v == null ? '' : v); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function values_(n, o) { return SHEETS[n].map(h => clean_(o[h])); }
function append_(n, list) {
  if (!list.length) return;
  const sh = sheet_(n);
  const range = sh.getRange(sh.getLastRow() + 1, 1, list.length, SHEETS[n].length);
  range.setNumberFormat('@').setValues(list.map(o => values_(n, o)));
}
function update_(r) { sheet_('Penerima').getRange(r._row, 1, 1, SHEETS.Penerima.length).setValues([values_('Penerima', r)]); }
function find_(id) {
  const r = rows_('Penerima').find(x => x.id === id);
  if (!r) throw new Error('Data tidak ditemukan');
  return r;
}
function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000); // cegah dua petugas mengklaim kupon yang sama
  try { const res = fn(); SpreadsheetApp.flush(); return res; } finally { lock.releaseLock(); }
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
