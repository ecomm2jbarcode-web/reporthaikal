/** Report Marketplace JB Barcode - backend Google Apps Script */
const CONFIG = {
  SHEET_GID: 512960960,
  PERBAIKI_RIBUAN: true, // "185.000" yang tersimpan sebagai 185 dibaca 185000
  // Nama header yang dikenali. Tambahkan nama lain di sini bila header berubah.
  KOLOM: {
    id: ['No. Pesanan', 'ID Pesanan'],
    status: ['Status Pesanan'],
    tgl: ['Waktu Pesanan Dibuat', 'Tanggal Pesanan Dibuat'],
    sku: ['Nomor Referensi SKU', 'No. Referensi SKU'],
    harga: ['Harga Setelah Diskon'],
    qty: ['Jumlah', 'Quantity'],
    vp: ['Voucher Ditanggung Penjual'],
    vs: ['Voucher Ditanggung Shopee'],
    retur: ['Returned quantity'], // opsional
    nama: ['Nama Produk'], // opsional
    batal: ['Status Pembatalan/ Pengembalian'] // opsional
  }
};
// Status yang tidak pernah masuk omzet
const BUANG = /batal|cancel|retur|refund|belum bayar|^pengembalian|pengembalian (dana|barang)/i;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Report Marketplace JB Barcode')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

const norm_ = s => String(s).toLowerCase().replace(/[^a-z0-9]/g, '');

// "185.000" -> 185000
function angka_(v) {
  if (typeof v === 'number') return v;
  let s = String(v).replace(/[^0-9.,-]/g, '');
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) s = s.replace(/\./g, '');
  return Number(s.replace(',', '.')) || 0;
}
function uang_(v) {
  return CONFIG.PERBAIKI_RIBUAN && typeof v === 'number' && v > 0 && v < 1000
    ? Math.round(v * 1000) : angka_(v);
}
// Nilai asli di bawah 1000 disimpan sebagai teks agar tidak ikut dikali 1000
const simpan_ = n => (n > 0 && n < 1000 ? String(n) : n);

function petaKolom_(header, sumber) {
  const h = header.map(norm_), col = {};
  Object.keys(CONFIG.KOLOM).forEach(k => {
    col[k] = CONFIG.KOLOM[k].map(n => h.indexOf(norm_(n))).find(i => i >= 0);
    if (col[k] === undefined && !['retur', 'nama', 'batal'].includes(k)) {
      throw new Error('Kolom "' + CONFIG.KOLOM[k][0] + '" tidak ditemukan di ' + sumber + '.');
    }
  });
  return col;
}

function bukaSheet_() {
  // Skrip yang dibuat dari spreadsheet memakai file itu; selain itu isi Script Property SPREADSHEET_ID
  const kode = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  const ss = kode ? SpreadsheetApp.openById(kode) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Isi SPREADSHEET_ID di Project Settings, bagian Script Properties.');
  const sheet = ss.getSheets().find(s => s.getSheetId() === CONFIG.SHEET_GID);
  if (!sheet) throw new Error('Sheet dengan gid ' + CONFIG.SHEET_GID + ' tidak ditemukan.');
  const values = sheet.getDataRange().getValues();
  return { sheet, values, col: petaKolom_(values[0], 'baris 1 sheet'), tz: ss.getSpreadsheetTimeZone() };
}

function getDashboardData() {
  try {
    const { values, col, tz } = bukaSheet_();
    let dibuang = 0, dikoreksi = 0;
    const uang = v => {
      const n = uang_(v);
      if (typeof v === 'number' && n !== v) dikoreksi++;
      return n;
    };
    const rows = [];
    values.slice(1).forEach(r => {
      const id = String(r[col.id]).trim();
      if (!id) return;
      let status = String(r[col.status]).trim();
      const qty = angka_(r[col.qty]) - (col.retur === undefined ? 0 : angka_(r[col.retur]));
      const disetujui = col.batal !== undefined && /disetujui|approved/i.test(r[col.batal]);
      if (BUANG.test(status) || disetujui || qty <= 0) { dibuang++; return; }
      if (/^pesanan diterima/i.test(status)) status = 'Diterima (masa retur)';
      rows.push({
        id, status, qty,
        nama: col.nama === undefined ? '' : String(r[col.nama]).trim(),
        ok: /selesai|terkirim|telah dikirim|diterima/i.test(status),
        tgl: tglIso_(r[col.tgl], tz),
        sku: String(r[col.sku]).trim() || '(Tanpa SKU)',
        harga: uang(r[col.harga]), vp: uang(r[col.vp]), vs: uang(r[col.vs])
      });
    });
    return { ok: true, rows, dibuang, dikoreksi };
  } catch (e) {
    console.error(e);
    return { ok: false, error: e.message };
  }
}

function tglIso_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const s = String(v).trim(), p = n => ('0' + n).slice(-2);
  let m = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  if (m) return m[1] + '-' + p(m[2]) + '-' + p(m[3]);
  m = s.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})/);
  return m ? m[3] + '-' + p(m[2]) + '-' + p(m[1]) : '';
}

/* ---------- Input data ---------- */

function denganKunci_(kerja) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const pesan = kerja();
    SpreadsheetApp.flush();
    return { ok: true, pesan };
  } catch (e) {
    console.error(e);
    return { ok: false, error: e.message };
  } finally {
    lock.releaseLock();
  }
}

function tulis_(sheet, baris) {
  const awal = sheet.getLastRow() + 1;
  const kurang = awal + baris.length - 1 - sheet.getMaxRows();
  if (kurang > 0) sheet.insertRowsAfter(sheet.getMaxRows(), kurang);
  const range = sheet.getRange(awal, 1, baris.length, baris[0].length);
  range.setNumberFormats(baris.map(r => r.map(v => (typeof v === 'number' ? '#,##0' : '@'))));
  // Teks dari luar yang diawali = + - @ tidak boleh dijalankan sebagai rumus
  range.setValues(baris.map(r => r.map(v =>
    typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : v)));
}

// Hapus dari bawah, per blok baris yang berurutan
function hapusBaris_(sheet, baris) {
  for (let i = baris.length - 1; i >= 0;) {
    let n = 1;
    while (baris[i - n] === baris[i] - n) n++;
    sheet.deleteRows(baris[i] - n + 1, n);
    i -= n;
  }
}

function tambahData(d) {
  return denganKunci_(() => {
    const { sheet, values, col } = bukaSheet_();
    const id = String(d.id).trim(), sku = String(d.sku).trim();
    if (!id || !sku || !d.tgl || angka_(d.harga) <= 0 || angka_(d.qty) <= 0) {
      throw new Error('Isi No. Pesanan, tanggal, SKU, harga, dan jumlah.');
    }
    if (values.some(r => String(r[col.id]).trim() === id && String(r[col.sku]).trim() === sku)) {
      throw new Error('Pesanan ' + id + ' dengan SKU ' + sku + ' sudah ada.');
    }
    const isi = {
      id, sku, status: d.status, tgl: d.tgl, qty: angka_(d.qty),
      harga: simpan_(angka_(d.harga)), vp: simpan_(angka_(d.vp)), vs: simpan_(angka_(d.vs))
    };
    const baris = values[0].map(() => '');
    Object.keys(isi).forEach(k => { baris[col[k]] = isi[k]; });
    tulis_(sheet, [baris]);
    return 'Pesanan ' + id + ' tersimpan.';
  });
}

// data = isi file (array baris), termasuk baris header
function imporData(data) {
  return denganKunci_(() => {
    const { sheet, values, col } = bukaSheet_();
    const namaId = CONFIG.KOLOM.id.map(norm_);
    const h = data.slice(0, 10).findIndex(r => r.some(c => namaId.includes(norm_(c))));
    if (h < 0) throw new Error('Header "No. Pesanan" tidak ditemukan di file.');
    const src = petaKolom_(data[h], 'file');
    const headerFile = data[h].map(norm_);
    const kolom = values[0].map((nama, i) => {
      const key = Object.keys(col).find(k => col[k] === i);
      return { key, j: key && src[key] !== undefined ? src[key] : headerFile.indexOf(norm_(nama)) };
    });
    const ids = new Set(), baru = [];
    data.slice(h + 1).forEach(r => {
      const id = String(r[src.id] || '').trim();
      if (!id || /\s/.test(id)) return; // baris kosong atau keterangan
      ids.add(id);
      baru.push(kolom.map(({ key, j }) => {
        const v = j >= 0 && r[j] !== undefined ? r[j] : '';
        if (key === 'qty' || key === 'retur') return angka_(v);
        if (key === 'harga' || key === 'vp' || key === 'vs') return simpan_(uang_(v));
        return String(v);
      }));
    });
    if (!baru.length) throw new Error('File tidak berisi pesanan.');
    const lama = [];
    values.forEach((r, i) => { if (i && ids.has(String(r[col.id]).trim())) lama.push(i + 1); });
    tulis_(sheet, baru); // tulis dulu, baru hapus versi lama (aman bila gagal di tengah)
    hapusBaris_(sheet, lama);
    return baru.length + ' baris diimpor, ' + lama.length + ' baris lama diganti.';
  });
}
