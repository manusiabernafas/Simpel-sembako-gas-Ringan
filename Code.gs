/**
 * Backend Google Apps Script (Code.gs)
 * Aplikasi Toko SEMBAKO — Katalog, Kasir Ringan & CRUD Stok Multiplatform
 * Otomatis membuat Google Spreadsheet database saat pertama kali dijalankan.
 */

const SHEET_NAME = 'Stok_Sembako';

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Toko Sembako Berkah — Katalog & Manajemen Stok')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=5');
}

/**
 * Mengambil atau membuat otomatis Google Spreadsheet untuk database Sembako
 */
function getSheet_() {
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty('SEMBAKO_SS_ID');
  let ss = null;

  if (ssId) {
    try {
      ss = SpreadsheetApp.openById(ssId);
    } catch (e) {
      ss = null;
    }
  }

  if (!ss) {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  }

  if (!ss) {
    ss = SpreadsheetApp.create('Database_Toko_Sembako');
    props.setProperty('SEMBAKO_SS_ID', ss.getId());
  }

  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow([
      'ID', 'Nama_Barang', 'Kategori', 'Satuan',
      'Harga_Ecer', 'Harga_Grosir', 'Stok', 'Min_Stok'
    ]);
    sheet.getRange('A1:H1').setFontWeight('bold').setBackground('#E6F4EA');

    // Data awal sembako populer
    const sampleData = [
      ['SMB-101', 'Beras Ramos Setra 5 Kg', 'Beras', 'Karung 5kg', 74000, 71500, 28, 10],
      ['SMB-102', 'Minyak Goreng Kita 1 Liter', 'Minyak', 'Pouch 1L', 17000, 16200, 45, 15],
      ['SMB-103', 'Gula Pasir Putih 1 Kg', 'Gula', 'Bungkus 1kg', 18000, 17200, 32, 10],
      ['SMB-104', 'Telur Ayam Negeri', 'Telur', 'Kg', 28500, 27000, 14, 15],
      ['SMB-105', 'Indomie Goreng Original (1 Dus)', 'Mie Instan', 'Dus (40 pcs)', 116000, 113000, 18, 5],
      ['SMB-106', 'Gas LPG 3 Kg (Isi Ulang)', 'Gas & Galon', 'Tabung', 21000, 20000, 8, 10],
      ['SMB-107', 'Garam Dapur Beryodium 250g', 'Bumbu', 'Pcs', 3500, 3000, 50, 12],
      ['SMB-108', 'Sabun Cuci Piring 750ml', 'Kebersihan', 'Pouch', 13500, 12500, 22, 8]
    ];
    sheet.getRange(2, 1, sampleData.length, 8).setValues(sampleData);
  }

  return sheet;
}

/**
 * READ: Mengambil seluruh daftar barang sembako
 */
function getSembako() {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  return values
    .filter(row => row[0] !== '')
    .map(row => ({
      id: String(row[0]),
      nama: String(row[1]),
      kategori: String(row[2]),
      satuan: String(row[3]),
      hargaEcer: Number(row[4]) || 0,
      hargaGrosir: Number(row[5]) || 0,
      stok: Number(row[6]) || 0,
      minStok: Number(row[7]) || 5
    }));
}

/**
 * CREATE: Menambah barang sembako baru
 */
function tambahSembako(item) {
  const sheet = getSheet_();
  const id = 'SMB-' + Math.floor(100 + Math.random() * 900) + String(Date.now()).slice(-2);
  sheet.appendRow([
    id,
    item.nama.trim(),
    item.kategori,
    item.satuan.trim(),
    Number(item.hargaEcer) || 0,
    Number(item.hargaGrosir) || 0,
    Number(item.stok) || 0,
    Number(item.minStok) || 5
  ]);
  return { status: 'ok', message: 'Barang sembako berhasil ditambahkan!', data: getSembako() };
}

/**
 * UPDATE: Memperbarui detail barang sembako
 */
function ubahSembako(item) {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { status: 'error', message: 'Database kosong.' };

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(item.id)) {
      sheet.getRange(i + 2, 2, 1, 7).setValues([[
        item.nama.trim(),
        item.kategori,
        item.satuan.trim(),
        Number(item.hargaEcer) || 0,
        Number(item.hargaGrosir) || 0,
        Number(item.stok) || 0,
        Number(item.minStok) || 5
      ]]);
      return { status: 'ok', message: 'Data barang berhasil diperbarui!', data: getSembako() };
    }
  }
  return { status: 'error', message: 'ID barang tidak ditemukan.' };
}

/**
 * QUICK STOCK UPDATE: Tambah/Kurangi stok cepat (+1 / -1)
 */
function updateStokCepat(id, delta) {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { status: 'error', message: 'Database kosong.' };

  const data = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      const currentStok = Number(data[i][6]) || 0;
      const newStok = Math.max(0, currentStok + Number(delta));
      sheet.getRange(i + 2, 7).setValue(newStok);
      return { status: 'ok', message: 'Stok diperbarui menjadi ' + newStok, data: getSembako() };
    }
  }
  return { status: 'error', message: 'Barang tidak ditemukan.' };
}

/**
 * DELETE: Menghapus barang sembako
 */
function hapusSembako(id) {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { status: 'error', message: 'Database kosong.' };

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) {
      sheet.deleteRow(i + 2);
      return { status: 'ok', message: 'Barang berhasil dihapus dari daftar.', data: getSembako() };
    }
  }
  return { status: 'error', message: 'ID barang tidak ditemukan.' };
}
