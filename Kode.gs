/**
 * POS STC - backend Google Apps Script
 * Database: Spreadsheet dengan ID di bawah. Foto menu: Google Drive.
 * Sheet dan menu awal dibuat otomatis saat web pertama kali dibuka.
 */

const ID_SPREADSHEET = 'ISI_ID_SPREADSHEET_DI_SINI';
const NAMA_TOKO = 'STC';
const ZONA = 'Asia/Jakarta';
const FOLDER_MENU = ['FOLDER_FOTO', 'POS STC - Foto Menu'];
const FOLDER_BUKTI = ['FOLDER_BUKTI', 'POS STC - Bukti QRIS'];
const NAMA_INDUK = 'POS STC';
const PIN_AWAL = '0000';
const UKURAN = ['Regular', 'Medium', 'Large'];
const KOLOM = {
  Menu: ['ID', 'Nama', 'Regular', 'Medium', 'Large', 'FotoID', 'Tersedia'],
  Transaksi: ['ID', 'Waktu', 'JumlahCup', 'Total', 'Metode', 'Dibayar', 'Kembalian', 'Status', 'BuktiID'],
  Detail: ['TransaksiID', 'MenuID', 'Nama', 'Ukuran', 'Harga', 'Qty', 'Subtotal']
};

/* ---------- Setup dan halaman ---------- */

function setup() {
  const ss = buku_();
  ss.setSpreadsheetTimeZone(ZONA);
  Object.keys(KOLOM).forEach(function (nama) {
    if (ss.getSheetByName(nama)) return;
    const sheet = ss.insertSheet(nama);
    sheet.appendRow(KOLOM[nama]);
    sheet.setFrozenRows(1);
  });

  const menu = ss.getSheetByName('Menu');
  if (menu.getLastRow() < 2) {
    [
      ['Es Teh', 4000, 6000, 8000],
      ['Kopi Hitam', 6000, 8000, 10000],
      ['Thai Tea', 8000, 10000, 13000],
      ['Green Tea', 8000, 10000, 13000],
      ['Coffee Latte', 12000, 15000, 18000]
    ].forEach(function (m) {
      menu.appendRow([idBaru_('M')].concat(m, ['', true]));
    });
  }

  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('PIN')) props.setProperty('PIN', PIN_AWAL);
  folder_(FOLDER_MENU);
}

function doGet() {
  if (!PropertiesService.getScriptProperties().getProperty('FOLDER_FOTO')) denganKunci_(setup);
  if (!PropertiesService.getScriptProperties().getProperty('FOLDER_INDUK')) denganKunci_(rapikanDrive_);
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('POS ' + NAMA_TOKO)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- Kasir (tanpa login) ---------- */

function ambilMenu() {
  return { toko: NAMA_TOKO, menu: daftarMenu_() };
}

/** pesanan: {id, items:[{menuId, ukuran, qty}], metode, dibayar, total, bukti?: dataURL} */
function simpanTransaksi(pesanan) {
  return denganKunci_(function () {
    if (!pesanan || !/^T[\w-]{8,60}$/.test(pesanan.id)) throw new Error('Data transaksi tidak valid.');

    // Bila kasir menekan ulang karena koneksi putus, transaksi tidak tercatat dua kali.
    const lama = baca_('Transaksi').filter(function (t) { return t.ID === pesanan.id; })[0];
    if (lama) return struk_(lama, baca_('Detail'));

    if (!Array.isArray(pesanan.items) || !pesanan.items.length || pesanan.items.length > 100) {
      throw new Error('Pesanan masih kosong.');
    }
    const menu = {};
    daftarMenu_().forEach(function (m) { menu[m.id] = m; });

    let total = 0;
    let cup = 0;
    const baris = pesanan.items.map(function (it) {
      const m = menu[it.menuId];
      const qty = Number(it.qty);
      if (!m || !m.tersedia) throw new Error('Ada menu yang sudah tidak tersedia. Muat ulang menu.');
      if (UKURAN.indexOf(it.ukuran) < 0 || !m.harga[it.ukuran]) throw new Error('Ukuran ' + m.nama + ' tidak tersedia.');
      if (!Number.isInteger(qty) || qty < 1 || qty > 999) throw new Error('Jumlah ' + m.nama + ' tidak valid.');
      const harga = m.harga[it.ukuran];
      total += harga * qty;
      cup += qty;
      return [pesanan.id, m.id, m.nama, it.ukuran, harga, qty, harga * qty];
    });

    if (total !== Number(pesanan.total)) throw new Error('Harga menu baru saja berubah. Muat ulang menu.');
    if (['Cash', 'QRIS'].indexOf(pesanan.metode) < 0) throw new Error('Pilih metode pembayaran.');
    const dibayar = pesanan.metode === 'QRIS' ? total : Number(pesanan.dibayar);
    if (!Number.isFinite(dibayar) || dibayar < total) throw new Error('Uang yang diterima masih kurang.');

    const waktu = new Date();
    const buktiId = pesanan.metode === 'QRIS' && pesanan.bukti ? simpanFoto_(pesanan.bukti, namaBukti_(waktu), FOLDER_BUKTI) : '';
    const transaksi = sheet_('Transaksi');
    transaksi.getRange(1, 1, 1, KOLOM.Transaksi.length).setValues([KOLOM.Transaksi]);
    const detail = sheet_('Detail');
    detail.getRange(detail.getLastRow() + 1, 1, baris.length, KOLOM.Detail.length).setValues(baris);
    const trx = [pesanan.id, waktu, cup, total, pesanan.metode, dibayar, dibayar - total, 'Selesai', buktiId];
    transaksi.appendRow(trx);
    if (buktiId) tulisBukti_(transaksi, transaksi.getLastRow(), waktu, buktiId);
    return struk_(objek_(KOLOM.Transaksi, trx), baris.map(function (b) { return objek_(KOLOM.Detail, b); }));
  });
}

/* ---------- Admin (setiap fungsi memeriksa PIN) ---------- */

/** dari dan sampai: 'yyyy-MM-dd'. Bila kosong, 30 hari terakhir. */
function dataAdmin(pin, dari, sampai) {
  cekPin_(pin);
  const kini = new Date();
  const hari = tgl_(kini, 'yyyy-MM-dd');
  const pola = /^\d{4}-\d{2}-\d{2}$/;
  sampai = pola.test(sampai) ? sampai : hari;
  dari = pola.test(dari) ? dari : tgl_(new Date(kini.getTime() - 29 * 86400000), 'yyyy-MM-dd');
  if (dari > sampai) throw new Error('Tanggal awal harus sebelum tanggal akhir.');
  const hasil = {
    hari: { cup: 0, uang: 0, transaksi: 0 },
    bulan: { cup: 0, uang: 0, transaksi: 0 },
    pinAwal: String(pin) === PIN_AWAL,
    menu: daftarMenu_(),
    dari: dari,
    sampai: sampai
  };
  const detail = {};
  baca_('Detail').forEach(function (d) { (detail[d.TransaksiID] = detail[d.TransaksiID] || []).push(d); });
  const pilih = [];
  bacaTransaksi_().forEach(function (t) {
    if (!t.ID) return;
    const tanggal = tgl_(new Date(t.Waktu), 'yyyy-MM-dd');
    if (tanggal >= dari && tanggal <= sampai) pilih.push(struk_(t, detail[t.ID] || []));
    if (t.Status !== 'Selesai') return;
    if (tanggal.slice(0, 7) === hari.slice(0, 7)) tambah_(hasil.bulan, t);
    if (tanggal === hari) tambah_(hasil.hari, t);
  });
  hasil.transaksi = pilih.reverse();
  return hasil;
}

/** m: {id?, nama, harga:{Regular,Medium,Large}, tersedia, foto?: dataURL} */
function simpanMenu(pin, m) {
  cekPin_(pin);
  return denganKunci_(function () {
    const nama = String(m.nama || '').trim().replace(/^[=+\-@]+/, '').trim().slice(0, 40);
    if (!nama) throw new Error('Isi nama minuman.');
    const harga = UKURAN.map(function (u) {
      const h = Number(m.harga[u] || 0);
      if (!Number.isInteger(h) || h < 0 || h > 10000000) throw new Error('Harga ' + u + ' tidak valid.');
      return h;
    });
    if (!harga.some(Boolean)) throw new Error('Isi minimal satu harga.');

    const no = m.id ? barisMenu_(m.id) : 0;
    const sheet = sheet_('Menu');
    let fotoId = no ? sheet.getRange(no, 6, 1, 1).getValues()[0][0] : '';
    if (m.foto) {
      const baru = simpanFoto_(m.foto, nama, FOLDER_MENU);
      buangFoto_(fotoId);
      fotoId = baru;
    }
    const isi = [m.id || idBaru_('M'), nama].concat(harga, [fotoId, m.tersedia !== false]);
    if (no) sheet.getRange(no, 1, 1, isi.length).setValues([isi]);
    else sheet.appendRow(isi);
    return daftarMenu_();
  });
}

function hapusMenu(pin, id) {
  cekPin_(pin);
  return denganKunci_(function () {
    // Penjualan lama aman: nama dan harganya sudah disalin ke sheet Detail.
    const sheet = sheet_('Menu');
    const no = barisMenu_(id);
    const fotoId = sheet.getRange(no, 6, 1, 1).getValues()[0][0];
    sheet.deleteRow(no);
    buangFoto_(fotoId);
    return daftarMenu_();
  });
}

function batalkanTransaksi(pin, id, dari, sampai) {
  cekPin_(pin);
  denganKunci_(function () {
    const i = baca_('Transaksi').findIndex(function (t) { return t.ID === id; });
    if (i < 0) throw new Error('Transaksi tidak ditemukan.');
    sheet_('Transaksi').getRange(i + 2, 8, 1, 1).setValues([['Batal']]);
  });
  return dataAdmin(pin, dari, sampai);
}

function ambilBukti(pin, id) {
  cekPin_(pin);
  const t = bacaTransaksi_().filter(function (x) { return x.ID === id; })[0];
  if (!t || !t.BuktiID) throw new Error('Transaksi ini tidak punya bukti pembayaran.');
  let blob;
  try { blob = DriveApp.getFileById(t.BuktiID).getBlob(); } catch (e) { throw new Error('Foto bukti tidak ditemukan di Drive.'); }
  return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
}

function gantiPin(pin, pinBaru) {
  cekPin_(pin);
  if (!/^\d{4,8}$/.test(String(pinBaru))) throw new Error('PIN harus 4 sampai 8 angka.');
  PropertiesService.getScriptProperties().setProperty('PIN', String(pinBaru));
  return true;
}

/* ---------- Fungsi bantu (akhiran _ tidak bisa dipanggil dari browser) ---------- */

function cekPin_(pin) {
  const cache = CacheService.getScriptCache();
  const gagal = Number(cache.get('pinGagal') || 0);
  if (gagal >= 5) throw new Error('Terlalu banyak PIN salah. Coba lagi 5 menit lagi.');
  if (String(pin) !== PropertiesService.getScriptProperties().getProperty('PIN')) {
    cache.put('pinGagal', String(gagal + 1), 300);
    throw new Error('PIN salah.');
  }
  if (gagal) cache.remove('pinGagal');
}

function denganKunci_(fn) {
  const kunci = LockService.getScriptLock();
  kunci.waitLock(20000);
  try {
    const hasil = fn();
    SpreadsheetApp.flush();
    return hasil;
  } finally {
    kunci.releaseLock();
  }
}

function buku_() { return SpreadsheetApp.openById(ID_SPREADSHEET); }

function sheet_(nama) {
  const s = buku_().getSheetByName(nama);
  if (!s) throw new Error('Sheet ' + nama + ' belum ada. Jalankan setup() dulu.');
  return s;
}

function baca_(nama) {
  return sheet_(nama).getDataRange().getValues().slice(1).map(function (b) { return objek_(KOLOM[nama], b); });
}

// Kolom BuktiID menampilkan tanggal dan jam transaksi; ID foto Drive ada di tautan selnya.
function namaBukti_(waktu) { return 'QRIS ' + tgl_(waktu, 'dd-MM-yyyy HH.mm.ss'); }

function tulisBukti_(sheet, no, waktu, id) {
  const isi = SpreadsheetApp.newRichTextValue().setText(namaBukti_(waktu)).setLinkUrl('https://drive.google.com/file/d/' + id + '/view').build();
  sheet.getRange(no, KOLOM.Transaksi.length).setRichTextValue(isi);
}

function bacaTransaksi_() {
  const data = baca_('Transaksi');
  if (!data.length) return data;
  const sel = sheet_('Transaksi').getRange(2, KOLOM.Transaksi.length, data.length, 1).getRichTextValues();
  data.forEach(function (t, i) {
    const cocok = /\/d\/([\w-]+)/.exec((sel[i][0] && sel[i][0].getLinkUrl()) || '');
    if (cocok) t.BuktiID = cocok[1];
  });
  return data;
}

function objek_(kolom, baris) {
  const o = {};
  kolom.forEach(function (k, i) { o[k] = baris[i]; });
  return o;
}

function daftarMenu_() {
  return baca_('Menu').filter(function (m) { return m.ID; }).map(function (m) {
    return {
      id: m.ID,
      nama: String(m.Nama),
      harga: { Regular: Number(m.Regular) || 0, Medium: Number(m.Medium) || 0, Large: Number(m.Large) || 0 },
      tersedia: m.Tersedia !== false,
      foto: m.FotoID ? 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(m.FotoID) + '&sz=w600' : ''
    };
  });
}

function barisMenu_(id) {
  const i = baca_('Menu').findIndex(function (m) { return m.ID === id; });
  if (i < 0) throw new Error('Menu tidak ditemukan.');
  return i + 2;
}

// Tanggal diubah ke teks karena google.script.run tidak bisa mengirim objek Date.
function struk_(t, detail) {
  return {
    id: t.ID,
    waktu: tgl_(new Date(t.Waktu), 'dd/MM/yyyy HH:mm'),
    cup: Number(t.JumlahCup),
    total: Number(t.Total),
    metode: t.Metode,
    dibayar: Number(t.Dibayar),
    kembalian: Number(t.Kembalian),
    status: t.Status,
    bukti: t.BuktiID ? 'https://drive.google.com/file/d/' + t.BuktiID + '/view' : '',
    items: detail.filter(function (d) { return d.TransaksiID === t.ID; }).map(function (d) {
      return { nama: String(d.Nama), ukuran: d.Ukuran, harga: Number(d.Harga), qty: Number(d.Qty), subtotal: Number(d.Subtotal) };
    })
  };
}

function tambah_(r, t) {
  r.cup += Number(t.JumlahCup);
  r.uang += Number(t.Total);
  r.transaksi += 1;
}

function tgl_(d, pola) { return Utilities.formatDate(d, ZONA, pola); }
function idBaru_(awalan) { return awalan + '-' + Utilities.getUuid(); }

function folder_(jenis) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(jenis[0]);
  if (id) return DriveApp.getFolderById(id);
  const induk = props.getProperty('FOLDER_INDUK');
  const folder = (induk ? DriveApp.getFolderById(induk) : DriveApp).createFolder(jenis[1]);
  props.setProperty(jenis[0], folder.getId());
  return folder;
}

// Dijalankan sekali: semua file POS dikumpulkan dalam satu folder. ID file tidak berubah.
function rapikanDrive_() {
  const props = PropertiesService.getScriptProperties();
  const induk = DriveApp.createFolder(NAMA_INDUK);
  DriveApp.getFileById(ID_SPREADSHEET).moveTo(induk);
  DriveApp.getFileById(ScriptApp.getScriptId()).moveTo(induk);
  folder_(FOLDER_MENU).moveTo(induk);
  const bukti = folder_(FOLDER_BUKTI);
  bukti.moveTo(induk);
  const foto = bukti.getFiles();
  while (foto.hasNext()) bagikan_(foto.next());
  props.setProperty('FOLDER_INDUK', induk.getId());
}

function bagikan_(file) { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }

function simpanFoto_(dataUrl, nama, jenis) {
  const cocok = /^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+/=]+)$/.exec(dataUrl);
  if (!cocok || cocok[2].length > 4000000) throw new Error('Foto harus JPG, PNG, atau WebP dengan ukuran wajar.');
  const file = folder_(jenis).createFile(Utilities.newBlob(Utilities.base64Decode(cocok[2]), cocok[1], nama));
  bagikan_(file);
  return file.getId();
}

function buangFoto_(id) {
  if (!id) return;
  try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { /* foto lama sudah tidak ada */ }
}
