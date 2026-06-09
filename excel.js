const ExcelJS = require('exceljs');
const path = require('path');
const fs = require('fs');

const FILE_PATH = process.env.NODE_ENV === 'production'
  ? '/data/keuangan.xlsx'
  : path.join(__dirname, 'keuangan.xlsx');

const SHEETS = {
  TRANSAKSI: 'Transaksi',
  RINGKASAN: 'Ringkasan',
  BUDGET: 'Budget',
  HUTANG_PIUTANG: 'Hutang_Piutang',
  TARGET_TABUNGAN: 'Target_Tabungan',
  TRANSAKSI_RUTIN: 'Transaksi_Rutin',
  PENGATURAN: 'Pengaturan',
};

// ─── Referensi nomor kolom per sheet ────────────────────────────────────────
// TRANSAKSI:      id(1) tanggal(2) jam(3) tipe(4) jumlah(5) keterangan(6) kategori(7)
// RINGKASAN:      bulan(1) total_masuk(2) total_keluar(3) saldo(4)
// BUDGET:         kategori(1) budget(2) terpakai(3) sisa(4) persen(5) bulan(6)
// HUTANG_PIUTANG: id(1) tipe(2) nama(3) jumlah(4) terbayar(5) sisa(6) keterangan(7) tanggal(8) status(9)
// TARGET_TABUNGAN:nama(1) target(2) terkumpul(3) sisa(4) persen(5) mulai(6)
// TRANSAKSI_RUTIN:id(1) tipe(2) jumlah(3) keterangan(4) tanggal(5) kategori(6) aktif(7)

// ─── Styling helpers ─────────────────────────────────────────────────────────
const COLORS = {
  header_masuk:  '1A7A4A',
  header_keluar: 'C0392B',
  header_netral: '2C3E50',
  header_budget: '8E44AD',
  header_hutang: 'D35400',
  header_target: '2980B9',
  header_rutin:  '16A085',
  row_even:      'F2F9F5',
  row_odd:       'FFFFFF',
  masuk_bg:      'D5F5E3',
  keluar_bg:     'FADBD8',
};

function headerStyle(hexColor) {
  return {
    font: { bold: true, color: { argb: 'FFFFFFFF' }, name: 'Arial', size: 11 },
    fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + hexColor } },
    alignment: { horizontal: 'center', vertical: 'middle' },
    border: {
      top:    { style: 'thin', color: { argb: 'FF000000' } },
      bottom: { style: 'thin', color: { argb: 'FF000000' } },
      left:   { style: 'thin', color: { argb: 'FF000000' } },
      right:  { style: 'thin', color: { argb: 'FF000000' } },
    },
  };
}

function cellBorder() {
  return {
    top:    { style: 'thin', color: { argb: 'FFD5D8DC' } },
    bottom: { style: 'thin', color: { argb: 'FFD5D8DC' } },
    left:   { style: 'thin', color: { argb: 'FFD5D8DC' } },
    right:  { style: 'thin', color: { argb: 'FFD5D8DC' } },
  };
}

function applyRowStyle(row, tipe, rowIndex) {
  const bgColor = tipe === 'MASUK' ? COLORS.masuk_bg
    : tipe === 'KELUAR' ? COLORS.keluar_bg
    : (rowIndex % 2 === 0 ? COLORS.row_even : COLORS.row_odd);
  row.eachCell({ includeEmpty: true }, cell => {
    cell.font      = { name: 'Arial', size: 10 };
    cell.fill      = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + bgColor } };
    cell.border    = cellBorder();
    cell.alignment = { vertical: 'middle' };
  });
}

// ─── Init workbook ───────────────────────────────────────────────────────────
async function initWorkbook() {
  if (fs.existsSync(FILE_PATH)) return;
  const wb = new ExcelJS.Workbook();

  // 1. Transaksi
  const ws1 = wb.addWorksheet(SHEETS.TRANSAKSI);
  ws1.columns = [
    { header: 'ID',         key: 'id',         width: 8  },
    { header: 'Tanggal',    key: 'tanggal',     width: 14 },
    { header: 'Jam',        key: 'jam',         width: 10 },
    { header: 'Tipe',       key: 'tipe',        width: 10 },
    { header: 'Jumlah',     key: 'jumlah',      width: 18 },
    { header: 'Keterangan', key: 'keterangan',  width: 30 },
    { header: 'Kategori',   key: 'kategori',    width: 16 },
  ];
  ws1.getRow(1).eachCell(cell => Object.assign(cell, headerStyle(COLORS.header_masuk)));
  ws1.getRow(1).height = 22;

  // 2. Ringkasan
  const ws2 = wb.addWorksheet(SHEETS.RINGKASAN);
  ws2.columns = [
    { header: 'Bulan',        key: 'bulan',       width: 16 },
    { header: 'Total Masuk',  key: 'total_masuk', width: 18 },
    { header: 'Total Keluar', key: 'total_keluar',width: 18 },
    { header: 'Saldo',        key: 'saldo',       width: 18 },
  ];
  ws2.getRow(1).eachCell(cell => Object.assign(cell, headerStyle(COLORS.header_netral)));
  ws2.getRow(1).height = 22;

  // 3. Budget
  const ws3 = wb.addWorksheet(SHEETS.BUDGET);
  ws3.columns = [
    { header: 'Kategori',   key: 'kategori', width: 18 },
    { header: 'Budget',     key: 'budget',   width: 18 },
    { header: 'Terpakai',   key: 'terpakai', width: 18 },
    { header: 'Sisa',       key: 'sisa',     width: 18 },
    { header: '% Terpakai', key: 'persen',   width: 14 },
    { header: 'Bulan',      key: 'bulan',    width: 12 },
  ];
  ws3.getRow(1).eachCell(cell => Object.assign(cell, headerStyle(COLORS.header_budget)));
  ws3.getRow(1).height = 22;

  // 4. Hutang Piutang
  const ws4 = wb.addWorksheet(SHEETS.HUTANG_PIUTANG);
  ws4.columns = [
    { header: 'ID',         key: 'id',         width: 8  },
    { header: 'Tipe',       key: 'tipe',        width: 12 },
    { header: 'Nama',       key: 'nama',        width: 20 },
    { header: 'Jumlah',     key: 'jumlah',      width: 18 },
    { header: 'Terbayar',   key: 'terbayar',    width: 18 },
    { header: 'Sisa',       key: 'sisa',        width: 18 },
    { header: 'Keterangan', key: 'keterangan',  width: 30 },
    { header: 'Tanggal',    key: 'tanggal',     width: 14 },
    { header: 'Status',     key: 'status',      width: 12 },
  ];
  ws4.getRow(1).eachCell(cell => Object.assign(cell, headerStyle(COLORS.header_hutang)));
  ws4.getRow(1).height = 22;

  // 5. Target Tabungan
  const ws5 = wb.addWorksheet(SHEETS.TARGET_TABUNGAN);
  ws5.columns = [
    { header: 'Nama Target',   key: 'nama',      width: 22 },
    { header: 'Target',        key: 'target',    width: 18 },
    { header: 'Terkumpul',     key: 'terkumpul', width: 18 },
    { header: 'Sisa',          key: 'sisa',      width: 18 },
    { header: '% Progress',    key: 'persen',    width: 14 },
    { header: 'Tanggal Mulai', key: 'mulai',     width: 16 },
  ];
  ws5.getRow(1).eachCell(cell => Object.assign(cell, headerStyle(COLORS.header_target)));
  ws5.getRow(1).height = 22;

  // 6. Transaksi Rutin
  const ws6 = wb.addWorksheet(SHEETS.TRANSAKSI_RUTIN);
  ws6.columns = [
    { header: 'ID',         key: 'id',         width: 8  },
    { header: 'Tipe',       key: 'tipe',        width: 10 },
    { header: 'Jumlah',     key: 'jumlah',      width: 18 },
    { header: 'Keterangan', key: 'keterangan',  width: 28 },
    { header: 'Tanggal',    key: 'tanggal',     width: 12 },
    { header: 'Kategori',   key: 'kategori',    width: 16 },
    { header: 'Aktif',      key: 'aktif',       width: 10 },
  ];
  ws6.getRow(1).eachCell(cell => Object.assign(cell, headerStyle(COLORS.header_rutin)));
  ws6.getRow(1).height = 22;

  // 7. Pengaturan
  const ws7 = wb.addWorksheet(SHEETS.PENGATURAN);
  ws7.columns = [
    { header: 'Key',   key: 'key',   width: 22 },
    { header: 'Value', key: 'value', width: 30 },
  ];
  ws7.getRow(1).eachCell(cell => Object.assign(cell, headerStyle(COLORS.header_netral)));
  ws7.addRow(['mata_uang', 'IDR']);
  ws7.addRow(['timezone', 'Asia/Makassar']);

  await wb.xlsx.writeFile(FILE_PATH);
}

// ─── Load & Save ─────────────────────────────────────────────────────────────
async function loadWb() {
  await initWorkbook();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(FILE_PATH);
  return wb;
}

async function saveWb(wb) {
  await wb.xlsx.writeFile(FILE_PATH);
}

// ─── TRANSAKSI ────────────────────────────────────────────────────────────────
// Kolom: id(1) tanggal(2) jam(3) tipe(4) jumlah(5) keterangan(6) kategori(7)

async function tambahTransaksi(tipe, jumlah, keterangan, kategori) {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.TRANSAKSI);
  const moment = require('moment-timezone');
  const now = moment().tz('Asia/Makassar');
  const lastRow = ws.lastRow ? ws.lastRow.number : 1;
  const newId = lastRow; // row 1 = header, data mulai row 2

  ws.addRow([
    newId,
    now.format('DD/MM/YYYY'),
    now.format('HH:mm'),
    tipe.toUpperCase(),
    jumlah,
    keterangan,
    kategori || '-',
  ]);

  const newRn  = ws.lastRow.number;
  const newRow = ws.getRow(newRn);
  newRow.getCell(5).numFmt = '#,##0';
  applyRowStyle(newRow, tipe.toUpperCase(), newRn);

  await updateRingkasan(wb, now);
  await saveWb(wb);
  await checkBudgetAlert(wb, tipe, jumlah, kategori);

  return newId;
}

async function getTransaksi(filter = {}) {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.TRANSAKSI);
  const rows = [];
  ws.eachRow((row, rn) => {
    if (rn === 1) return;
    const obj = {
      id:         row.getCell(1).value,
      tanggal:    row.getCell(2).value,
      jam:        row.getCell(3).value,
      tipe:       row.getCell(4).value,
      jumlah:     Number(row.getCell(5).value) || 0,
      keterangan: row.getCell(6).value,
      kategori:   row.getCell(7).value,
      _row:       rn,
    };
    if (filter.tipe && obj.tipe !== filter.tipe.toUpperCase()) return;
    if (filter.kategori && obj.kategori !== filter.kategori) return;
    if (filter.keyword && !String(obj.keterangan).toLowerCase().includes(filter.keyword.toLowerCase())) return;
    if (filter.bulan) {
      const parts = String(obj.tanggal).split('/');
      if (parts.length >= 3 && `${parts[1]}/${parts[2]}` !== filter.bulan) return;
    }
    rows.push(obj);
  });
  return rows;
}

async function hapusTransaksi(id) {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.TRANSAKSI);
  let targetRn = null;
  ws.eachRow((row, rn) => {
    if (rn === 1) return;
    if (String(row.getCell(1).value) === String(id)) {
      targetRn = rn;
    }
  });
  if (targetRn) {
    ws.spliceRows(targetRn, 1);
    const moment = require('moment-timezone');
    await updateRingkasan(wb, moment().tz('Asia/Makassar'));
    await saveWb(wb);
  }
  return !!targetRn;
}

// ─── RINGKASAN ────────────────────────────────────────────────────────────────
// Kolom: bulan(1) total_masuk(2) total_keluar(3) saldo(4)

async function updateRingkasan(wb, now) {
  const ws_tx = wb.getWorksheet(SHEETS.TRANSAKSI);
  const ws_rs = wb.getWorksheet(SHEETS.RINGKASAN);
  const bulanKey = now.format('MM/YYYY');

  let totalMasuk = 0, totalKeluar = 0;
  ws_tx.eachRow((row, rn) => {
    if (rn === 1) return;
    const tanggal = String(row.getCell(2).value || '');
    const parts = tanggal.split('/');
    if (parts.length < 3) return;
    if (`${parts[1]}/${parts[2]}` !== bulanKey) return;
    const tipe   = row.getCell(4).value;
    const jumlah = Number(row.getCell(5).value) || 0;
    if (tipe === 'MASUK')  totalMasuk  += jumlah;
    if (tipe === 'KELUAR') totalKeluar += jumlah;
  });

  const label = now.format('MMMM YYYY');
  let found = false;
  ws_rs.eachRow((row, rn) => {
    if (rn === 1) return;
    if (row.getCell(1).value === label) {
      row.getCell(2).value  = totalMasuk;
      row.getCell(3).value  = totalKeluar;
      row.getCell(4).value  = totalMasuk - totalKeluar;
      row.getCell(2).numFmt = '#,##0';
      row.getCell(3).numFmt = '#,##0';
      row.getCell(4).numFmt = '#,##0';
      found = true;
    }
  });
  if (!found) {
    ws_rs.addRow([label, totalMasuk, totalKeluar, totalMasuk - totalKeluar]);
    const newRn  = ws_rs.lastRow.number;
    const newRow = ws_rs.getRow(newRn);
    newRow.getCell(2).numFmt = '#,##0';
    newRow.getCell(3).numFmt = '#,##0';
    newRow.getCell(4).numFmt = '#,##0';
    applyRowStyle(newRow, '', newRn);
  }
}

async function getSaldo() {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.TRANSAKSI);
  let masuk = 0, keluar = 0;
  ws.eachRow((row, rn) => {
    if (rn === 1) return;
    const tipe   = row.getCell(4).value;
    const jumlah = Number(row.getCell(5).value) || 0;
    if (tipe === 'MASUK')  masuk  += jumlah;
    if (tipe === 'KELUAR') keluar += jumlah;
  });
  return { masuk, keluar, saldo: masuk - keluar };
}

async function getRingkasanBulan(bulanKey) {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.TRANSAKSI);
  let masuk = 0, keluar = 0;
  const kategoriMap = {};
  ws.eachRow((row, rn) => {
    if (rn === 1) return;
    const tanggal = String(row.getCell(2).value || '');
    const parts = tanggal.split('/');
    if (parts.length < 3) return;
    if (`${parts[1]}/${parts[2]}` !== bulanKey) return;
    const tipe   = row.getCell(4).value;
    const jumlah = Number(row.getCell(5).value) || 0;
    const kat    = String(row.getCell(7).value || '-');
    if (tipe === 'MASUK') masuk += jumlah;
    if (tipe === 'KELUAR') {
      keluar += jumlah;
      kategoriMap[kat] = (kategoriMap[kat] || 0) + jumlah;
    }
  });
  return { masuk, keluar, saldo: masuk - keluar, kategoriMap };
}

// ─── BUDGET ───────────────────────────────────────────────────────────────────
// Kolom: kategori(1) budget(2) terpakai(3) sisa(4) persen(5) bulan(6)

async function setBudget(kategori, jumlah) {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.BUDGET);
  const moment = require('moment-timezone');
  const bulan = moment().tz('Asia/Makassar').format('MM/YYYY');
  let found = false;
  ws.eachRow((row, rn) => {
    if (rn === 1) return;
    if (row.getCell(1).value === kategori && row.getCell(6).value === bulan) {
      row.getCell(2).value  = jumlah;
      row.getCell(2).numFmt = '#,##0';
      found = true;
    }
  });
  if (!found) {
    ws.addRow([kategori, jumlah, 0, jumlah, '0%', bulan]);
    const newRn  = ws.lastRow.number;
    const newRow = ws.getRow(newRn);
    newRow.getCell(2).numFmt = '#,##0';
    newRow.getCell(3).numFmt = '#,##0';
    newRow.getCell(4).numFmt = '#,##0';
    applyRowStyle(newRow, '', newRn);
  }
  await saveWb(wb);
}

async function updateBudgetTerpakai(wb, kategori, tambahKeluar) {
  const ws = wb.getWorksheet(SHEETS.BUDGET);
  const moment = require('moment-timezone');
  const bulan = moment().tz('Asia/Makassar').format('MM/YYYY');
  ws.eachRow((row, rn) => {
    if (rn === 1) return;
    if (row.getCell(1).value === kategori && row.getCell(6).value === bulan) {
      const terpakai = (Number(row.getCell(3).value) || 0) + tambahKeluar;
      const budget   = Number(row.getCell(2).value) || 0;
      row.getCell(3).value  = terpakai;
      row.getCell(4).value  = budget - terpakai;
      row.getCell(5).value  = budget > 0 ? (terpakai / budget * 100).toFixed(1) + '%' : '0%';
      row.getCell(3).numFmt = '#,##0';
      row.getCell(4).numFmt = '#,##0';
    }
  });
}

async function getBudgetList(bulan) {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.BUDGET);
  const list = [];
  ws.eachRow((row, rn) => {
    if (rn === 1) return;
    if (!bulan || row.getCell(6).value === bulan) {
      list.push({
        kategori: row.getCell(1).value,
        budget:   Number(row.getCell(2).value) || 0,
        terpakai: Number(row.getCell(3).value) || 0,
        sisa:     Number(row.getCell(4).value) || 0,
        persen:   row.getCell(5).value,
        bulan:    row.getCell(6).value,
      });
    }
  });
  return list;
}

async function checkBudgetAlert(wb, tipe, jumlah, kategori) {
  if (!tipe || tipe.toUpperCase() !== 'KELUAR' || !kategori || kategori === '-') return null;
  // wb bisa null jika dipanggil dari luar (main.js), load sendiri
  const workbook = wb || await loadWb();
  await updateBudgetTerpakai(workbook, kategori, jumlah);
  await saveWb(workbook);

  const moment = require('moment-timezone');
  const bulan = moment().tz('Asia/Makassar').format('MM/YYYY');
  const list = await getBudgetList(bulan);
  const b = list.find(x => x.kategori === kategori);
  if (!b || b.budget === 0) return null;
  const pct = b.terpakai / b.budget * 100;
  if (pct >= 100) return { level: 'habis',  pct, kategori, budget: b.budget, terpakai: b.terpakai };
  if (pct >= 80)  return { level: 'hampir', pct, kategori, budget: b.budget, terpakai: b.terpakai };
  return null;
}

// ─── HUTANG & PIUTANG ─────────────────────────────────────────────────────────
// Kolom: id(1) tipe(2) nama(3) jumlah(4) terbayar(5) sisa(6) keterangan(7) tanggal(8) status(9)

async function tambahHutangPiutang(tipe, nama, jumlah, keterangan) {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.HUTANG_PIUTANG);
  const moment = require('moment-timezone');
  const now = moment().tz('Asia/Makassar');
  const lastRow = ws.lastRow ? ws.lastRow.number : 1;

  ws.addRow([lastRow, tipe.toUpperCase(), nama, jumlah, 0, jumlah, keterangan, now.format('DD/MM/YYYY'), 'AKTIF']);
  const newRn  = ws.lastRow.number;
  const newRow = ws.getRow(newRn);
  newRow.getCell(4).numFmt = '#,##0';
  newRow.getCell(5).numFmt = '#,##0';
  newRow.getCell(6).numFmt = '#,##0';
  applyRowStyle(newRow, '', newRn);
  await saveWb(wb);
  return lastRow;
}

async function bayarHutangPiutang(tipe, nama, jumlahBayar) {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.HUTANG_PIUTANG);
  let updated = false;
  ws.eachRow((row, rn) => {
    if (rn === 1) return;
    if (
      row.getCell(2).value === tipe.toUpperCase() &&
      String(row.getCell(3).value).toLowerCase() === nama.toLowerCase() &&
      row.getCell(9).value === 'AKTIF'
    ) {
      const terbayar = (Number(row.getCell(5).value) || 0) + jumlahBayar;
      const jumlah   = Number(row.getCell(4).value) || 0;
      const sisa     = jumlah - terbayar;
      row.getCell(5).value  = terbayar;
      row.getCell(6).value  = sisa <= 0 ? 0 : sisa;
      row.getCell(9).value  = sisa <= 0 ? 'LUNAS' : 'AKTIF';
      row.getCell(5).numFmt = '#,##0';
      row.getCell(6).numFmt = '#,##0';
      updated = true;
    }
  });
  if (updated) await saveWb(wb);
  return updated;
}

async function getHutangPiutang(tipe, statusFilter = 'AKTIF') {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.HUTANG_PIUTANG);
  const list = [];
  ws.eachRow((row, rn) => {
    if (rn === 1) return;
    if (row.getCell(2).value !== tipe.toUpperCase()) return;
    if (statusFilter && row.getCell(9).value !== statusFilter) return;
    list.push({
      id:         row.getCell(1).value,
      tipe:       row.getCell(2).value,
      nama:       row.getCell(3).value,
      jumlah:     Number(row.getCell(4).value) || 0,
      terbayar:   Number(row.getCell(5).value) || 0,
      sisa:       Number(row.getCell(6).value) || 0,
      keterangan: row.getCell(7).value,
      tanggal:    row.getCell(8).value,
      status:     row.getCell(9).value,
    });
  });
  return list;
}

// ─── TARGET TABUNGAN ──────────────────────────────────────────────────────────
// Kolom: nama(1) target(2) terkumpul(3) sisa(4) persen(5) mulai(6)

async function buatTarget(nama, target) {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.TARGET_TABUNGAN);
  const moment = require('moment-timezone');
  const now = moment().tz('Asia/Makassar');
  let exists = false;
  ws.eachRow((row, rn) => {
    if (rn === 1) return;
    if (String(row.getCell(1).value).toLowerCase() === nama.toLowerCase()) exists = true;
  });
  if (exists) return false;

  ws.addRow([nama, target, 0, target, '0%', now.format('DD/MM/YYYY')]);
  const newRn  = ws.lastRow.number;
  const newRow = ws.getRow(newRn);
  newRow.getCell(2).numFmt = '#,##0';
  newRow.getCell(3).numFmt = '#,##0';
  newRow.getCell(4).numFmt = '#,##0';
  applyRowStyle(newRow, '', newRn);
  await saveWb(wb);
  return true;
}

async function nabung(nama, jumlah) {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.TARGET_TABUNGAN);
  let updated = false;
  ws.eachRow((row, rn) => {
    if (rn === 1) return;
    if (String(row.getCell(1).value).toLowerCase() === nama.toLowerCase()) {
      const terkumpul = (Number(row.getCell(3).value) || 0) + jumlah;
      const target    = Number(row.getCell(2).value) || 0;
      const sisa      = target - terkumpul;
      row.getCell(3).value  = terkumpul;
      row.getCell(4).value  = sisa < 0 ? 0 : sisa;
      row.getCell(5).value  = target > 0 ? (Math.min(terkumpul / target * 100, 100)).toFixed(1) + '%' : '0%';
      row.getCell(3).numFmt = '#,##0';
      row.getCell(4).numFmt = '#,##0';
      updated = true;
    }
  });
  if (updated) await saveWb(wb);
  return updated;
}

async function getTargetList() {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.TARGET_TABUNGAN);
  const list = [];
  ws.eachRow((row, rn) => {
    if (rn === 1) return;
    list.push({
      nama:      row.getCell(1).value,
      target:    Number(row.getCell(2).value) || 0,
      terkumpul: Number(row.getCell(3).value) || 0,
      sisa:      Number(row.getCell(4).value) || 0,
      persen:    row.getCell(5).value,
      mulai:     row.getCell(6).value,
    });
  });
  return list;
}

// ─── TRANSAKSI RUTIN ──────────────────────────────────────────────────────────
// Kolom: id(1) tipe(2) jumlah(3) keterangan(4) tanggal(5) kategori(6) aktif(7)

async function addRutin(tipe, jumlah, keterangan, tanggal, kategori) {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.TRANSAKSI_RUTIN);
  const lastRow = ws.lastRow ? ws.lastRow.number : 1;

  ws.addRow([lastRow, tipe.toUpperCase(), jumlah, keterangan, tanggal, kategori || '-', 'YA']);
  const newRn  = ws.lastRow.number;
  const newRow = ws.getRow(newRn);
  newRow.getCell(3).numFmt = '#,##0';
  applyRowStyle(newRow, '', newRn);
  await saveWb(wb);
  return lastRow;
}

async function getRutinList() {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.TRANSAKSI_RUTIN);
  const list = [];
  ws.eachRow((row, rn) => {
    if (rn === 1) return;
    list.push({
      id:         row.getCell(1).value,
      tipe:       row.getCell(2).value,
      jumlah:     Number(row.getCell(3).value) || 0,
      keterangan: row.getCell(4).value,
      tanggal:    row.getCell(5).value,
      kategori:   row.getCell(6).value,
      aktif:      row.getCell(7).value,
    });
  });
  return list;
}

async function hapusRutin(id) {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.TRANSAKSI_RUTIN);
  let targetRn = null;
  ws.eachRow((row, rn) => {
    if (rn === 1) return;
    if (String(row.getCell(1).value) === String(id)) targetRn = rn;
  });
  if (targetRn) {
    ws.spliceRows(targetRn, 1);
    await saveWb(wb);
  }
  return !!targetRn;
}

// ─── CARI & ANALISIS ─────────────────────────────────────────────────────────

async function cariTransaksi(keyword) {
  return getTransaksi({ keyword });
}

async function getTopTransaksi(tipe, limit = 5) {
  const wb = await loadWb();
  const ws = wb.getWorksheet(SHEETS.TRANSAKSI);
  const moment = require('moment-timezone');
  const bulan = moment().tz('Asia/Makassar').format('MM/YYYY');
  const list = [];
  ws.eachRow((row, rn) => {
    if (rn === 1) return;
    const tanggal = String(row.getCell(2).value || '');
    const parts = tanggal.split('/');
    if (parts.length < 3) return;
    if (`${parts[1]}/${parts[2]}` !== bulan) return;
    if (row.getCell(4).value !== tipe.toUpperCase()) return;
    list.push({
      jumlah:     Number(row.getCell(5).value) || 0,
      keterangan: row.getCell(6).value,
    });
  });
  list.sort((a, b) => b.jumlah - a.jumlah);
  return list.slice(0, limit);
}

async function getAnalisis() {
  const moment = require('moment-timezone');
  const now = moment().tz('Asia/Makassar');
  const bulanIni  = now.format('MM/YYYY');
  const bulanLalu = now.clone().subtract(1, 'month').format('MM/YYYY');
  const ini  = await getRingkasanBulan(bulanIni);
  const lalu = await getRingkasanBulan(bulanLalu);
  return { ini, lalu };
}

// ─── Export path ─────────────────────────────────────────────────────────────
function getFilePath() { return FILE_PATH; }

module.exports = {
  initWorkbook,
  tambahTransaksi,
  getTransaksi,
  hapusTransaksi,
  getSaldo,
  getRingkasanBulan,
  setBudget,
  getBudgetList,
  checkBudgetAlert,
  tambahHutangPiutang,
  bayarHutangPiutang,
  getHutangPiutang,
  buatTarget,
  nabung,
  getTargetList,
  addRutin,
  getRutinList,
  hapusRutin,
  cariTransaksi,
  getTopTransaksi,
  getAnalisis,
  getFilePath,
  SHEETS,
};