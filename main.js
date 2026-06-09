const TelegramBot = require('node-telegram-bot-api');
const moment      = require('moment-timezone');
const cron        = require('node-cron');
const ExcelJS     = require('exceljs');
const path        = require('path');

const excel  = require('./excel');
const charts = require('./chart');
const { rp, progressBar, paginasi } = require('./format');

// ─── CONFIG ──────────────────────────────────────────────────────────────────
const TOKEN    = '8815742493:AAHhAXScg8nIAaq5ORWswAOECsCeYXFAsIE';  // <-- ganti token kamu di sini
const TIMEZONE = 'Asia/Makassar';
const PREFIX   = '.';

const bot = new TelegramBot(TOKEN, { polling: true });

// ─── Inisialisasi Excel saat bot start ───────────────────────────────────────
excel.initWorkbook().then(() => console.log('✅ File Excel siap.')).catch(console.error);

// ─── Helper ───────────────────────────────────────────────────────────────────
function now() { return moment().tz(TIMEZONE); }

function re(cmd) {
  return new RegExp(`^\\${PREFIX}${cmd}`, 'i');
}

function send(chatId, text) {
  return bot.sendMessage(chatId, text, { parse_mode: 'Markdown' });
}

function parseKategori(teks) {
  const match = teks.match(/#(\w+)/);
  return match ? match[1] : '-';
}

function stripKategori(teks) {
  return teks.replace(/#\w+/g, '').trim();
}

// ─── BANTUAN ─────────────────────────────────────────────────────────────────
bot.onText(re('bantuan$'), (msg) => {
  const txt = `
📖 *DAFTAR PERINTAH BOT KEUANGAN*

━━━━━━━━━━━━━━━━━━━
💰 *TRANSAKSI*
\`.masuk <jumlah> <ket> [#kategori]\`
\`.keluar <jumlah> <ket> [#kategori]\`
\`.hapus <id>\`
\`.listmasuk\` — riwayat pemasukan
\`.listkeluar\` — riwayat pengeluaran

━━━━━━━━━━━━━━━━━━━
📊 *LAPORAN*
\`.saldo\` — saldo saat ini
\`.ringkasan [mm yyyy]\` — rekap bulan
\`.laporan harian\`
\`.laporan mingguan\`
\`.laporan bulanan\`

━━━━━━━━━━━━━━━━━━━
📈 *GRAFIK*
\`.grafik\` — batang pemasukan vs pengeluaran
\`.grafikbulan\` — pie pengeluaran per kategori
\`.grafiktren\` — tren saldo 6 bulan
\`.grafiktarget\` — progress tabungan

━━━━━━━━━━━━━━━━━━━
🎯 *BUDGET*
\`.setbudget <kategori> <jumlah>\`
\`.cekbudget [kategori]\`

━━━━━━━━━━━━━━━━━━━
💳 *HUTANG & PIUTANG*
\`.hutang <nama> <jumlah> <ket>\`
\`.piutang <nama> <jumlah> <ket>\`
\`.bayarhutang <nama> <jumlah>\`
\`.terimapiutang <nama> <jumlah>\`
\`.listhutang\`
\`.listpiutang\`

━━━━━━━━━━━━━━━━━━━
🏦 *TARGET TABUNGAN*
\`.buattarget <nama> <jumlah>\`
\`.nabung <nama> <jumlah>\`
\`.cektarget [nama]\`

━━━━━━━━━━━━━━━━━━━
🔁 *TRANSAKSI RUTIN*
\`.rutin add <tipe> <jml> <ket> <tgl> [#kat]\`
\`.rutin list\`
\`.rutin hapus <id>\`

━━━━━━━━━━━━━━━━━━━
🔍 *CARI & ANALISIS*
\`.cari <keyword>\`
\`.filter #kategori\`
\`.terbesar\` — 5 pengeluaran terbesar
\`.terkecil\` — 5 pengeluaran terkecil
\`.analisis\` — analisis keuangan
\`.bandingkan\` — bulan ini vs lalu
\`.tren\` — tren 6 bulan (grafik)
\`.rasioku\` — rasio keuangan

━━━━━━━━━━━━━━━━━━━
📁 *EXPORT*
\`.export\` — kirim file Excel

━━━━━━━━━━━━━━━━━━━
*Contoh kategori:* #makan #transport #belanja #tagihan #hiburan #kesehatan #tabungan
`;
  send(msg.chat.id, txt);
});

// ─── CATAT PEMASUKAN ─────────────────────────────────────────────────────────
bot.onText(re('masuk (.+)'), async (msg, match) => {
  const args     = match[1].trim().split(/\s+/);
  const jumlah = parseInt(args[0].replace(/[^0-9]/g, '')) || parseInt(match[1].trim().replace(/[^0-9]/g, '').substring(0, 10));
  const ket      = args.slice(1).join(' ');
  const kategori = parseKategori(ket);
  const keterangan = stripKategori(ket) || 'Pemasukan';

  if (isNaN(jumlah) || jumlah <= 0) {
    return send(msg.chat.id, '❌ Format salah\\. Contoh: `.masuk 500000 gaji #lainnya`');
  }

  const id = await excel.tambahTransaksi('MASUK', jumlah, keterangan, kategori);
  send(msg.chat.id,
    `✅ *Pemasukan dicatat!*\n\n` +
    `💰 Jumlah: *${rp(jumlah)}*\n` +
    `📝 Ket: ${keterangan}\n` +
    `🏷️ Kategori: ${kategori}\n` +
    `🆔 ID: #${id}\n` +
    `🕐 ${now().format('DD/MM/YYYY HH:mm')}`
  );
});

// ─── CATAT PENGELUARAN ────────────────────────────────────────────────────────
bot.onText(re('keluar (.+)'), async (msg, match) => {
  const args     = match[1].trim().split(/\s+/);
  const jumlah = parseInt(args[0].replace(/[^0-9]/g, '')) || parseInt(match[1].trim().replace(/[^0-9]/g, '').substring(0, 10));
  const ket      = args.slice(1).join(' ');
  const kategori = parseKategori(ket);
  const keterangan = stripKategori(ket) || 'Pengeluaran';

  if (isNaN(jumlah) || jumlah <= 0) {
    return send(msg.chat.id, '❌ Format salah\\. Contoh: `.keluar 50000 makan siang #makan`');
  }

  const id    = await excel.tambahTransaksi('KELUAR', jumlah, keterangan, kategori);
  const alert = await excel.checkBudgetAlert(null, 'KELUAR', jumlah, kategori);

  let pesan = `✅ *Pengeluaran dicatat!*\n\n` +
    `💸 Jumlah: *${rp(jumlah)}*\n` +
    `📝 Ket: ${keterangan}\n` +
    `🏷️ Kategori: ${kategori}\n` +
    `🆔 ID: #${id}\n` +
    `🕐 ${now().format('DD/MM/YYYY HH:mm')}`;

  if (alert) {
    if (alert.level === 'habis') {
      pesan += `\n\n🚨 *BUDGET ${kategori.toUpperCase()} HABIS!*\nTerpakai: ${rp(alert.terpakai)} dari ${rp(alert.budget)}`;
    } else if (alert.level === 'hampir') {
      pesan += `\n\n⚠️ *Budget ${kategori} hampir habis!*\nTerpakai: ${rp(alert.terpakai)} (${Number(alert.pct).toFixed(0)}%) dari ${rp(alert.budget)}`;
    }
  }

  send(msg.chat.id, pesan);
});

// ─── HAPUS TRANSAKSI ──────────────────────────────────────────────────────────
bot.onText(re('hapus (\\d+)'), async (msg, match) => {
  const id = match[1];
  const ok = await excel.hapusTransaksi(id);
  send(msg.chat.id, ok ? `🗑️ Transaksi #${id} berhasil dihapus.` : `❌ ID #${id} tidak ditemukan.`);
});

// ─── SALDO ─────────────────────────────────────────────────────────────────────
bot.onText(re('saldo$'), async (msg) => {
  const { masuk, keluar, saldo } = await excel.getSaldo();
  const emoji = saldo >= 0 ? '💚' : '🔴';
  send(msg.chat.id,
    `💳 *SALDO KAMU*\n\n` +
    `💰 Total Masuk:  *${rp(masuk)}*\n` +
    `💸 Total Keluar: *${rp(keluar)}*\n` +
    `${emoji} Saldo:         *${rp(saldo)}*`
  );
});

// ─── RINGKASAN ────────────────────────────────────────────────────────────────
bot.onText(re('ringkasan ?(.*)'), async (msg, match) => {
  const args = (match[1] || '').trim().split(/\s+/);
  let bulanKey;
  if (args.length >= 2 && args[0] && args[1]) {
    const mm   = args[0].padStart(2, '0');
    const yyyy = args[1];
    bulanKey   = `${mm}/${yyyy}`;
  } else {
    bulanKey = now().format('MM/YYYY');
  }

  const { masuk, keluar, saldo, kategoriMap } = await excel.getRingkasanBulan(bulanKey);
  const label = moment(bulanKey, 'MM/YYYY').format('MMMM YYYY');

  let kat = '';
  for (const [k, v] of Object.entries(kategoriMap)) {
    kat += `   • ${k}: *${rp(v)}*\n`;
  }

  send(msg.chat.id,
    `📊 *RINGKASAN ${label.toUpperCase()}*\n\n` +
    `💰 Pemasukan:  *${rp(masuk)}*\n` +
    `💸 Pengeluaran: *${rp(keluar)}*\n` +
    `💳 Saldo:       *${rp(saldo)}*\n` +
    (kat ? `\n📂 *Per Kategori:*\n${kat}` : '')
  );
});

// ─── LIST TRANSAKSI ───────────────────────────────────────────────────────────
async function sendListTransaksi(chatId, tipe, page = 1) {
  const rows = await excel.getTransaksi({ tipe });
  if (!rows.length) return send(chatId, `📭 Belum ada data ${tipe.toLowerCase()}.`);

  const { items, totalPage, total } = paginasi(rows.reverse(), page);
  const label = tipe === 'MASUK' ? '💰 PEMASUKAN' : '💸 PENGELUARAN';
  let txt = `${label} *(Hal ${page}/${totalPage}, Total: ${total})*\n\n`;

  for (const r of items) {
    txt += `🆔 #${r.id} | ${r.tanggal} ${r.jam}\n`;
    txt += `   ${tipe === 'MASUK' ? '💰' : '💸'} ${rp(r.jumlah)} — ${r.keterangan}`;
    if (r.kategori && r.kategori !== '-') txt += ` [${r.kategori}]`;
    txt += '\n\n';
  }

  if (totalPage > 1) txt += `\n_Ketik \`.list${tipe.toLowerCase()} ${page + 1}\` untuk halaman berikutnya_`;
  send(chatId, txt);
}

bot.onText(re('listmasuk ?(.*)'), (msg, match) => {
  const page = parseInt(match[1]) || 1;
  sendListTransaksi(msg.chat.id, 'MASUK', page);
});

bot.onText(re('listkeluar ?(.*)'), (msg, match) => {
  const page = parseInt(match[1]) || 1;
  sendListTransaksi(msg.chat.id, 'KELUAR', page);
});

// ─── LAPORAN ──────────────────────────────────────────────────────────────────
bot.onText(re('laporan (harian|mingguan|bulanan)'), async (msg, match) => {
  const tipe = match[1].toLowerCase();
  let rows;
  const all = await excel.getTransaksi({});

  const today = now().format('DD/MM/YYYY');
  if (tipe === 'harian') {
    rows = all.filter(r => r.tanggal === today);
  } else if (tipe === 'mingguan') {
    const sevenDaysAgo = now().subtract(6, 'days');
    rows = all.filter(r => {
      const [dd, mm, yyyy] = String(r.tanggal).split('/');
      return moment(`${yyyy}-${mm}-${dd}`).isSameOrAfter(sevenDaysAgo, 'day');
    });
  } else {
    const bulan = now().format('MM/YYYY');
    rows = all.filter(r => {
      const [, mm, yyyy] = String(r.tanggal).split('/');
      return `${mm}/${yyyy}` === bulan;
    });
  }

  const masuk  = rows.filter(r => r.tipe === 'MASUK').reduce((s, r) => s + r.jumlah, 0);
  const keluar = rows.filter(r => r.tipe === 'KELUAR').reduce((s, r) => s + r.jumlah, 0);
  const label  = tipe === 'harian' ? 'Hari Ini' : tipe === 'mingguan' ? '7 Hari Terakhir' : 'Bulan Ini';

  send(msg.chat.id,
    `📋 *LAPORAN ${label.toUpperCase()}*\n\n` +
    `💰 Pemasukan:   *${rp(masuk)}* (${rows.filter(r => r.tipe === 'MASUK').length} transaksi)\n` +
    `💸 Pengeluaran: *${rp(keluar)}* (${rows.filter(r => r.tipe === 'KELUAR').length} transaksi)\n` +
    `💳 Saldo:       *${rp(masuk - keluar)}*`
  );
});

// ─── GRAFIK ───────────────────────────────────────────────────────────────────
bot.onText(re('grafik$'), async (msg) => {
  try {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(excel.getFilePath());
    const ws = wb.getWorksheet('Ringkasan');
    const rows = [];
    ws.eachRow((row, rn) => {
      if (rn === 1) return;
      rows.push({
        bulan: row.getCell('bulan').value,
        total_masuk: Number(row.getCell('total_masuk').value) || 0,
        total_keluar: Number(row.getCell('total_keluar').value) || 0,
      });
    });
    if (!rows.length) return send(msg.chat.id, '📭 Belum ada data untuk grafik.');
    const img = await charts.grafikBulanan(rows.slice(-6));
    bot.sendPhoto(msg.chat.id, img, { caption: '📊 *Pemasukan vs Pengeluaran per Bulan*', parse_mode: 'Markdown' });
  } catch (e) {
    console.error(e);
    send(msg.chat.id, '❌ Gagal membuat grafik.');
  }
});

bot.onText(re('grafikbulan$'), async (msg) => {
  try {
    const bulan = now().format('MM/YYYY');
    const { kategoriMap } = await excel.getRingkasanBulan(bulan);
    if (!Object.keys(kategoriMap).length) return send(msg.chat.id, '📭 Belum ada data pengeluaran bulan ini.');
    const img = await charts.grafikKategori(kategoriMap, now().format('MMMM YYYY'));
    bot.sendPhoto(msg.chat.id, img, { caption: '🍩 *Pengeluaran per Kategori Bulan Ini*', parse_mode: 'Markdown' });
  } catch (e) {
    console.error(e);
    send(msg.chat.id, '❌ Gagal membuat grafik.');
  }
});

bot.onText(re('grafiktren$'), async (msg) => {
  try {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(excel.getFilePath());
    const ws = wb.getWorksheet('Ringkasan');
    const rows = [];
    ws.eachRow((row, rn) => {
      if (rn === 1) return;
      rows.push({
        bulan: row.getCell('bulan').value,
        total_masuk: Number(row.getCell('total_masuk').value) || 0,
        total_keluar: Number(row.getCell('total_keluar').value) || 0,
      });
    });
    if (!rows.length) return send(msg.chat.id, '📭 Belum ada data untuk tren.');
    const img = await charts.grafikTren(rows.slice(-6));
    bot.sendPhoto(msg.chat.id, img, { caption: '📈 *Tren Saldo 6 Bulan Terakhir*', parse_mode: 'Markdown' });
  } catch (e) {
    console.error(e);
    send(msg.chat.id, '❌ Gagal membuat grafik tren.');
  }
});

bot.onText(re('grafiktarget$'), async (msg) => {
  try {
    const list = await excel.getTargetList();
    if (!list.length) return send(msg.chat.id, '📭 Belum ada target tabungan.');
    const img = await charts.grafikTarget(list);
    bot.sendPhoto(msg.chat.id, img, { caption: '🏦 *Progress Target Tabungan*', parse_mode: 'Markdown' });
  } catch (e) {
    console.error(e);
    send(msg.chat.id, '❌ Gagal membuat grafik target.');
  }
});

// ─── BUDGET ───────────────────────────────────────────────────────────────────
bot.onText(re('setbudget (\\S+) (.+)'), async (msg, match) => {
  const kategori = match[1].replace('#', '');
  const jumlah   = parseInt(match[2].replace(/[^0-9]/g, ''));
  if (isNaN(jumlah)) return send(msg.chat.id, '❌ Jumlah tidak valid.');
  await excel.setBudget(kategori, jumlah);
  send(msg.chat.id, `✅ Budget *${kategori}* diset ke *${rp(jumlah)}* untuk bulan ini.`);
});

bot.onText(re('cekbudget ?(.*)'), async (msg, match) => {
  const filter = (match[1] || '').trim().replace('#', '');
  const bulan  = now().format('MM/YYYY');
  const list   = await excel.getBudgetList(bulan);
  if (!list.length) return send(msg.chat.id, '📭 Belum ada budget yang diset bulan ini.');

  const filtered = filter ? list.filter(b => b.kategori.toLowerCase().includes(filter.toLowerCase())) : list;
  let txt = `🎯 *BUDGET ${now().format('MMMM YYYY').toUpperCase()}*\n\n`;

  for (const b of filtered) {
    const pct = b.budget > 0 ? b.terpakai / b.budget * 100 : 0;
    const bar = progressBar(pct);
    const status = pct >= 100 ? '🚨' : pct >= 80 ? '⚠️' : '✅';
    txt += `${status} *${b.kategori}*\n`;
    txt += `   ${bar} ${pct.toFixed(0)}%\n`;
    txt += `   Terpakai: ${rp(b.terpakai)} / ${rp(b.budget)}\n`;
    txt += `   Sisa: *${rp(b.sisa)}*\n\n`;
  }
  send(msg.chat.id, txt);
});

// ─── HUTANG ────────────────────────────────────────────────────────────────────
bot.onText(re('hutang (\\S+) (\\d+) ?(.*)'), async (msg, match) => {
  const nama = match[1]; const jumlah = parseInt(match[2]); const ket = match[3] || '-';
  const id = await excel.tambahHutangPiutang('HUTANG', nama, jumlah, ket);
  send(msg.chat.id, `📋 Hutang ke *${nama}* sebesar *${rp(jumlah)}* dicatat.\n🆔 ID: #${id}`);
});

bot.onText(re('piutang (\\S+) (\\d+) ?(.*)'), async (msg, match) => {
  const nama = match[1]; const jumlah = parseInt(match[2]); const ket = match[3] || '-';
  const id = await excel.tambahHutangPiutang('PIUTANG', nama, jumlah, ket);
  send(msg.chat.id, `📋 Piutang dari *${nama}* sebesar *${rp(jumlah)}* dicatat.\n🆔 ID: #${id}`);
});

bot.onText(re('bayarhutang (\\S+) (\\d+)'), async (msg, match) => {
  const nama = match[1]; const jumlah = parseInt(match[2]);
  const ok = await excel.bayarHutangPiutang('HUTANG', nama, jumlah);
  send(msg.chat.id, ok
    ? `✅ Pembayaran hutang ke *${nama}* sebesar *${rp(jumlah)}* dicatat.`
    : `❌ Data hutang aktif untuk *${nama}* tidak ditemukan.`);
});

bot.onText(re('terimapiutang (\\S+) (\\d+)'), async (msg, match) => {
  const nama = match[1]; const jumlah = parseInt(match[2]);
  const ok = await excel.bayarHutangPiutang('PIUTANG', nama, jumlah);
  send(msg.chat.id, ok
    ? `✅ Penerimaan piutang dari *${nama}* sebesar *${rp(jumlah)}* dicatat.`
    : `❌ Data piutang aktif untuk *${nama}* tidak ditemukan.`);
});

bot.onText(re('listhutang$'), async (msg) => {
  const list = await excel.getHutangPiutang('HUTANG');
  if (!list.length) return send(msg.chat.id, '✅ Tidak ada hutang aktif.');
  let txt = `💳 *DAFTAR HUTANG AKTIF*\n\n`;
  let total = 0;
  for (const h of list) {
    txt += `👤 *${h.nama}* — Sisa: *${rp(h.sisa)}*\n   Ket: ${h.keterangan} | ${h.tanggal}\n\n`;
    total += h.sisa;
  }
  txt += `💰 *Total Hutang: ${rp(total)}*`;
  send(msg.chat.id, txt);
});

bot.onText(re('listpiutang$'), async (msg) => {
  const list = await excel.getHutangPiutang('PIUTANG');
  if (!list.length) return send(msg.chat.id, '✅ Tidak ada piutang aktif.');
  let txt = `💵 *DAFTAR PIUTANG AKTIF*\n\n`;
  let total = 0;
  for (const h of list) {
    txt += `👤 *${h.nama}* — Sisa: *${rp(h.sisa)}*\n   Ket: ${h.keterangan} | ${h.tanggal}\n\n`;
    total += h.sisa;
  }
  txt += `💰 *Total Piutang: ${rp(total)}*`;
  send(msg.chat.id, txt);
});

// ─── TARGET TABUNGAN ──────────────────────────────────────────────────────────
bot.onText(re('buattarget (.+) (\\d+)'), async (msg, match) => {
  const nama   = match[1].trim();
  const target = parseInt(match[2]);
  const ok = await excel.buatTarget(nama, target);
  send(msg.chat.id, ok
    ? `🏦 Target *${nama}* dibuat!\n🎯 Target: *${rp(target)}*`
    : `❌ Target dengan nama *${nama}* sudah ada.`);
});

bot.onText(re('nabung (.+) (\\d+)'), async (msg, match) => {
  const nama   = match[1].trim();
  const jumlah = parseInt(match[2]);
  const ok = await excel.nabung(nama, jumlah);
  if (!ok) return send(msg.chat.id, `❌ Target *${nama}* tidak ditemukan.`);

  const list  = await excel.getTargetList();
  const t     = list.find(x => x.nama.toLowerCase() === nama.toLowerCase());
  const pct   = t ? Math.min(t.terkumpul / t.target * 100, 100) : 0;
  const bar   = progressBar(pct);
  send(msg.chat.id,
    `✅ *Tabungan ditambah!*\n\n` +
    `🏦 Target: *${nama}*\n` +
    `💰 Ditambah: *${rp(jumlah)}*\n\n` +
    `${bar} *${pct.toFixed(1)}%*\n` +
    `Terkumpul: ${rp(t.terkumpul)} / ${rp(t.target)}\n` +
    (pct >= 100 ? '🎉 *TARGET TERCAPAI!*' : `Sisa: ${rp(t.sisa)}`)
  );
});

bot.onText(re('cektarget ?(.*)'), async (msg, match) => {
  const filter = (match[1] || '').trim().toLowerCase();
  const list   = await excel.getTargetList();
  if (!list.length) return send(msg.chat.id, '📭 Belum ada target tabungan.');

  const filtered = filter ? list.filter(t => t.nama.toLowerCase().includes(filter)) : list;
  let txt = `🏦 *TARGET TABUNGAN*\n\n`;
  for (const t of filtered) {
    const pct = t.target > 0 ? Math.min(t.terkumpul / t.target * 100, 100) : 0;
    const bar = progressBar(pct);
    txt += `🎯 *${t.nama}*\n`;
    txt += `   ${bar} *${pct.toFixed(1)}%*\n`;
    txt += `   ${rp(t.terkumpul)} / ${rp(t.target)}\n`;
    txt += `   Sisa: *${rp(t.sisa)}*\n\n`;
  }
  send(msg.chat.id, txt);
});

// ─── TRANSAKSI RUTIN ──────────────────────────────────────────────────────────
bot.onText(re('rutin add (masuk|keluar) (\\d+) (.+) (\\d{1,2})'), async (msg, match) => {
  const tipe       = match[1];
  const jumlah     = parseInt(match[2]);
  const teks       = match[3];
  const tanggal    = match[4];
  const kategori   = parseKategori(teks);
  const keterangan = stripKategori(teks);
  const id = await excel.addRutin(tipe, jumlah, keterangan, tanggal, kategori);
  send(msg.chat.id,
    `✅ *Transaksi rutin ditambah!*\n\n` +
    `🔁 Tipe: ${tipe.toUpperCase()}\n` +
    `💰 Jumlah: *${rp(jumlah)}*\n` +
    `📝 Ket: ${keterangan}\n` +
    `📅 Setiap tanggal: *${tanggal}*\n` +
    `🆔 ID: #${id}`
  );
});

bot.onText(re('rutin list$'), async (msg) => {
  const list = await excel.getRutinList();
  if (!list.length) return send(msg.chat.id, '📭 Belum ada transaksi rutin.');
  let txt = `🔁 *TRANSAKSI RUTIN*\n\n`;
  for (const r of list) {
    txt += `🆔 #${r.id} | Tgl ${r.tanggal} setiap bulan\n`;
    txt += `   ${r.tipe === 'MASUK' ? '💰' : '💸'} ${rp(r.jumlah)} — ${r.keterangan}`;
    if (r.kategori && r.kategori !== '-') txt += ` [${r.kategori}]`;
    txt += '\n\n';
  }
  send(msg.chat.id, txt);
});

bot.onText(re('rutin hapus (\\d+)'), async (msg, match) => {
  const id = match[1];
  const ok = await excel.hapusRutin(id);
  send(msg.chat.id, ok ? `🗑️ Transaksi rutin #${id} dihapus.` : `❌ ID #${id} tidak ditemukan.`);
});

// ─── CARI & FILTER ────────────────────────────────────────────────────────────
bot.onText(re('cari (.+)'), async (msg, match) => {
  const keyword = match[1].trim();
  const rows    = await excel.cariTransaksi(keyword);
  if (!rows.length) return send(msg.chat.id, `🔍 Tidak ada transaksi dengan kata "*${keyword}*".`);

  let txt = `🔍 *Hasil pencarian "${keyword}"* (${rows.length} hasil)\n\n`;
  for (const r of rows.slice(0, 15)) {
    txt += `${r.tipe === 'MASUK' ? '💰' : '💸'} ${r.tanggal} — *${rp(r.jumlah)}*\n`;
    txt += `   ${r.keterangan}`;
    if (r.kategori && r.kategori !== '-') txt += ` [${r.kategori}]`;
    txt += '\n\n';
  }
  if (rows.length > 15) txt += `_...dan ${rows.length - 15} lainnya_`;
  send(msg.chat.id, txt);
});

bot.onText(re('filter (#\\S+)'), async (msg, match) => {
  const kat  = match[1].replace('#', '');
  const rows = await excel.getTransaksi({ kategori: kat });
  if (!rows.length) return send(msg.chat.id, `📭 Tidak ada transaksi dengan kategori *${kat}*.`);
  let txt = `🏷️ *Transaksi Kategori #${kat}* (${rows.length} data)\n\n`;
  for (const r of rows.slice(-10).reverse()) {
    txt += `${r.tipe === 'MASUK' ? '💰' : '💸'} ${r.tanggal} — *${rp(r.jumlah)}*\n   ${r.keterangan}\n\n`;
  }
  send(msg.chat.id, txt);
});

bot.onText(re('terbesar$'), async (msg) => {
  const list = await excel.getTopTransaksi('KELUAR', 5);
  if (!list.length) return send(msg.chat.id, '📭 Belum ada pengeluaran bulan ini.');
  let txt = `📊 *5 PENGELUARAN TERBESAR BULAN INI*\n\n`;
  list.forEach((r, i) => { txt += `${i + 1}. *${rp(r.jumlah)}* — ${r.keterangan}\n`; });
  send(msg.chat.id, txt);
});

bot.onText(re('terkecil$'), async (msg) => {
  const list = await excel.getTopTransaksi('KELUAR', 50);
  const kecil = list.reverse().slice(0, 5);
  if (!kecil.length) return send(msg.chat.id, '📭 Belum ada pengeluaran bulan ini.');
  let txt = `📊 *5 PENGELUARAN TERKECIL BULAN INI*\n\n`;
  kecil.forEach((r, i) => { txt += `${i + 1}. *${rp(r.jumlah)}* — ${r.keterangan}\n`; });
  send(msg.chat.id, txt);
});

// ─── ANALISIS ─────────────────────────────────────────────────────────────────
bot.onText(re('analisis$'), async (msg) => {
  const { ini, lalu } = await excel.getAnalisis();
  const bulanIni = now().format('MMMM YYYY');

  const selisihMasuk  = ini.masuk  - lalu.masuk;
  const selisihKeluar = ini.keluar - lalu.keluar;
  const rasio = ini.masuk > 0 ? (ini.keluar / ini.masuk * 100).toFixed(1) : 0;

  let insight = '';
  if (rasio > 80) insight += '⚠️ Pengeluaran >80% dari pemasukan, perlu dihemat!\n';
  else if (rasio < 50) insight += '✅ Keuangan sehat! Pengeluaran <50% dari pemasukan.\n';

  for (const [kat, val] of Object.entries(ini.kategoriMap)) {
    const laluVal = lalu.kategoriMap[kat] || 0;
    if (laluVal > 0 && val > laluVal * 1.3) {
      insight += `📈 *${kat}* naik ${((val - laluVal) / laluVal * 100).toFixed(0)}% vs bulan lalu\n`;
    }
  }

  send(msg.chat.id,
    `🔍 *ANALISIS KEUANGAN ${bulanIni.toUpperCase()}*\n\n` +
    `💰 Pemasukan: *${rp(ini.masuk)}* (${selisihMasuk >= 0 ? '+' : ''}${rp(selisihMasuk)} vs lalu)\n` +
    `💸 Pengeluaran: *${rp(ini.keluar)}* (${selisihKeluar >= 0 ? '+' : ''}${rp(selisihKeluar)} vs lalu)\n` +
    `📊 Rasio pengeluaran: *${rasio}%*\n\n` +
    (insight ? `💡 *Insight:*\n${insight}` : '✅ Tidak ada peringatan khusus bulan ini.')
  );
});

bot.onText(re('bandingkan$'), async (msg) => {
  const { ini, lalu } = await excel.getAnalisis();
  const bulanIni  = now().format('MMMM YYYY');
  const bulanLalu = now().subtract(1, 'month').format('MMMM YYYY');

  const diff = (a, b) => {
    if (b === 0) return a > 0 ? '🆕 baru' : '-';
    const pct = ((a - b) / b * 100).toFixed(1);
    return (a >= b ? '📈 +' : '📉 ') + pct + '%';
  };

  send(msg.chat.id,
    `⚖️ *PERBANDINGAN BULAN INI VS LALU*\n\n` +
    `┌─────────────────────────────┐\n` +
    `│         ${bulanLalu.slice(0, 10).padEnd(10)} │ ${bulanIni.slice(0, 10).padEnd(10)}\n` +
    `├─────────────────────────────┤\n` +
    `│ Masuk  : ${rp(lalu.masuk).padEnd(12)} │ ${rp(ini.masuk)}\n` +
    `│ Keluar : ${rp(lalu.keluar).padEnd(12)} │ ${rp(ini.keluar)}\n` +
    `│ Saldo  : ${rp(lalu.saldo).padEnd(12)} │ ${rp(ini.saldo)}\n` +
    `└─────────────────────────────┘\n\n` +
    `📊 *Perubahan:*\n` +
    `Masuk:  ${diff(ini.masuk, lalu.masuk)}\n` +
    `Keluar: ${diff(ini.keluar, lalu.keluar)}\n` +
    `Saldo:  ${diff(ini.saldo, lalu.saldo)}`
  );
});

bot.onText(re('tren$'), (msg) => {
  // delegate ke grafiktren
  bot.emit('text', { ...msg, text: `${PREFIX}grafiktren` }, [null, '']);
});

bot.onText(re('rasioku$'), async (msg) => {
  const { masuk, keluar, saldo } = await excel.getSaldo();
  const rasio  = masuk > 0 ? (keluar / masuk * 100).toFixed(1) : 0;
  const tabung = masuk > 0 ? ((masuk - keluar) / masuk * 100).toFixed(1) : 0;
  const bar    = progressBar(parseFloat(rasio));
  const status = rasio > 80 ? '🚨 Boros' : rasio > 60 ? '⚠️ Perlu Hati-hati' : '✅ Sehat';

  send(msg.chat.id,
    `📊 *RASIO KEUANGAN KAMU*\n\n` +
    `💰 Total Masuk:  *${rp(masuk)}*\n` +
    `💸 Total Keluar: *${rp(keluar)}*\n` +
    `💳 Saldo:        *${rp(saldo)}*\n\n` +
    `📉 Rasio Pengeluaran: *${rasio}%*\n` +
    `${bar}\n` +
    `Status: *${status}*\n\n` +
    `💾 Tingkat Tabungan: *${tabung}%*`
  );
});

// ─── EXPORT EXCEL ─────────────────────────────────────────────────────────────
bot.onText(re('export$'), async (msg) => {
  try {
    send(msg.chat.id, '⏳ Menyiapkan file Excel...');
    await bot.sendDocument(msg.chat.id, excel.getFilePath(), {
      caption: `📁 *File Keuangan* — ${now().format('DD/MM/YYYY HH:mm')}`,
      parse_mode: 'Markdown',
    });
  } catch (e) {
    console.error(e);
    send(msg.chat.id, '❌ Gagal mengirim file Excel.');
  }
});

// ─── CRON JOBS ────────────────────────────────────────────────────────────────
let OWNER_CHAT_ID = null;

// Tangkap chat ID pertama yang mengirim pesan apapun
bot.on('message', (msg) => {
  if (!OWNER_CHAT_ID) {
    OWNER_CHAT_ID = msg.chat.id;
    console.log(`✅ Chat ID pemilik: ${OWNER_CHAT_ID}`);
  }
});

// Laporan mingguan — setiap Senin pagi 07:00 WITA
cron.schedule('0 7 * * 1', async () => {
  if (!OWNER_CHAT_ID) return;
  try {
    const bulan = now().format('MM/YYYY');
    const { masuk, keluar, saldo } = await excel.getRingkasanBulan(bulan);
    send(OWNER_CHAT_ID,
      `📅 *LAPORAN MINGGUAN OTOMATIS*\n\n` +
      `Bulan: *${now().format('MMMM YYYY')}* (berjalan)\n\n` +
      `💰 Pemasukan:   *${rp(masuk)}*\n` +
      `💸 Pengeluaran: *${rp(keluar)}*\n` +
      `💳 Saldo:       *${rp(saldo)}*\n\n` +
      `_Semangat jaga keuanganmu! 💪_`
    );
  } catch (e) { console.error('Cron weekly error:', e); }
}, { timezone: TIMEZONE });

// Laporan bulanan — setiap tanggal 1 pukul 08:00 WITA
cron.schedule('0 8 1 * *', async () => {
  if (!OWNER_CHAT_ID) return;
  try {
    const bulanLalu = now().subtract(1, 'month');
    const bulanKey  = bulanLalu.format('MM/YYYY');
    const { masuk, keluar, saldo } = await excel.getRingkasanBulan(bulanKey);
    send(OWNER_CHAT_ID,
      `📊 *LAPORAN BULANAN — ${bulanLalu.format('MMMM YYYY').toUpperCase()}*\n\n` +
      `💰 Total Pemasukan:   *${rp(masuk)}*\n` +
      `💸 Total Pengeluaran: *${rp(keluar)}*\n` +
      `💳 Saldo Akhir:       *${rp(saldo)}*\n\n` +
      `Ketik \`.analisis\` untuk insight lebih lanjut 🔍`
    );
  } catch (e) { console.error('Cron monthly error:', e); }
}, { timezone: TIMEZONE });

// Pengingat transaksi rutin — cek setiap hari pukul 08:00 WITA
cron.schedule('0 8 * * *', async () => {
  if (!OWNER_CHAT_ID) return;
  try {
    const hari   = now().date();
    const besok  = now().add(1, 'day').date();
    const list   = await excel.getRutinList();
    const reminder = list.filter(r => r.aktif === 'YA' && parseInt(r.tanggal) === besok);
    for (const r of reminder) {
      send(OWNER_CHAT_ID,
        `🔔 *PENGINGAT TRANSAKSI RUTIN*\n\n` +
        `Besok (tgl ${besok}) ada transaksi rutin:\n` +
        `${r.tipe === 'MASUK' ? '💰' : '💸'} *${r.keterangan}* — ${rp(r.jumlah)}\n` +
        (r.kategori !== '-' ? `🏷️ Kategori: ${r.kategori}` : '')
      );
    }

    // Auto-catat transaksi rutin hari ini
    const hari_ini = list.filter(r => r.aktif === 'YA' && parseInt(r.tanggal) === hari);
    for (const r of hari_ini) {
      await excel.tambahTransaksi(r.tipe, r.jumlah, r.keterangan + ' (Rutin)', r.kategori);
      send(OWNER_CHAT_ID,
        `✅ *Transaksi rutin otomatis dicatat!*\n` +
        `${r.tipe === 'MASUK' ? '💰' : '💸'} *${r.keterangan}* — ${rp(r.jumlah)}`
      );
    }
  } catch (e) { console.error('Cron daily error:', e); }
}, { timezone: TIMEZONE });

// ─── START ───────────────────────────────────────────────────────────────────
console.log('🤖 Bot Keuangan berjalan...');
console.log('📊 Ketik .bantuan untuk melihat semua perintah');
