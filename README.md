# 💰 Bot Telegram Keuangan Pribadi

Bot Telegram untuk tracking keuangan lengkap, terhubung dengan file Excel (.xlsx).

---

## 🚀 Cara Install & Jalankan

### 1. Pastikan Node.js sudah terinstall
```bash
node -v   # minimal v18
```

### 2. Install semua dependencies
```bash
npm install
```

### 3. Ganti token bot
Buka file `main.js`, cari baris ini:
```js
const TOKEN = 'GANTI_DENGAN_TOKEN_BOT_KAMU';
```
Ganti dengan token dari @BotFather di Telegram.

### 4. Jalankan bot
```bash
npm run bot      # pakai nodemon (auto-restart)
# atau
npm start        # pakai node biasa
```

---

## 📁 Struktur File

```
telegram-keuangan/
├── main.js          ← File utama bot
├── excel.js         ← Semua operasi baca/tulis Excel
├── chart.js         ← Generator grafik (PNG)
├── format.js        ← Helper format angka & teks
├── package.json
├── README.md
└── keuangan.xlsx    ← Dibuat otomatis saat bot pertama jalan
```

---

## 📖 Daftar Perintah

### 💰 Transaksi
| Perintah | Contoh | Keterangan |
|---|---|---|
| `.masuk <jml> <ket> [#kat]` | `.masuk 3000000 gaji #lainnya` | Catat pemasukan |
| `.keluar <jml> <ket> [#kat]` | `.keluar 50000 makan siang #makan` | Catat pengeluaran |
| `.hapus <id>` | `.hapus 5` | Hapus transaksi by ID |
| `.listmasuk [hal]` | `.listmasuk 2` | Riwayat pemasukan |
| `.listkeluar [hal]` | `.listkeluar` | Riwayat pengeluaran |

### 📊 Laporan
| Perintah | Keterangan |
|---|---|
| `.saldo` | Saldo total saat ini |
| `.ringkasan [mm yyyy]` | Rekap bulan (default: bulan ini) |
| `.laporan harian` | Rekap hari ini |
| `.laporan mingguan` | Rekap 7 hari terakhir |
| `.laporan bulanan` | Rekap bulan berjalan |

### 📈 Grafik
| Perintah | Keterangan |
|---|---|
| `.grafik` | Batang: pemasukan vs pengeluaran per bulan |
| `.grafikbulan` | Pie: pengeluaran per kategori bulan ini |
| `.grafiktren` | Line: tren saldo 6 bulan terakhir |
| `.grafiktarget` | Bar horizontal: progress target tabungan |

### 🎯 Budget
| Perintah | Contoh | Keterangan |
|---|---|---|
| `.setbudget <kat> <jml>` | `.setbudget makan 500000` | Set batas budget per kategori |
| `.cekbudget [kat]` | `.cekbudget makan` | Cek sisa budget |

### 💳 Hutang & Piutang
| Perintah | Contoh | Keterangan |
|---|---|---|
| `.hutang <nama> <jml> [ket]` | `.hutang Budi 200000 pinjam` | Catat hutang kamu |
| `.piutang <nama> <jml> [ket]` | `.piutang Ani 150000` | Catat orang yang hutang |
| `.bayarhutang <nama> <jml>` | `.bayarhutang Budi 100000` | Catat pembayaran hutang |
| `.terimapiutang <nama> <jml>` | `.terimapiutang Ani 150000` | Catat penerimaan piutang |
| `.listhutang` | — | Lihat semua hutang aktif |
| `.listpiutang` | — | Lihat semua piutang aktif |

### 🏦 Target Tabungan
| Perintah | Contoh | Keterangan |
|---|---|---|
| `.buattarget <nama> <jml>` | `.buattarget liburan 5000000` | Buat target baru |
| `.nabung <nama> <jml>` | `.nabung liburan 500000` | Tambah tabungan |
| `.cektarget [nama]` | `.cektarget liburan` | Lihat progress |

### 🔁 Transaksi Rutin
| Perintah | Contoh | Keterangan |
|---|---|---|
| `.rutin add <tipe> <jml> <ket> <tgl>` | `.rutin add keluar 150000 netflix 1` | Tambah transaksi rutin |
| `.rutin list` | — | Lihat semua rutin |
| `.rutin hapus <id>` | `.rutin hapus 2` | Hapus transaksi rutin |

> Tansaksi rutin otomatis dicatat setiap harinya pada pukul 08:00 WITA.

### 🔍 Cari & Analisis
| Perintah | Keterangan |
|---|---|
| `.cari <keyword>` | Cari transaksi berdasarkan kata kunci |
| `.filter #kategori` | Filter transaksi per kategori |
| `.terbesar` | 5 pengeluaran terbesar bulan ini |
| `.terkecil` | 5 pengeluaran terkecil bulan ini |
| `.analisis` | Analisis + insight keuangan |
| `.bandingkan` | Bulan ini vs bulan lalu |
| `.tren` | Tren saldo (grafik) |
| `.rasioku` | Rasio pengeluaran vs pemasukan |

### 📁 Export
| Perintah | Keterangan |
|---|---|
| `.export` | Kirim file keuangan.xlsx ke chat |

---

## 🏷️ Kategori Default
Gunakan hashtag di akhir keterangan:

`#makan` `#transport` `#belanja` `#tagihan` `#hiburan` `#kesehatan` `#tabungan` `#lainnya`

**Contoh:**
```
.keluar 15000 ojek #transport
.keluar 80000 groceries #belanja
.masuk 500000 freelance #lainnya
```

---

## 🔔 Notifikasi Otomatis
- ⚠️ **Budget 80%** — peringatan saat pengeluaran kategori mencapai 80%
- 🚨 **Budget habis** — alert saat budget terpakai 100%
- 📅 **Pengingat rutin** — H-1 sebelum transaksi rutin jatuh tempo
- ✅ **Auto-catat rutin** — transaksi rutin dicatat otomatis setiap hari pukul 08:00
- 📊 **Laporan mingguan** — setiap Senin pagi pukul 07:00
- 📈 **Laporan bulanan** — setiap tanggal 1 pukul 08:00

---

## 📊 Struktur Excel (6 Sheet)
1. **Transaksi** — semua riwayat pemasukan & pengeluaran
2. **Ringkasan** — rekap bulanan otomatis
3. **Budget** — daftar budget per kategori
4. **Hutang_Piutang** — catatan hutang & piutang
5. **Target_Tabungan** — progress menabung
6. **Transaksi_Rutin** — jadwal transaksi otomatis

---

## ⚙️ Konfigurasi
Di `main.js`:
```js
const TOKEN    = 'TOKEN_BOT_KAMU';   // Token dari @BotFather
const TIMEZONE = 'Asia/Makassar';    // Ganti sesuai wilayah kamu
const PREFIX   = '.';                // Prefix command, bisa diganti
```
