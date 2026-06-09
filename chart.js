const QuickChart = require('quickchart-js');
const https = require('https');
const http = require('http');

function rupiah(n) {
  return 'Rp ' + Number(n).toLocaleString('id-ID');
}

// Ambil gambar dari URL QuickChart sebagai Buffer
function fetchImageBuffer(url) {
  return new Promise((resolve, reject) => {
    const client = url.startsWith('https') ? https : http;
    client.get(url, (res) => {
      const chunks = [];
      res.on('data', chunk => chunks.push(chunk));
      res.on('end', () => resolve(Buffer.concat(chunks)));
      res.on('error', reject);
    }).on('error', reject);
  });
}

async function buildChart(config, width = 800, height = 500) {
  const qc = new QuickChart();
  qc.setConfig(config);
  qc.setWidth(width);
  qc.setHeight(height);
  qc.setBackgroundColor('#ffffff');
  const url = await qc.getShortUrl();
  return fetchImageBuffer(url);
}

// Grafik batang: pemasukan vs pengeluaran per bulan
async function grafikBulanan(ringkasanRows) {
  const labels = ringkasanRows.map(r => r.bulan);
  const masuk  = ringkasanRows.map(r => r.total_masuk || 0);
  const keluar = ringkasanRows.map(r => r.total_keluar || 0);

  return buildChart({
    type: 'bar',
    data: {
      labels,
      datasets: [
        {
          label: 'Pemasukan',
          data: masuk,
          backgroundColor: 'rgba(26, 122, 74, 0.8)',
          borderColor: '#1A7A4A',
          borderWidth: 2,
        },
        {
          label: 'Pengeluaran',
          data: keluar,
          backgroundColor: 'rgba(192, 57, 43, 0.8)',
          borderColor: '#C0392B',
          borderWidth: 2,
        },
      ],
    },
    options: {
      plugins: {
        title: {
          display: true,
          text: 'Pemasukan vs Pengeluaran per Bulan',
          font: { size: 18, weight: 'bold' },
          color: '#2C3E50',
        },
        legend: { position: 'top' },
      },
      scales: {
        y: {
          beginAtZero: true,
          grid: { color: 'rgba(0,0,0,0.05)' },
        },
        x: { grid: { display: false } },
      },
    },
  });
}

// Grafik pie: pengeluaran per kategori bulan ini
async function grafikKategori(kategoriMap, bulan) {
  const labels = Object.keys(kategoriMap);
  const data   = Object.values(kategoriMap);
  const palette = [
    '#E74C3C','#3498DB','#2ECC71','#F39C12',
    '#9B59B6','#1ABC9C','#E67E22','#34495E',
  ];

  return buildChart({
    type: 'doughnut',
    data: {
      labels,
      datasets: [{
        data,
        backgroundColor: palette.slice(0, labels.length),
        borderWidth: 2,
        borderColor: '#ffffff',
      }],
    },
    options: {
      plugins: {
        title: {
          display: true,
          text: `Pengeluaran per Kategori — ${bulan}`,
          font: { size: 18, weight: 'bold' },
          color: '#2C3E50',
        },
        legend: { position: 'right' },
      },
    },
  });
}

// Grafik tren saldo 6 bulan (line chart)
async function grafikTren(ringkasanRows) {
  const labels = ringkasanRows.map(r => r.bulan);
  const saldo  = ringkasanRows.map(r => (r.total_masuk || 0) - (r.total_keluar || 0));

  return buildChart({
    type: 'line',
    data: {
      labels,
      datasets: [{
        label: 'Saldo Bulanan',
        data: saldo,
        borderColor: '#2980B9',
        backgroundColor: 'rgba(41, 128, 185, 0.15)',
        borderWidth: 3,
        pointBackgroundColor: '#2980B9',
        pointRadius: 6,
        fill: true,
        tension: 0.4,
      }],
    },
    options: {
      plugins: {
        title: {
          display: true,
          text: 'Tren Saldo 6 Bulan Terakhir',
          font: { size: 18, weight: 'bold' },
          color: '#2C3E50',
        },
        legend: { position: 'top' },
      },
      scales: {
        y: { grid: { color: 'rgba(0,0,0,0.05)' } },
        x: { grid: { display: false } },
      },
    },
  });
}

// Grafik progress target tabungan (horizontal bar)
async function grafikTarget(targetList) {
  const labels = targetList.map(t => t.nama);
  const pct    = targetList.map(t => t.target > 0 ? Math.min(t.terkumpul / t.target * 100, 100) : 0);
  const colors = pct.map(p => p >= 100 ? '#2ECC71' : p >= 50 ? '#F39C12' : '#3498DB');

  return buildChart({
    type: 'horizontalBar',
    data: {
      labels,
      datasets: [{
        label: '% Terkumpul',
        data: pct,
        backgroundColor: colors,
        borderWidth: 0,
      }],
    },
    options: {
      plugins: {
        title: {
          display: true,
          text: 'Progress Target Tabungan',
          font: { size: 18, weight: 'bold' },
          color: '#2C3E50',
        },
        legend: { display: false },
      },
      scales: {
        x: {
          min: 0, max: 100,
          grid: { color: 'rgba(0,0,0,0.05)' },
        },
        y: { grid: { display: false } },
      },
    },
  }, 800, Math.max(300, targetList.length * 80));
}

module.exports = { grafikBulanan, grafikKategori, grafikTren, grafikTarget };
