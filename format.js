function rp(n) {
  return 'Rp ' + Number(n).toLocaleString('id-ID');
}

function progressBar(pct, len = 10) {
  const filled = Math.round((Math.min(pct, 100) / 100) * len);
  return '█'.repeat(filled) + '░'.repeat(len - filled);
}

function paginasi(rows, page = 1, perPage = 10) {
  const total = rows.length;
  const start = (page - 1) * perPage;
  const items = rows.slice(start, start + perPage);
  const totalPage = Math.ceil(total / perPage);
  return { items, page, totalPage, total };
}

module.exports = { rp, progressBar, paginasi };
