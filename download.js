/* Menu Download & Import: template Excel, import massal, dan laporan. */

const EXCELJS_URL = 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js';

// [judul kolom, nama field, lebar]. Tanda * = wajib.
const TEMPLATE_COLUMNS = [
  ['Nomor Inventaris', 'nomor_inventaris', 22],
  ['Nama Inventaris *', 'nama_inventaris', 30], ['Nama Detail', 'nama_detail', 24],
  ['Kategori', 'kategori', 18], ['Kode Cabang *', 'kode_cabang', 15], ['Kode Ruangan', 'kode_ruangan', 16],
  ['Merk', 'merk_brand', 16], ['Model / Tipe', 'model_tipe', 16], ['Nomor Seri', 'nomor_seri_pabrik', 20],
  ['Kondisi', 'kondisi', 18], ['Status', 'status', 12], ['Tanggal Dapatan', 'tanggal_dapatan', 17],
  ['Supplier', 'sumber_supplier', 20], ['Nomor Invoice', 'nomor_invoice', 18],
  ['Harga Dapatan', 'harga_dapatan', 16], ['Penyusutan % per Tahun', 'persen_penyusutan', 24],
  ['Panjang cm', 'panjang_cm', 12], ['Lebar cm', 'lebar_cm', 12], ['Tinggi cm', 'tinggi_cm', 12],
  ['Jarak Belakang cm', 'jarak_belakang_cm', 19], ['Jarak Samping cm', 'jarak_samping_cm', 19],
  ['Power Supply', 'power_supply', 16], ['Voltase', 'voltase', 12], ['Jenis Baterai', 'jenis_baterai', 16],
  ['Tipe Colokan', 'tipe_colokan', 16], ['Detail Dimensi', 'detail_dimensi', 28], ['Catatan', 'catatan', 30]
];
const NUMBER_FIELDS = ['harga_dapatan', 'persen_penyusutan', 'panjang_cm', 'lebar_cm', 'tinggi_cm',
  'jarak_belakang_cm', 'jarak_samping_cm'];

let excelLoading;
function loadExcel() {
  excelLoading = excelLoading || new Promise((resolve, reject) => {
    const script = document.createElement('script');
    script.src = EXCELJS_URL;
    script.onload = resolve;
    script.onerror = () => { excelLoading = null; script.remove(); reject(Error('Gagal memuat library Excel. Cek internet.')); };
    document.head.appendChild(script);
  });
  return excelLoading;
}

const allBranchUser = () => ['SUPER_USER', 'HOLDING'].includes(state.user.role);
const myBranches = () => state.branches.filter(b => allBranchUser() || String(state.user.kode_cabang).split(',').includes(String(b.kode_cabang)));

function openDownload() {
  options('repBranch', myBranches(), 'kode_cabang', 'nama_cabang');
  options('repCategory', state.categories, 'nama_kategori', 'nama_kategori');
  $('repBranch').options[0].text = $('repCategory').options[0].text = 'Semua';
}

function resetDownload() {
  $('importFile').value = '';
  $('importInfo').textContent = '';
  $('importInfo').classList.add('hidden');
}

/** Kunci tombol selama proses, tampilkan error. */
async function busy(button, task) {
  button.disabled = true;
  try {
    await loadExcel();
    await task();
  } catch (err) {
    if (!sessionExpired(err)) toast(err.message, true);
  } finally {
    button.disabled = false;
  }
}

async function saveWorkbook(book, name) {
  const url = URL.createObjectURL(new Blob([await book.xlsx.writeBuffer()],
    { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  const link = document.createElement('a');
  link.href = url;
  link.download = name;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}

function styleHeader(sheet) {
  sheet.getRow(1).eachCell(cell => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2563EB' } };
  });
  sheet.views = [{ state: 'frozen', ySplit: 1 }];
}

/* ---------- Template ---------- */

function downloadTemplate(button) {
  busy(button, async () => {
    const book = new ExcelJS.Workbook();
    const sheet = book.addWorksheet('Data');
    const help = book.addWorksheet('Petunjuk');
    const ref = book.addWorksheet('Referensi');
    sheet.columns = TEMPLATE_COLUMNS.map(([header, key, width]) => ({ header, key, width }));
    styleHeader(sheet);

    const codes = myBranches().map(b => String(b.kode_cabang));
    const rooms = state.rooms.filter(r => codes.includes(String(r.kode_cabang)));
    const lists = {
      kategori: state.categories.map(c => String(c.nama_kategori)),
      kode_cabang: codes,
      kode_ruangan: rooms.map(r => String(r.kode_ruangan)),
      kondisi: ['BAIK', 'PERLU PERBAIKAN', 'RUSAK'],
      status: ['AKTIF', 'NONAKTIF']
    };
    Object.keys(lists).forEach((key, i) => {
      const column = ref.getColumn(i + 1);
      column.values = [key, ...lists[key]];
      column.width = 24;
    });
    styleHeader(ref);

    TEMPLATE_COLUMNS.forEach(([, key]) => {
      const column = sheet.getColumn(key);
      const listIndex = Object.keys(lists).indexOf(key);
      for (let row = 2; row <= 501; row++) {
        const cell = sheet.getCell(row, column.number);
        if (key === 'tanggal_dapatan') cell.numFmt = 'yyyy-mm-dd';
        else if (key === 'harga_dapatan') cell.numFmt = '#,##0';
        else if (!NUMBER_FIELDS.includes(key)) cell.numFmt = '@';
        if (listIndex >= 0 && lists[key].length) {
          const letter = ref.getColumn(listIndex + 1).letter;
          cell.dataValidation = {
            type: 'list', allowBlank: true, showErrorMessage: true,
            formulae: [`Referensi!$${letter}$2:$${letter}$${lists[key].length + 1}`]
          };
        }
      }
    });

    help.columns = [{ header: 'Petunjuk pengisian', width: 90 }];
    styleHeader(help);
    help.addRows([
      ['Isi data di sheet "Data", mulai baris 2. Satu baris = satu aset.'],
      ['Kolom bertanda * wajib diisi. Jangan ubah judul kolom.'],
      ['Tanggal: YYYY-MM-DD, contoh 2026-12-21.'],
      ['Harga: angka saja, contoh 1500000. Penyusutan: 20 artinya 20% per tahun.'],
      ['Kondisi kosong dianggap BAIK, status kosong dianggap AKTIF.'],
      ['Maksimal 2000 baris per upload. Data baru: kosongkan Nomor Inventaris.'],
      [''],
      ['Kode cabang: ' + myBranches().map(b => `${b.kode_cabang} = ${b.nama_cabang}`).join('; ')],
      ...rooms.map(r => [`Ruangan ${r.kode_ruangan} = ${r.nama_ruangan} (cabang ${r.kode_cabang})`])
    ]);
    await saveWorkbook(book, 'template_inventaris.xlsx');
  });
}

/* ---------- Import ---------- */

function cellText(cell, field) {
  let value = cell.value;
  if (value && typeof value === 'object' && !(value instanceof Date)) {
    if (value.richText) value = value.richText.map(t => t.text).join('');
    else value = value.result ?? value.text ?? '';
  }
  if (value instanceof Date) return value.toISOString().slice(0, 10);
  if (typeof value === 'number' && field === 'persen_penyusutan' && String(cell.numFmt).includes('%')) {
    return String(value * 100);
  }
  let text = String(value ?? '').trim();
  if (field === 'tanggal_dapatan') {
    const m = text.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/); // 21/12/2026
    if (m) text = `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  }
  if (typeof value === 'string' && NUMBER_FIELDS.includes(field)) {
    text = text.replace(/^rp\.?/i, '').replace(/[\s%]/g, '');
    if (field === 'harga_dapatan' && /^\d{1,3}(\.\d{3})+(,\d+)?$/.test(text)) text = text.replace(/\./g, '');
    text = text.replace(',', '.');
  }
  return text;
}

async function readRows(file) {
  const book = new ExcelJS.Workbook();
  try {
    await book.xlsx.load(await file.arrayBuffer());
  } catch (e) {
    throw Error('File tidak bisa dibaca. Pakai format .xlsx dari template.');
  }
  const sheet = book.getWorksheet('Data') || book.getWorksheet('Data Aset');
  if (!sheet) throw Error('Sheet "Data" tidak ada. Pakai template dari menu ini.');

  const clean = v => String(v ?? '').replace('*', '').trim().toLowerCase();
  const positions = {};
  sheet.getRow(1).eachCell((cell, number) => {
    const match = TEMPLATE_COLUMNS.find(c => clean(c[0]) === clean(cell.value));
    if (match) positions[match[1]] = number;
  });
  if (!positions.nama_inventaris || !positions.kode_cabang) throw Error('Judul kolom tidak sesuai template.');

  const rows = [];
  sheet.eachRow((row, number) => {
    if (number === 1) return;
    const data = {};
    Object.keys(positions).forEach(key => (data[key] = cellText(row.getCell(positions[key]), key)));
    if (Object.values(data).some(Boolean)) rows.push(Object.assign(data, { baris: number }));
  });
  return rows;
}

function importExcel(button) {
  busy(button, async () => {
    const file = $('importFile').files[0];
    if (!file) throw Error('Pilih file Excel dulu.');
    const rows = await readRows(file);
    if (!rows.length) throw Error('Sheet "Data" masih kosong.');
    if (rows.length > 2000) throw Error('Maksimal 2000 baris per upload.');
    if (!confirm(`Import ${rows.length} baris data?`)) return;

    const info = $('importInfo');
    info.textContent = 'Mengimport... jangan tutup halaman.';
    info.classList.remove('hidden');
    let result;
    try {
      result = await call('importInventory', token, rows);
    } catch (err) {
      info.textContent = 'Import gagal: ' + err.message;
      throw err;
    }
    if (result.errors.length) {
      info.innerHTML = `<b>Tidak ada data yang disimpan. Perbaiki ${result.errorCount} kesalahan lalu upload lagi:</b><br>` +
        result.errors.map(esc).join('<br>');
      return;
    }
    $('importFile').value = '';
    info.textContent = `Berhasil: ${result.saved} aset baru, ${result.updated} aset dilengkapi.`;
    await init();
  });
}

/* ---------- Laporan ---------- */

function downloadReport(button) {
  busy(button, async () => {
    const branch = $('repBranch').value;
    const category = $('repCategory').value;
    const condition = $('repCondition').value;
    const items = (await call('getReport', token)).reverse().filter(x =>
      (!branch || String(x.kode_cabang) === branch) &&
      (!category || x.kategori === category) &&
      (!condition || String(x.kondisi).toUpperCase() === condition));
    if (!items.length) throw Error('Tidak ada data untuk filter ini.');

    const book = new ExcelJS.Workbook();
    const summary = book.addWorksheet('Ringkasan');
    const detail = book.addWorksheet('Data Aset');
    const money = ['harga_dapatan', 'akumulasi_penyusutan', 'nilai_saat_ini'];

    detail.columns = [
      ...TEMPLATE_COLUMNS,
      ['Nama Cabang', 'nama_cabang', 20], ['Nama Ruangan', 'nama_ruangan', 20],
      ['Akumulasi Penyusutan', 'akumulasi_penyusutan', 23], ['Nilai Saat Ini', 'nilai_saat_ini', 18]
    ].map(([header, key, width]) => ({ header: header.replace(' *', ''), key, width }));
    items.forEach(x => {
      const row = {};
      detail.columns.forEach(c => {
        const value = x[c.key] ?? '';
        row[c.key] = value !== '' && (money.includes(c.key) || NUMBER_FIELDS.includes(c.key)) ? Number(value) : value;
      });
      detail.addRow(row);
    });
    money.forEach(key => (detail.getColumn(key).numFmt = '#,##0'));
    styleHeader(detail);
    detail.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: detail.columns.length } };

    summary.columns = [{ width: 32 }, { width: 12 }, { width: 20 }, { width: 23 }, { width: 20 }];
    summary.addRow(['Laporan Inventaris']).font = { bold: true, size: 14 };
    summary.addRow(['Dicetak ' + new Date().toLocaleString('id-ID') + ' oleh ' + state.user.nama]);
    [['Cabang', 'nama_cabang'], ['Kategori', 'kategori'], ['Kondisi', 'kondisi']].forEach(([title, key]) => {
      summary.addRow([]);
      summary.addRow([title, 'Jumlah', 'Harga Dapatan', 'Akumulasi Penyusutan', 'Nilai Saat Ini']).font = { bold: true };
      const groups = {};
      const total = [0, 0, 0, 0];
      items.forEach(x => {
        const group = groups[x[key] || '-'] = groups[x[key] || '-'] || [0, 0, 0, 0];
        [1, ...money.map(m => Number(x[m] || 0))].forEach((v, i) => { group[i] += v; total[i] += v; });
      });
      Object.keys(groups).sort().forEach(name => summary.addRow([name, ...groups[name]]));
      summary.addRow(['TOTAL', ...total]).font = { bold: true };
    });
    [3, 4, 5].forEach(n => (summary.getColumn(n).numFmt = '#,##0'));

    await saveWorkbook(book, `laporan_inventaris_${new Date().toLocaleDateString('sv-SE')}.xlsx`);
  });
}
