// Apps Script untuk Buku Kas POS Caringin
// Sheet: Buku Kas Caringin
const SHEET_ID = '1kbYTM08n0tKCXXpsEZ8ETI8xJHJkViwoGEoU9l4cnNs';
const TAB_LAPORAN = 'Laporan Harian';
const TAB_TRX = 'Transaksi';
const H_LAPORAN = ['Tanggal','Saldo Awal','Total Pemasukan','Cash','Debit','QRIS','Total Pengeluaran','Saldo Kas','Total Saldo','Setoran','Saldo Akhir','Diperbarui'];
const H_TRX = ['Tanggal','Tipe','No Transaksi','Metode','Keterangan','Nominal','Waktu'];

function getTab_(nama, header) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(nama);
  if (!sh && nama === TAB_LAPORAN) sh = ss.getSheets()[0].setName(TAB_LAPORAN);
  if (!sh) sh = ss.insertSheet(nama);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#dbeafe');
    sh.setFrozenRows(1);
  }
  sh.getRange('A:A').setNumberFormat('@');
  if (nama === TAB_TRX) sh.getRange('G:G').setNumberFormat('@');
  return sh;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const tgl = String(d.tanggal);
    const trx = d.transaksi || [];
    let cash = 0, debit = 0, qris = 0, keluar = 0;
    trx.forEach(t => {
      const n = Number(t.nominal) || 0;
      if (t.tipe === 'masuk') {
        if (t.metode === 'Cash') cash += n;
        else if (t.metode === 'Debit') debit += n;
        else if (t.metode === 'QRIS') qris += n;
      } else keluar += n;
    });
    const masuk = cash + debit + qris;

    // Laporan harian (timpa baris tanggal yang sama)
    const sh = getTab_(TAB_LAPORAN, H_LAPORAN);
    const baris = [tgl, d.saldoAwal||0, masuk, cash, debit, qris, keluar, d.saldoKas||0, d.totalSaldo||0, d.setoranHariIni||0, d.saldoAkhir||0, new Date()];
    const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
    let idx = -1;
    rows.forEach((r, i) => { if (String(r[0]) === tgl) idx = i + 2; });
    if (idx > 0) sh.getRange(idx, 1, 1, baris.length).setValues([baris]);
    else sh.appendRow(baris);

    // Rincian transaksi (hapus tanggal lama, tulis ulang)
    const st = getTab_(TAB_TRX, H_TRX);
    for (let r = st.getLastRow(); r >= 2; r--) {
      if (String(st.getRange(r, 1).getValue()) === tgl) st.deleteRow(r);
    }
    if (trx.length) {
      const data = trx.map(t => [tgl, t.tipe, t.noTransaksi||'', t.metode||'', t.keterangan||'', Number(t.nominal)||0, t.waktu||'']);
      st.getRange(st.getLastRow() + 1, 1, data.length, H_TRX.length).setValues(data);
    }
    return json_({ status: 'ok' });
  } catch (err) {
    return json_({ status: 'error', pesan: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  try {
    const aksi = (e.parameter || {}).aksi;
    const sh = getTab_(TAB_LAPORAN, H_LAPORAN);
    const vals = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues() : [];
    const lap = r => ({ tanggal: String(r[0]), saldoAwal: +r[1], totalPemasukan: +r[2], cash: +r[3], debit: +r[4], qris: +r[5],
      totalPengeluaran: +r[6], saldoKas: +r[7], totalSaldo: +r[8], setoran: +r[9], saldoAkhir: +r[10] });

    if (aksi === 'riwayat') {
      const daftar = vals.map(lap).sort((a, b) => b.tanggal.localeCompare(a.tanggal));
      return json_({ status: 'ok', daftar: daftar });
    }
    if (aksi === 'data') {
      const tgl = String(e.parameter.tanggal);
      const r = vals.map(lap).find(x => x.tanggal === tgl);
      if (!r) return json_({ status: 'ok', ada: false });
      const st = getTab_(TAB_TRX, H_TRX);
      const tv = st.getLastRow() > 1 ? st.getRange(2, 1, st.getLastRow() - 1, 7).getValues() : [];
      const transaksi = tv.filter(t => String(t[0]) === tgl).map(t => t[1] === 'masuk'
        ? { tipe: 'masuk', noTransaksi: String(t[2]), metode: String(t[3]), nominal: +t[5], waktu: String(t[6]) }
        : { tipe: 'keluar', keterangan: String(t[4]), nominal: +t[5], waktu: String(t[6]) });
      return json_({ status: 'ok', ada: true, saldoAwal: r.saldoAwal, setoran: r.setoran, saldoAkhir: r.saldoAkhir, transaksi: transaksi });
    }
    return json_({ status: 'ok', pesan: 'Buku Kas POS Caringin aktif' });
  } catch (err) {
    return json_({ status: 'error', pesan: String(err) });
  }
}
