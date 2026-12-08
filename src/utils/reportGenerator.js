import jsPDF from 'jspdf';
import 'jspdf-autotable';
import * as XLSX from 'xlsx';

/**
 * Export Tabel ke File Excel (.xlsx)
 */
export function exportToExcel(sheetName, fileName, dataArray) {
  const worksheet = XLSX.utils.json_to_sheet(dataArray);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, sheetName);
  XLSX.writeFile(workbook, `${fileName}_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

/**
 * Generate PDF Laporan Resmi & Mode Pemeriksaan BPK / Inspektorat
 */
export function generateAuditPackagePDF(state, filterTahun, filterPeriode) {
  const doc = new jsPDF('p', 'mm', 'a4');
  const pageWidth = doc.internal.pageSize.getWidth();

  // Kop Surat Resmi
  doc.setFillColor(15, 23, 42); // Navy
  doc.rect(0, 0, pageWidth, 32, 'F');
  doc.setTextColor(255, 255, 255);
  doc.setFontSize(13);
  doc.setFont('helvetica', 'bold');
  doc.text('PEMERINTAH PROVINSI BANTEN - DINAS PENDIDIKAN DAN KEBUDAYAAN', pageWidth / 2, 11, { align: 'center' });
  doc.setFontSize(15);
  doc.text('SMAN 7 KOTA TANGERANG SELATAN', pageWidth / 2, 18, { align: 'center' });
  doc.setFontSize(9);
  doc.setFont('helvetica', 'normal');
  doc.text(`PAKET LAPORAN PERTANGGUNGJAWABAN & PEMERIKSAAN DANA BOS | TA ${filterTahun} (${filterPeriode})`, pageWidth / 2, 26, { align: 'center' });

  doc.setTextColor(15, 23, 42);
  doc.setFontSize(11);
  doc.setFont('helvetica', 'bold');
  doc.text('1. RINGKASAN EKSEKUTIF REALISASI ANGGARAN', 14, 42);

  const totalPagu = state.anggaran.reduce((acc, a) => acc + Number(a.total_pagu || 0), 0);
  const totalRealisasi = state.transaksi
    .filter(t => t.status_transaksi === 'SAH')
    .reduce((acc, t) => acc + Number(t.total_bayar || 0), 0);
  const sisa = totalPagu - totalRealisasi;
  const persen = totalPagu > 0 ? ((totalRealisasi / totalPagu) * 100).toFixed(2) : '0.00';

  doc.autoTable({
    startY: 46,
    head: [['Indikator Anggaran', 'Nilai / Keterangan']],
    body: [
      ['Total Pagu Anggaran BOS', `Rp ${totalPagu.toLocaleString('id-ID')}`],
      ['Total Realisasi Sah', `Rp ${totalRealisasi.toLocaleString('id-ID')} (${persen}%)`],
      ['Sisa Anggaran', `Rp ${sisa.toLocaleString('id-ID')}`],
      ['Jumlah Kegiatan Terlaksana', `${state.kegiatan.length} Kegiatan`],
      ['Jumlah Pemeliharaan Sarpras', `${state.pemeliharaan.length} Pekerjaan`],
      ['Jumlah Transaksi Pembelanjaan Sah', `${state.transaksi.filter(t => t.status_transaksi === 'SAH').length} Transaksi`],
      ['Total Arsip Dokumen & Foto', `${state.dokumen.length} Dokumen, ${state.foto.length} Foto`]
    ],
    theme: 'grid',
    headStyles: { fillColor: [15, 23, 42] }
  });

  // Bagian 2: Rincian Transaksi Pembelanjaan
  doc.text('2. BUKU KAS UMUM / RINCIAN TRANSAKSI PEMBELANJAAN', 14, doc.lastAutoTable.finalY + 12);
  doc.autoTable({
    startY: doc.lastAutoTable.finalY + 16,
    head: [['No. Transaksi', 'Tanggal', 'Penyedia / Toko', 'Uraian', 'Nominal (Rp)', 'Status']],
    body: state.transaksi.map(t => [
      t.nomor_transaksi,
      t.tgl_transaksi,
      t.nama_toko,
      t.uraian_pembelian,
      Number(t.total_bayar).toLocaleString('id-ID'),
      `${t.status_transaksi} (${t.status_verifikasi})`
    ]),
    styles: { fontSize: 8 },
    headStyles: { fillColor: [15, 23, 42] }
  });

  // Bagian 3: Jejak Audit (Audit Trail)
  doc.addPage();
  doc.setFontSize(11);
  doc.text('3. LOG JEJAK AUDIT SISTEM (AUDIT TRAIL)', 14, 18);
  doc.autoTable({
    startY: 22,
    head: [['Waktu', 'Pengguna', 'Role', 'Aksi', 'Modul', 'Alasan / Keterangan']],
    body: state.audit.slice(0, 40).map(a => [
      a.timestamp, a.user_nama, a.user_role, a.aksi, a.modul, a.alasan
    ]),
    styles: { fontSize: 7.5 },
    headStyles: { fillColor: [180, 83, 9] } // Aksen emas gelap
  });

  doc.save(`LAPORAN_PEMERIKSAAN_BOS_SMAN7_${filterTahun}.pdf`);
}