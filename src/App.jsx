import React, { useState, useEffect, useMemo } from 'react';
import {
  LayoutDashboard, FileSpreadsheet, ClipboardList, Wrench, ShoppingCart,
  Camera, FolderArchive, ShieldCheck, FileCheck2, Users, LogOut, Search,
  Upload, CheckCircle2, AlertTriangle, Eye, Plus, RefreshCw, Download
} from 'lucide-react';
import * as XLSX from 'xlsx';
import { processAuditPhoto } from './utils/photoProcessor';
import { exportToExcel, generateAuditPackagePDF } from './utils/reportGenerator';

// GANTI DENGAN URL WEB APP GOOGLE APPS SCRIPT ANDA SETELAH DEPLOY
const GAS_API_URL = import.meta.env.VITE_GAS_API_URL || 'https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec';

// DATA SIMULASI KHUSUS MODE DEMO (TERPISAH DARI DATA PRODUKSI)
const DEMO_STATE = {
  anggaran: [
    { anggaran_id: 'ANG-DEMO-1', tahun_anggaran: '2026', sumber_dana: 'BOS Reguler', tahap: 'Tahap 1', komponen_id: 'Pengembangan Perpustakaan', rekening_id: '5.1.02.01.01.0012', uraian_kegiatan: 'Pengadaan Buku Teks Pelajaran Kurikulum Merdeka', volume: 250, satuan: 'Eksemplar', harga_satuan: 85000, total_pagu: 21250000 },
    { anggaran_id: 'ANG-DEMO-2', tahun_anggaran: '2026', sumber_dana: 'BOS Reguler', tahap: 'Tahap 1', komponen_id: 'Pemeliharaan Sarana & Prasarana', rekening_id: '5.1.02.03.03.0001', uraian_kegiatan: 'Pengecatan & Perbaikan Plafon Ruang Kelas XII', volume: 4, satuan: 'Ruang', harga_satuan: 4500000, total_pagu: 18000000 },
    { anggaran_id: 'ANG-DEMO-3', tahun_anggaran: '2026', sumber_dana: 'BOS Reguler', tahap: 'Tahap 1', komponen_id: 'Pembelajaran & Ekstrakurikuler', rekening_id: '5.1.02.01.01.0024', uraian_kegiatan: 'Pelaksanaan OSN Tingkat Kota Tangerang Selatan', volume: 1, satuan: 'Kegiatan', harga_satuan: 12500000, total_pagu: 12500000 }
  ],
  kegiatan: [
    { kegiatan_id: 'KEG-DEMO-1', nomor_kegiatan: 'KEG/BOS-SMAN7/2026/0001', nama_kegiatan: 'Pembinaan & Pengiriman Tim OSN SMAN 7 Tangsel', bidang_pj: 'Wakasek Kesiswaan', tgl_mulai: '2026-03-10', lokasi: 'SMAN 7 Tangsel', status_kegiatan: 'SELESAI', status_verifikasi: 'TERVERIFIKASI' }
  ],
  pemeliharaan: [
    { pemeliharaan_id: 'PML-DEMO-1', nomor_pekerjaan: 'PML/BOS-SMAN7/2026/0001', nama_aset: 'Gedung Kelas XII IPA 1-2', lokasi: 'Lantai 2 Sayap Timur', jenis_pemeliharaan: 'Perbaikan Plafon & Pengecatan', biaya: 8750000, penyedia_jasa: 'CV Karya Mandiri Tangsel', status_verifikasi: 'MENUNGGU_VERIFIKASI' }
  ],
  transaksi: [
    { transaksi_id: 'TRX-DEMO-1', nomor_transaksi: 'TRX/BOS-SMAN7/2026/00001', tgl_transaksi: '2026-03-12', anggaran_id: 'ANG-DEMO-1', nama_toko: 'PT Gramedia Mitra Edukasi', nomor_nota: 'INV-2026-881', uraian_pembelian: 'Pembelian 150 Eksemplar Buku Paket Matematika & Fisika', kategori: 'Belanja Barang Pakai Habis', total_bayar: 12750000, metode_bayar: 'Transfer Bank (Non-Tunai)', status_transaksi: 'SAH', status_verifikasi: 'TERVERIFIKASI' },
    { transaksi_id: 'TRX-DEMO-2', nomor_transaksi: 'TRX/BOS-SMAN7/2026/00002', tgl_transaksi: '2026-04-05', anggaran_id: 'ANG-DEMO-2', nama_toko: 'TB Sinar Jaya Serpong', nomor_nota: 'NT-4402', uraian_pembelian: 'Cat Tembok Dulux 5 Pail, Plafon Gypsum & Sekrup', kategori: 'Belanja Pemeliharaan', total_bayar: 8750000, metode_bayar: 'Transfer Bank (Non-Tunai)', status_transaksi: 'SAH', status_verifikasi: 'MENUNGGU_VERIFIKASI' }
  ],
  dokumen: [
    { dokumen_id: 'DOK-1', nomor_dokumen: 'INV-2026-881', kategori_dokumen: 'Invoice & Faktur Pajak', ref_id: 'TRX-DEMO-1', drive_url: '#', status_kelengkapan: 'LENGKAP' }
  ],
  foto: [
    {
      foto_id: 'FTO-1', ref_tipe: 'PEMELIHARAAN', ref_id: 'PML-DEMO-1', jenis_foto: 'SEBELUM',
      url_watermark: 'https://images.unsplash.com/photo-1580582932707-520aed937b7b?auto=format&fit=crop&w=600&q=80',
      waktu_ambil_perangkat: '2026-04-01T08:15:00Z', sumber_waktu_ambil: 'KAMERA_LANGSUNG_BROWSER',
      waktu_unggah_server: '2026-04-01 15:16:02', keterangan: 'Kondisi plafon lembab dan cat mengelupas'
    },
    {
      foto_id: 'FTO-2', ref_tipe: 'PEMELIHARAAN', ref_id: 'PML-DEMO-1', jenis_foto: 'SESUDAH',
      url_watermark: 'https://images.unsplash.com/photo-1562774053-701939374585?auto=format&fit=crop&w=600&q=80',
      waktu_ambil_perangkat: '2026-04-08T14:20:00Z', sumber_waktu_ambil: 'KAMERA_LANGSUNG_BROWSER',
      waktu_unggah_server: '2026-04-08 21:22:10', keterangan: 'Plafon telah diganti baru dan dicat rapi'
    }
  ],
  audit: [
    { audit_id: 'AUD-1', timestamp: '2026-04-05 10:12:44', user_nama: 'Dra. Hj. Siti Aminah, M.Pd', user_role: 'BENDAHARA_BOS', aksi: 'CREATE', modul: 'TRANSAKSI', record_id: 'TRX-DEMO-2', alasan: 'Input pembayaran material pemeliharaan kelas' }
  ]
};

export default function App() {
  const [user, setUser] = useState(null);
  const [isDemoMode, setIsDemoMode] = useState(false);
  const [activeTab, setActiveTab] = useState('dashboard');
  const [loading, setLoading] = useState(false);
  const [toast, setToast] = useState(null);
  const [globalSearch, setGlobalSearch] = useState('');
  const [filterTahun, setFilterTahun] = useState('2026');
  const [filterKomponen, setFilterKomponen] = useState('SEMUA');

  // State Data Utama
  const [dbState, setDbState] = useState({
    anggaran: [], kegiatan: [], pemeliharaan: [], transaksi: [], dokumen: [], foto: [], audit: []
  });

  // State Form Login
  const [loginForm, setLoginForm] = useState({ username: '', password: '' });

  const showToast = (type, message) => {
    setToast({ type, message });
    setTimeout(() => setToast(null), 4500);
  };

  // Fetch Data dari Google Apps Script
  const fetchProductionData = async () => {
    if (isDemoMode) {
      setDbState(DEMO_STATE);
      return;
    }
    setLoading(true);
    try {
      const res = await fetch(`${GAS_API_URL}?action=getAllData&tahun=${filterTahun}`);
      const json = await res.json();
      if (json.status === 'success') {
        setDbState(json.data);
      } else {
        showToast('error', json.message);
      }
    } catch (err) {
      showToast('error', 'Gagal terhubung ke server GAS. Periksa URL Web App.');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (user) fetchProductionData();
  }, [user, filterTahun, isDemoMode]);

  // Handler POST ke Google Apps Script dengan Idempotency Key
  const postToGAS = async (action, payload) => {
    if (isDemoMode) {
      showToast('success', `[MODE DEMO] Aksi ${action} disimulasikan berhasil!`);
      return { status: 'success' };
    }
    setLoading(true);
    try {
      const res = await fetch(GAS_API_URL, {
        method: 'POST',
        body: JSON.stringify({
          action,
          client_request_id: `REQ-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
          user,
          payload
        })
      });
      const json = await res.json();
      if (json.status === 'success') {
        showToast('success', json.message);
        await fetchProductionData();
      } else {
        showToast('error', json.message);
      }
      return json;
    } catch (err) {
      showToast('error', 'Kesalahan jaringan: ' + err.message);
      return { status: 'error' };
    } finally {
      setLoading(false);
    }
  };

  // Login Handler
  const handleLoginSubmit = async (e) => {
    e.preventDefault();
    setLoading(true);
    try {
      const res = await fetch(GAS_API_URL, {
        method: 'POST',
        body: JSON.stringify({ action: 'login', payload: loginForm })
      });
      const json = await res.json();
      if (json.status === 'success') {
        setIsDemoMode(false);
        setUser(json.data);
        showToast('success', `Selamat datang, ${json.data.nama_lengkap}`);
      } else {
        showToast('error', json.message);
      }
    } catch (err) {
      showToast('error', 'Gagal login ke server GAS. Gunakan Mode Demo jika belum deploy GAS.');
    } finally {
      setLoading(false);
    }
  };

  const enterDemoMode = (selectedRole = 'BENDAHARA_BOS') => {
    setIsDemoMode(true);
    setUser({
      user_id: 'USR-DEMO',
      username: 'demo_user',
      nama_lengkap: 'Simulasi Pengguna SMAN 7 Tangsel',
      jabatan: selectedRole,
      role: selectedRole
    });
    setDbState(DEMO_STATE);
    showToast('success', 'Anda masuk ke MODE DEMO (Data simulasi terpisah dari produksi)');
  };

  // Perhitungan KPI Dashboard
  const kpi = useMemo(() => {
    const filteredAnggaran = filterKomponen === 'SEMUA'
      ? dbState.anggaran
      : dbState.anggaran.filter(a => a.komponen_id === filterKomponen);

    const totalPagu = filteredAnggaran.reduce((sum, a) => sum + Number(a.total_pagu || 0), 0);
    const validTrx = dbState.transaksi.filter(t => t.status_transaksi === 'SAH');
    const totalRealisasi = validTrx.reduce((sum, t) => sum + Number(t.total_bayar || 0), 0);
    const sisaAnggaran = totalPagu - totalRealisasi;
    const persenRealisasi = totalPagu > 0 ? ((totalRealisasi / totalPagu) * 100).toFixed(1) : 0;

    return {
      totalPagu,
      totalRealisasi,
      sisaAnggaran,
      persenRealisasi,
      kegiatanSelesai: dbState.kegiatan.filter(k => k.status_kegiatan === 'SELESAI').length,
      kegiatanBerjalan: dbState.kegiatan.filter(k => k.status_kegiatan !== 'SELESAI').length,
      totalTransaksi: validTrx.length,
      totalPemeliharaan: dbState.pemeliharaan.length,
      dokumenLengkap: dbState.dokumen.filter(d => d.status_kelengkapan === 'LENGKAP').length,
      belumVerifikasi: validTrx.filter(t => t.status_verifikasi !== 'TERVERIFIKASI').length
    };
  }, [dbState, filterKomponen]);

  // ============================================================================
  // TAMPILAN HALAMAN LOGIN
  // ============================================================================
  if (!user) {
    return (
      <div className="min-h-screen bg-slate-900 flex items-center justify-center p-4">
        <div className="max-w-md w-full bg-white rounded-2xl shadow-2xl overflow-hidden border border-slate-200">
          <div className="bg-slate-900 p-6 text-center border-b-4 border-amber-500">
            <div className="w-14 h-14 bg-amber-500/20 text-amber-400 rounded-xl flex items-center justify-center mx-auto mb-3 font-bold text-xl border border-amber-500/40">
              BOS
            </div>
            <h1 className="text-xl font-bold text-white tracking-wide">SIP-BOS SMAN 7</h1>
            <p className="text-xs text-slate-300 mt-1">
              Sistem Informasi Pengelolaan & Pelaporan Dana BOS<br />
              SMAN 7 Kota Tangerang Selatan
            </p>
          </div>

          <form onSubmit={handleLoginSubmit} className="p-6 space-y-4">
            {toast && (
              <div className={`p-3 rounded-lg text-xs font-medium ${toast.type === 'error' ? 'bg-red-50 text-red-700 border border-red-200' : 'bg-emerald-50 text-emerald-700'}`}>
                {toast.message}
              </div>
            )}
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">Username Akun</label>
              <input
                type="text"
                required
                value={loginForm.username}
                onChange={e => setLoginForm({ ...loginForm, username: e.target.value })}
                className="w-full px-3.5 py-2.5 rounded-lg border border-slate-300 text-sm focus:ring-2 focus:ring-slate-900 outline-none"
                placeholder="Masukkan username"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">Kata Sandi</label>
              <input
                type="password"
                required
                value={loginForm.password}
                onChange={e => setLoginForm({ ...loginForm, password: e.target.value })}
                className="w-full px-3.5 py-2.5 rounded-lg border border-slate-300 text-sm focus:ring-2 focus:ring-slate-900 outline-none"
                placeholder="••••••••"
              />
            </div>
            <button
              type="submit"
              disabled={loading}
              className="w-full py-2.5 bg-slate-900 hover:bg-slate-800 text-white font-semibold rounded-lg text-sm transition cursor-pointer"
            >
              {loading ? 'Memverifikasi...' : 'Masuk ke Sistem Produksi'}
            </button>

            <div className="pt-4 border-t border-slate-100">
              <p className="text-[11px] text-center text-slate-500 mb-2">
                Atau uji coba antarmuka tanpa mengubah database produksi:
              </p>
              <button
                type="button"
                onClick={() => enterDemoMode('SUPER_ADMIN')}
                className="w-full py-2 bg-amber-50 hover:bg-amber-100 text-amber-800 border border-amber-300 font-semibold rounded-lg text-xs transition cursor-pointer"
              >
                Buka Mode Demo / Simulasi Audit
              </button>
            </div>
          </form>
        </div>
      </div>
    );
  }

  // ============================================================================
  // MENU NAVIGASI SIDEBAR BERDASARKAN HAK AKSES
  // ============================================================================
  const navItems = [
    { id: 'dashboard', label: 'Dashboard Utama', icon: LayoutDashboard },
    { id: 'anggaran', label: 'Perencanaan (RKAS)', icon: FileSpreadsheet },
    { id: 'kegiatan', label: 'Laporan Kegiatan', icon: ClipboardList },
    { id: 'pemeliharaan', label: 'Pemeliharaan Sarpras', icon: Wrench },
    { id: 'transaksi', label: 'Pembelanjaan & Nota', icon: ShoppingCart },
    { id: 'dokumentasi', label: 'Galeri Foto & Timestamp', icon: Camera },
    { id: 'arsip', label: 'Arsip Digital & Audit Trail', icon: FolderArchive },
    { id: 'pemeriksaan', label: 'Mode Pemeriksaan BPK', icon: ShieldCheck }
  ];

  return (
    <div className="min-h-screen bg-slate-100 flex flex-col md:flex-row font-sans text-slate-800">
      {/* SIDEBAR */}
      <aside className="w-full md:w-64 bg-slate-900 text-slate-200 flex flex-col shrink-0">
        <div className="p-5 border-b border-slate-800">
          <div className="flex items-center gap-2.5">
            <div className="w-9 h-9 rounded-lg bg-amber-500 text-slate-950 font-black flex items-center justify-center text-sm">
              S7
            </div>
            <div>
              <div className="font-bold text-white text-sm leading-tight">SIP-BOS SMAN 7</div>
              <div className="text-[11px] text-amber-400">Kota Tangerang Selatan</div>
            </div>
          </div>
          {isDemoMode && (
            <div className="mt-3 px-2.5 py-1 bg-amber-500/20 border border-amber-500/50 rounded text-[11px] text-amber-300 font-semibold text-center">
              MODE DEMO AKTIF
            </div>
          )}
        </div>

        <nav className="flex-1 p-3 space-y-1 overflow-y-auto">
          {navItems.map(item => {
            const Icon = item.icon;
            const active = activeTab === item.id;
            return (
              <button
                key={item.id}
                onClick={() => setActiveTab(item.id)}
                className={`w-full flex items-center gap-3 px-3.5 py-2.5 rounded-lg text-xs font-medium transition cursor-pointer ${
                  active
                    ? 'bg-amber-500 text-slate-950 font-bold shadow-sm'
                    : 'text-slate-300 hover:bg-slate-800 hover:text-white'
                }`}
              >
                <Icon className="w-4 h-4 shrink-0" />
                <span>{item.label}</span>
              </button>
            );
          })}
        </nav>

        <div className="p-4 border-t border-slate-800 bg-slate-950/40">
          <div className="text-xs font-semibold text-white truncate">{user.nama_lengkap}</div>
          <div className="text-[11px] text-amber-400 mb-3">{user.role}</div>
          <button
            onClick={() => { setUser(null); setIsDemoMode(false); }}
            className="w-full flex items-center justify-center gap-2 py-2 bg-slate-800 hover:bg-red-900/60 text-slate-200 rounded-lg text-xs transition cursor-pointer"
          >
            <LogOut className="w-3.5 h-3.5" /> Keluar Sistem
          </button>
        </div>
      </aside>

      {/* KONTEN UTAMA */}
      <main className="flex-1 flex flex-col min-w-0">
        {/* TOPBAR */}
        <header className="bg-white border-b border-slate-200 px-6 py-3.5 flex flex-wrap items-center justify-between gap-4">
          <div className="relative w-full sm:w-80">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
            <input
              type="text"
              value={globalSearch}
              onChange={e => setGlobalSearch(e.target.value)}
              placeholder="Cari nomor transaksi, kegiatan, rekening..."
              className="w-full pl-9 pr-3 py-1.5 bg-slate-50 border border-slate-300 rounded-lg text-xs focus:bg-white focus:border-slate-900 outline-none"
            />
          </div>

          <div className="flex items-center gap-2.5">
            <select
              value={filterTahun}
              onChange={e => setFilterTahun(e.target.value)}
              className="px-3 py-1.5 bg-slate-50 border border-slate-300 rounded-lg text-xs font-semibold"
            >
              <option value="2025">TA 2025</option>
              <option value="2026">TA 2026</option>
              <option value="2027">TA 2027</option>
            </select>
            <button
              onClick={fetchProductionData}
              className="p-2 bg-slate-100 hover:bg-slate-200 rounded-lg text-slate-700 cursor-pointer"
              title="Sinkronkan Data Google Sheets"
            >
              <RefreshCw className={`w-4 h-4 ${loading ? 'animate-spin' : ''}`} />
            </button>
          </div>
        </header>

        {toast && (
          <div className={`mx-6 mt-4 p-3 rounded-lg text-xs font-semibold flex items-center justify-between ${
            toast.type === 'error' ? 'bg-red-100 text-red-800 border border-red-300' : 'bg-emerald-100 text-emerald-800 border border-emerald-300'
          }`}>
            <span>{toast.message}</span>
          </div>
        )}

        {/* AREA RENDER MODUL */}
        <div className="p-6 space-y-6 overflow-y-auto">
          {activeTab === 'dashboard' && (
            <DashboardView kpi={kpi} dbState={dbState} filterKomponen={filterKomponen} setFilterKomponen={setFilterKomponen} />
          )}
          {activeTab === 'anggaran' && (
            <AnggaranView dbState={dbState} postToGAS={postToGAS} filterTahun={filterTahun} />
          )}
          {activeTab === 'kegiatan' && (
            <KegiatanView dbState={dbState} postToGAS={postToGAS} />
          )}
          {activeTab === 'pemeliharaan' && (
            <PemeliharaanView dbState={dbState} postToGAS={postToGAS} user={user} />
          )}
          {activeTab === 'transaksi' && (
            <TransaksiView dbState={dbState} postToGAS={postToGAS} user={user} />
          )}
          {activeTab === 'dokumentasi' && (
            <DokumentasiFotoView dbState={dbState} postToGAS={postToGAS} user={user} />
          )}
          {activeTab === 'arsip' && (
            <ArsipAuditView dbState={dbState} globalSearch={globalSearch} />
          )}
          {activeTab === 'pemeriksaan' && (
            <ModePemeriksaanBPK dbState={dbState} filterTahun={filterTahun} />
          )}
        </div>
      </main>
    </div>
  );
}

/* ============================================================================
 * SUB-KOMPONEN MODUL (DASHBOARD, ANGGARAN, PEMELIHARAAN, TRANSAKSI, AUDIT)
 * ============================================================================ */

function DashboardView({ kpi, dbState, filterKomponen, setFilterKomponen }) {
  const komponenList = ['SEMUA', ...new Set(dbState.anggaran.map(a => a.komponen_id))];

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="text-lg font-bold text-slate-900">Dashboard Eksekutif Realisasi Dana BOS</h2>
          <p className="text-xs text-slate-500">SMAN 7 Kota Tangerang Selatan • Monitoring Real-Time</p>
        </div>
        <select
          value={filterKomponen}
          onChange={e => setFilterKomponen(e.target.value)}
          className="px-3 py-2 bg-white border border-slate-300 rounded-lg text-xs font-medium"
        >
          {komponenList.map(k => <option key={k} value={k}>{k === 'SEMUA' ? 'Semua Komponen BOS' : k}</option>)}
        </select>
      </div>

      {/* KARTU KPI UTAMA */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <KpiCard title="Total Pagu Anggaran" value={`Rp ${kpi.totalPagu.toLocaleString('id-ID')}`} accent="border-slate-900" />
        <KpiCard title="Realisasi Anggaran" value={`Rp ${kpi.totalRealisasi.toLocaleString('id-ID')}`} sub={`${kpi.persenRealisasi}% terserap`} accent="border-emerald-600" />
        <KpiCard title="Sisa Anggaran" value={`Rp ${kpi.sisaAnggaran.toLocaleString('id-ID')}`} accent="border-amber-500" />
        <KpiCard title="Menunggu Verifikasi" value={`${kpi.belumVerifikasi} Berkas`} sub={`${kpi.dokumenLengkap} dokumen lengkap`} accent="border-blue-600" />
      </div>

      <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
        <MiniStat label="Kegiatan Selesai" val={kpi.kegiatanSelesai} />
        <MiniStat label="Kegiatan Berjalan" val={kpi.kegiatanBerjalan} />
        <MiniStat label="Transaksi Sah" val={kpi.totalTransaksi} />
        <MiniStat label="Pemeliharaan Sarpras" val={kpi.totalPemeliharaan} />
      </div>

      {/* GRAFIK BATANG PERBANDINGAN PAGU VS REALISASI PER KOMPONEN */}
      <div className="bg-white p-5 rounded-xl border border-slate-200 shadow-sm">
        <h3 className="text-sm font-bold text-slate-900 mb-4">Serapan Anggaran per Item RKAS</h3>
        <div className="space-y-4">
          {dbState.anggaran.map(item => {
            const real = dbState.transaksi
              .filter(t => t.anggaran_id === item.anggaran_id && t.status_transaksi === 'SAH')
              .reduce((s, t) => s + Number(t.total_bayar || 0), 0);
            const pct = item.total_pagu > 0 ? Math.min(100, Math.round((real / item.total_pagu) * 100)) : 0;
            return (
              <div key={item.anggaran_id} className="space-y-1">
                <div className="flex justify-between text-xs">
                  <span className="font-semibold text-slate-800">{item.uraian_kegiatan} <span className="text-slate-400">({item.rekening_id})</span></span>
                  <span className="font-bold text-slate-700">Rp {real.toLocaleString('id-ID')} / Rp {Number(item.total_pagu).toLocaleString('id-ID')} ({pct}%)</span>
                </div>
                <div className="w-full h-2.5 bg-slate-100 rounded-full overflow-hidden">
                  <div className="h-full bg-slate-900 rounded-full transition-all" style={{ width: `${pct}%` }} />
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}

function AnggaranView({ dbState, postToGAS, filterTahun }) {
  const [form, setForm] = useState({
    tahun_anggaran: filterTahun, sumber_dana: 'BOS Reguler', tahap: 'Tahap 1',
    komponen_id: 'Pengembangan Perpustakaan', rekening_id: '5.1.02.01.01.0012',
    uraian_kegiatan: '', volume: 1, satuan: 'Paket', harga_satuan: 0
  });

  const handleExcelImport = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async (evt) => {
      const wb = XLSX.read(evt.target.result, { type: 'binary' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws);
      await postToGAS('importAnggaranBatch', { items: rows });
    };
    reader.readAsBinaryString(file);
  };

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <h2 className="text-lg font-bold text-slate-900">Perencanaan & Penganggaran (RKAS ARKAS)</h2>
        <div className="flex gap-2">
          <label className="px-3.5 py-2 bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg text-xs font-semibold flex items-center gap-2 cursor-pointer">
            <Upload className="w-3.5 h-3.5" /> Impor RKAS dari Excel
            <input type="file" accept=".xlsx,.xls" onChange={handleExcelImport} className="hidden" />
          </label>
          <button
            onClick={() => exportToExcel('RKAS_BOS', `RKAS_SMAN7_${filterTahun}`, dbState.anggaran)}
            className="px-3.5 py-2 bg-slate-900 text-white rounded-lg text-xs font-semibold flex items-center gap-2 cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" /> Ekspor Excel
          </button>
        </div>
      </div>

      {/* FORM INPUT ANGGARAN */}
      <form
        onSubmit={(e) => { e.preventDefault(); postToGAS('saveAnggaran', form); }}
        className="bg-white p-5 rounded-xl border border-slate-200 grid grid-cols-1 md:grid-cols-3 gap-4"
      >
        <input className="border p-2 rounded text-xs" placeholder="Komponen BOS (sesuai Juknis)" value={form.komponen_id} onChange={e => setForm({ ...form, komponen_id: e.target.value })} required />
        <input className="border p-2 rounded text-xs" placeholder="Kode Rekening ARKAS (mis. 5.1.02.01.01.0012)" value={form.rekening_id} onChange={e => setForm({ ...form, rekening_id: e.target.value })} required />
        <input className="border p-2 rounded text-xs" placeholder="Uraian Kegiatan Anggaran" value={form.uraian_kegiatan} onChange={e => setForm({ ...form, uraian_kegiatan: e.target.value })} required />
        <input type="number" className="border p-2 rounded text-xs" placeholder="Volume" value={form.volume} onChange={e => setForm({ ...form, volume: e.target.value })} required />
        <input className="border p-2 rounded text-xs" placeholder="Satuan (Unit/Paket/Org)" value={form.satuan} onChange={e => setForm({ ...form, satuan: e.target.value })} required />
        <input type="number" className="border p-2 rounded text-xs" placeholder="Harga Satuan (Rp)" value={form.harga_satuan} onChange={e => setForm({ ...form, harga_satuan: e.target.value })} required />
        <button type="submit" className="md:col-span-3 py-2 bg-slate-900 text-white rounded-lg text-xs font-bold cursor-pointer">
          + Simpan Item Perencanaan Anggaran
        </button>
      </form>

      {/* TABEL ANGGARAN */}
      <div className="bg-white rounded-xl border border-slate-200 overflow-x-auto">
        <table className="w-full text-left text-xs">
          <thead className="bg-slate-900 text-white">
            <tr>
              <th className="p-3">Komponen</th>
              <th className="p-3">Kode Rekening</th>
              <th className="p-3">Uraian Kegiatan</th>
              <th className="p-3">Vol</th>
              <th className="p-3">Harga Satuan</th>
              <th className="p-3">Total Pagu</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            {dbState.anggaran.map(a => (
              <tr key={a.anggaran_id} className="hover:bg-slate-50">
                <td className="p-3 font-medium">{a.komponen_id}</td>
                <td className="p-3 font-mono text-slate-600">{a.rekening_id}</td>
                <td className="p-3">{a.uraian_kegiatan}</td>
                <td className="p-3">{a.volume} {a.satuan}</td>
                <td className="p-3">Rp {Number(a.harga_satuan).toLocaleString('id-ID')}</td>
                <td className="p-3 font-bold text-slate-900">Rp {Number(a.total_pagu).toLocaleString('id-ID')}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function PemeliharaanView({ dbState, postToGAS, user }) {
  const [form, setForm] = useState({
    anggaran_id: '', nama_aset: '', lokasi: '', jenis_pemeliharaan: 'Perbaikan Ringan',
    kondisi_awal: '', uraian_kerusakan: '', tgl_mulai: '', tgl_selesai: '',
    penyedia_jasa: '', volume_kerja: '', rincian_material: '', biaya: 0, hasil_kerja: ''
  });

  // Ambil pasangan foto Sebelum & Sesudah untuk perbandingan berdampingan
  const fotoSebelum = dbState.foto.filter(f => f.ref_tipe === 'PEMELIHARAAN' && f.jenis_foto === 'SEBELUM');
  const fotoSesudah = dbState.foto.filter(f => f.ref_tipe === 'PEMELIHARAAN' && f.jenis_foto === 'SESUDAH');

  return (
    <div className="space-y-6">
      <h2 className="text-lg font-bold text-slate-900">Modul Pemeliharaan Sarana & Prasarana</h2>

      {/* KOMPARASI FOTO SEBELUM & SESUDAH BERDAMPINGAN */}
      <div className="bg-white p-5 rounded-xl border border-slate-200">
        <h3 className="text-sm font-bold text-slate-900 mb-3">Perbandingan Visual Sebelum & Sesudah Pemeliharaan</h3>
        <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
          <div className="border rounded-lg p-3 bg-slate-50">
            <span className="inline-block px-2 py-0.5 bg-red-100 text-red-800 text-[11px] font-bold rounded mb-2">KONDISI SEBELUM (0%)</span>
            {fotoSebelum[0] ? (
              <div>
                <img src={fotoSebelum[0].url_watermark} alt="Sebelum" className="w-full h-56 object-cover rounded-lg border" />
                <p className="text-xs mt-2 font-medium">{fotoSebelum[0].keterangan}</p>
                <p className="text-[11px] text-slate-500">Waktu Perangkat: {fotoSebelum[0].waktu_ambil_perangkat}</p>
              </div>
            ) : <p className="text-xs text-slate-400">Belum ada foto sebelum pekerjaan.</p>}
          </div>

          <div className="border rounded-lg p-3 bg-slate-50">
            <span className="inline-block px-2 py-0.5 bg-emerald-100 text-emerald-800 text-[11px] font-bold rounded mb-2">KONDISI SESUDAH (100%)</span>
            {fotoSesudah[0] ? (
              <div>
                <img src={fotoSesudah[0].url_watermark} alt="Sesudah" className="w-full h-56 object-cover rounded-lg border" />
                <p className="text-xs mt-2 font-medium">{fotoSesudah[0].keterangan}</p>
                <p className="text-[11px] text-slate-500">Waktu Perangkat: {fotoSesudah[0].waktu_ambil_perangkat}</p>
              </div>
            ) : <p className="text-xs text-slate-400">Belum ada foto sesudah pekerjaan.</p>}
          </div>
        </div>
      </div>

      {/* FORM INPUT PEMELIHARAAN */}
      <form
        onSubmit={(e) => { e.preventDefault(); postToGAS('savePemeliharaan', form); }}
        className="bg-white p-5 rounded-xl border border-slate-200 grid grid-cols-1 md:grid-cols-2 gap-4"
      >
        <select className="border p-2 rounded text-xs" value={form.anggaran_id} onChange={e => setForm({ ...form, anggaran_id: e.target.value })} required>
          <option value="">-- Pilih Pos Anggaran Pemeliharaan --</option>
          {dbState.anggaran.map(a => <option key={a.anggaran_id} value={a.anggaran_id}>{a.uraian_kegiatan}</option>)}
        </select>
        <input className="border p-2 rounded text-xs" placeholder="Nama Aset / Ruang / Fasilitas" value={form.nama_aset} onChange={e => setForm({ ...form, nama_aset: e.target.value })} required />
        <input className="border p-2 rounded text-xs" placeholder="Lokasi Pekerjaan" value={form.lokasi} onChange={e => setForm({ ...form, lokasi: e.target.value })} required />
        <input className="border p-2 rounded text-xs" placeholder="Nama Penyedia Jasa / Tukang" value={form.penyedia_jasa} onChange={e => setForm({ ...form, penyedia_jasa: e.target.value })} required />
        <textarea className="border p-2 rounded text-xs md:col-span-2" placeholder="Uraian Kerusakan & Rincian Kebutuhan Material" value={form.uraian_kerusakan} onChange={e => setForm({ ...form, uraian_kerusakan: e.target.value })} required />
        <input type="number" className="border p-2 rounded text-xs" placeholder="Biaya Pekerjaan (Rp)" value={form.biaya} onChange={e => setForm({ ...form, biaya: e.target.value })} required />
        <button type="submit" className="py-2 bg-slate-900 text-white rounded-lg text-xs font-bold cursor-pointer">
          Simpan Laporan Pemeliharaan
        </button>
      </form>
    </div>
  );
}

function KegiatanView({ dbState, postToGAS }) {
  const [form, setForm] = useState({
    anggaran_id: '', nama_kegiatan: '', bidang_pj: '', latar_belakang: '', tujuan: '',
    tgl_mulai: '', tgl_selesai: '', lokasi: 'SMAN 7 Kota Tangerang Selatan',
    uraian_pelaksanaan: '', peserta: '', hasil: '', kendala_evaluasi: '', kesimpulan: ''
  });

  return (
    <div className="space-y-6">
      <h2 className="text-lg font-bold text-slate-900">Modul Laporan Pelaksanaan Kegiatan</h2>
      <form
        onSubmit={(e) => { e.preventDefault(); postToGAS('saveKegiatan', form); }}
        className="bg-white p-5 rounded-xl border border-slate-200 grid grid-cols-1 md:grid-cols-2 gap-4"
      >
        <select className="border p-2 rounded text-xs" value={form.anggaran_id} onChange={e => setForm({ ...form, anggaran_id: e.target.value })} required>
          <option value="">-- Pilih Pos Anggaran RKAS --</option>
          {dbState.anggaran.map(a => <option key={a.anggaran_id} value={a.anggaran_id}>{a.uraian_kegiatan}</option>)}
        </select>
        <input className="border p-2 rounded text-xs" placeholder="Nama Kegiatan" value={form.nama_kegiatan} onChange={e => setForm({ ...form, nama_kegiatan: e.target.value })} required />
        <input className="border p-2 rounded text-xs" placeholder="Bidang / Unit Penanggung Jawab" value={form.bidang_pj} onChange={e => setForm({ ...form, bidang_pj: e.target.value })} required />
        <input type="date" className="border p-2 rounded text-xs" value={form.tgl_mulai} onChange={e => setForm({ ...form, tgl_mulai: e.target.value })} required />
        <textarea className="border p-2 rounded text-xs md:col-span-2" placeholder="Latar Belakang & Tujuan Kegiatan" value={form.latar_belakang} onChange={e => setForm({ ...form, latar_belakang: e.target.value })} required />
        <textarea className="border p-2 rounded text-xs md:col-span-2" placeholder="Uraian Pelaksanaan, Peserta & Hasil Kegiatan" value={form.uraian_pelaksanaan} onChange={e => setForm({ ...form, uraian_pelaksanaan: e.target.value })} required />
        <button type="submit" className="md:col-span-2 py-2.5 bg-slate-900 text-white rounded-lg text-xs font-bold cursor-pointer">
          Simpan Laporan Kegiatan
        </button>
      </form>
    </div>
  );
}

function TransaksiView({ dbState, postToGAS, user }) {
  const [form, setForm] = useState({
    tgl_transaksi: '', anggaran_id: '', nama_toko: '', nomor_nota: '',
    uraian_pembelian: '', kategori: 'Belanja Barang Pakai Habis', total_bayar: 0,
    metode_bayar: 'Transfer Bank (Non-Tunai)', keterangan: ''
  });

  const handleVerifikasi = (transaksiId, keputusan) => {
    postToGAS('verifikasiData', {
      ref_tipe: 'TRANSAKSI',
      ref_id: transaksiId,
      status_keputusan: keputusan,
      catatan_revisi: keputusan === 'TERVERIFIKASI' ? 'Dokumen & nota valid' : 'Mohon lengkapi bukti pajak'
    });
  };

  return (
    <div className="space-y-6">
      <h2 className="text-lg font-bold text-slate-900">Pencatatan Pembelanjaan & Transaksi BOS</h2>

      <form
        onSubmit={(e) => { e.preventDefault(); postToGAS('saveTransaksi', form); }}
        className="bg-white p-5 rounded-xl border border-slate-200 grid grid-cols-1 md:grid-cols-3 gap-4"
      >
        <input type="date" className="border p-2 rounded text-xs" value={form.tgl_transaksi} onChange={e => setForm({ ...form, tgl_transaksi: e.target.value })} required />
        <select className="border p-2 rounded text-xs" value={form.anggaran_id} onChange={e => setForm({ ...form, anggaran_id: e.target.value })} required>
          <option value="">-- Pilih Anggaran Terkait --</option>
          {dbState.anggaran.map(a => <option key={a.anggaran_id} value={a.anggaran_id}>{a.uraian_kegiatan}</option>)}
        </select>
        <input className="border p-2 rounded text-xs" placeholder="Nama Toko / Penyedia" value={form.nama_toko} onChange={e => setForm({ ...form, nama_toko: e.target.value })} required />
        <input className="border p-2 rounded text-xs" placeholder="Nomor Nota / Kuitansi / Faktur" value={form.nomor_nota} onChange={e => setForm({ ...form, nomor_nota: e.target.value })} required />
        <input className="border p-2 rounded text-xs" placeholder="Uraian Pembelian" value={form.uraian_pembelian} onChange={e => setForm({ ...form, uraian_pembelian: e.target.value })} required />
        <input type="number" className="border p-2 rounded text-xs" placeholder="Jumlah Pembayaran (Rp)" value={form.total_bayar} onChange={e => setForm({ ...form, total_bayar: e.target.value })} required />
        <button type="submit" className="md:col-span-3 py-2.5 bg-slate-900 text-white rounded-lg text-xs font-bold cursor-pointer">
          Catat Transaksi Pembelanjaan
        </button>
      </form>

      <div className="bg-white rounded-xl border border-slate-200 overflow-x-auto">
        <table className="w-full text-left text-xs">
          <thead className="bg-slate-900 text-white">
            <tr>
              <th className="p-3">No. Transaksi</th>
              <th className="p-3">Tanggal</th>
              <th className="p-3">Penyedia</th>
              <th className="p-3">Uraian</th>
              <th className="p-3">Nominal</th>
              <th className="p-3">Status</th>
              <th className="p-3">Aksi Verifikasi</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            {dbState.transaksi.map(t => (
              <tr key={t.transaksi_id}>
                <td className="p-3 font-mono font-semibold">{t.nomor_transaksi}</td>
                <td className="p-3">{t.tgl_transaksi}</td>
                <td className="p-3">{t.nama_toko}</td>
                <td className="p-3">{t.uraian_pembelian}</td>
                <td className="p-3 font-bold">Rp {Number(t.total_bayar).toLocaleString('id-ID')}</td>
                <td className="p-3">
                  <span className={`px-2 py-0.5 rounded text-[11px] font-bold ${
                    t.status_verifikasi === 'TERVERIFIKASI' ? 'bg-emerald-100 text-emerald-800' : 'bg-amber-100 text-amber-800'
                  }`}>
                    {t.status_verifikasi}
                  </span>
                </td>
                <td className="p-3">
                  {['SUPER_ADMIN', 'KEPALA_SEKOLAH', 'BENDAHARA_BOS'].includes(user.role) && t.status_verifikasi !== 'TERVERIFIKASI' && (
                    <button
                      onClick={() => handleVerifikasi(t.transaksi_id, 'TERVERIFIKASI')}
                      className="px-2.5 py-1 bg-emerald-700 text-white rounded text-[11px] font-semibold cursor-pointer"
                    >
                      Sahkan
                    </button>
                  )}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function DokumentasiFotoView({ dbState, postToGAS, user }) {
  const [meta, setMeta] = useState({
    refTipe: 'KEGIATAN', refId: '', jenisFoto: 'SELAMA', lokasi: 'SMAN 7 Tangsel', keterangan: ''
  });
  const [preview, setPreview] = useState(null);
  const [processedPhoto, setProcessedPhoto] = useState(null);

  const handleFileChange = async (e, isLiveCamera) => {
    const file = e.target.files[0];
    if (!file) return;
    const result = await processAuditPhoto(file, {
      isLiveCamera,
      nomorRef: meta.refId || 'REF-BARU',
      jenisFoto: meta.jenisFoto,
      lokasi: meta.lokasi,
      namaPengunggah: user.nama_lengkap,
      rolePengunggah: user.role
    });
    setProcessedPhoto(result);
    setPreview(result.previewWatermark);
  };

  const handleUploadSubmit = async (e) => {
    e.preventDefault();
    if (!processedPhoto) return;
    await postToGAS('uploadFotoDokumentasi', {
      ...processedPhoto,
      refTipe: meta.refTipe,
      refId: meta.refId,
      jenisFoto: meta.jenisFoto,
      lokasiTeks: meta.lokasi,
      keterangan: meta.keterangan
    });
    setPreview(null);
    setProcessedPhoto(null);
  };

  return (
    <div className="space-y-6">
      <h2 className="text-lg font-bold text-slate-900">Dokumentasi Foto Ber-Watermark & Dual Timestamp</h2>

      <form onSubmit={handleUploadSubmit} className="bg-white p-5 rounded-xl border border-slate-200 space-y-4">
        <div className="grid grid-cols-1 md:grid-cols-4 gap-3">
          <select className="border p-2 rounded text-xs" value={meta.refTipe} onChange={e => setMeta({ ...meta, refTipe: e.target.value })}>
            <option value="KEGIATAN">Kegiatan Sekolah</option>
            <option value="PEMELIHARAAN">Pemeliharaan Sarpras</option>
            <option value="TRANSAKSI">Bukti Barang Transaksi</option>
          </select>
          <input className="border p-2 rounded text-xs" placeholder="ID / Nomor Referensi" value={meta.refId} onChange={e => setMeta({ ...meta, refId: e.target.value })} required />
          <select className="border p-2 rounded text-xs" value={meta.jenisFoto} onChange={e => setMeta({ ...meta, jenisFoto: e.target.value })}>
            <option value="SEBELUM">Foto Sebelum (0%)</option>
            <option value="SELAMA">Foto Selama Pelaksanaan</option>
            <option value="SESUDAH">Foto Sesudah (100%)</option>
          </select>
          <input className="border p-2 rounded text-xs" placeholder="Lokasi Spesifik" value={meta.lokasi} onChange={e => setMeta({ ...meta, lokasi: e.target.value })} />
        </div>

        <input className="w-full border p-2 rounded text-xs" placeholder="Keterangan dokumentasi foto..." value={meta.keterangan} onChange={e => setMeta({ ...meta, keterangan: e.target.value })} required />

        <div className="flex flex-wrap gap-3">
          <label className="px-4 py-2 bg-slate-900 text-white rounded-lg text-xs font-semibold flex items-center gap-2 cursor-pointer">
            <Camera className="w-4 h-4" /> Ambil Langsung dari Kamera HP
            <input type="file" accept="image/*" capture="environment" onChange={e => handleFileChange(e, true)} className="hidden" />
          </label>
          <label className="px-4 py-2 bg-slate-100 border border-slate-300 text-slate-800 rounded-lg text-xs font-semibold flex items-center gap-2 cursor-pointer">
            <Upload className="w-4 h-4" /> Unggah dari Galeri Perangkat
            <input type="file" accept="image/*" onChange={e => handleFileChange(e, false)} className="hidden" />
          </label>
        </div>

        {preview && (
          <div className="p-4 bg-slate-50 rounded-xl border space-y-3">
            <div className="text-xs font-bold text-slate-700">Pratinjau Watermark (File Asli Tanpa Watermark Juga Disimpan Otomatis ke Drive):</div>
            <img src={preview} alt="Preview Watermark" className="max-h-72 rounded-lg border shadow" />
            <div className="text-[11px] text-slate-600">
              <strong>Sumber Waktu Perangkat:</strong> {processedPhoto.sumberWaktuAmbil} ({processedPhoto.waktuAmbilPerangkat})
            </div>
            <button type="submit" className="px-5 py-2 bg-emerald-700 text-white rounded-lg text-xs font-bold cursor-pointer">
              Simpan Foto Asli + Watermark ke Google Drive
            </button>
          </div>
        )}
      </form>
    </div>
  );
}

function ArsipAuditView({ dbState, globalSearch }) {
  const filteredAudit = dbState.audit.filter(a =>
    JSON.stringify(a).toLowerCase().includes(globalSearch.toLowerCase())
  );

  return (
    <div className="space-y-6">
      <h2 className="text-lg font-bold text-slate-900">Arsip Digital Terpusat & Jejak Audit (Audit Trail)</h2>
      <div className="bg-white rounded-xl border border-slate-200 overflow-x-auto">
        <table className="w-full text-left text-xs">
          <thead className="bg-slate-900 text-white">
            <tr>
              <th className="p-3">Waktu Server</th>
              <th className="p-3">Pengguna</th>
              <th className="p-3">Role</th>
              <th className="p-3">Aksi</th>
              <th className="p-3">Modul</th>
              <th className="p-3">ID Record</th>
              <th className="p-3">Alasan / Keterangan</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            {filteredAudit.map(log => (
              <tr key={log.audit_id}>
                <td className="p-3 font-mono text-[11px]">{log.timestamp}</td>
                <td className="p-3 font-semibold">{log.user_nama}</td>
                <td className="p-3">{log.user_role}</td>
                <td className="p-3"><span className="px-2 py-0.5 bg-slate-100 rounded font-bold">{log.aksi}</span></td>
                <td className="p-3">{log.modul}</td>
                <td className="p-3 font-mono">{log.record_id}</td>
                <td className="p-3">{log.alasan}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function ModePemeriksaanBPK({ dbState, filterTahun }) {
  const [periode, setPeriode] = useState('Semester 1 (Januari - Juni)');

  return (
    <div className="bg-white p-6 rounded-xl border-2 border-amber-500 shadow-sm space-y-5">
      <div className="flex items-center gap-3">
        <ShieldCheck className="w-8 h-8 text-amber-600" />
        <div>
          <h2 className="text-lg font-bold text-slate-900">MODE PEMERIKSAAN INSPEKTORAT / BPK / BPKP</h2>
          <p className="text-xs text-slate-600">Kompilasi otomatis seluruh bukti anggaran, BKU, foto sebelum-sesudah, dan audit trail.</p>
        </div>
      </div>

      <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
        <div>
          <label className="block text-xs font-bold mb-1">Tahun Anggaran Pemeriksaan</label>
          <input value={filterTahun} readOnly className="w-full border p-2 rounded bg-slate-50 text-xs font-bold" />
        </div>
        <div>
          <label className="block text-xs font-bold mb-1">Periode Pemeriksaan</label>
          <select value={periode} onChange={e => setPeriode(e.target.value)} className="w-full border p-2 rounded text-xs">
            <option>Tahap 1 (Januari - Juni)</option>
            <option>Tahap 2 (Juli - Desember)</option>
            <option>Tahun Penuh (Januari - Desember)</option>
          </select>
        </div>
      </div>

      <div className="flex flex-wrap gap-3 pt-2">
        <button
          onClick={() => generateAuditPackagePDF(dbState, filterTahun, periode)}
          className="px-5 py-2.5 bg-slate-900 hover:bg-slate-800 text-white rounded-lg text-xs font-bold flex items-center gap-2 cursor-pointer"
        >
          <FileCheck2 className="w-4 h-4 text-amber-400" /> Unduh Paket Laporan Pemeriksaan (PDF)
        </button>
        <button
          onClick={() => exportToExcel('BKU_PEMERIKSAAN', `BKU_BPK_SMAN7_${filterTahun}`, dbState.transaksi)}
          className="px-5 py-2.5 bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg text-xs font-bold flex items-center gap-2 cursor-pointer"
        >
          <Download className="w-4 h-4" /> Unduh Kertas Kerja BKU (Excel)
        </button>
      </div>
    </div>
  );
}

function KpiCard({ title, value, sub, accent }) {
  return (
    <div className={`bg-white p-4 rounded-xl border border-slate-200 border-l-4 ${accent} shadow-sm`}>
      <div className="text-xs text-slate-500 font-medium">{title}</div>
      <div className="text-lg font-extrabold text-slate-900 mt-1">{value}</div>
      {sub && <div className="text-[11px] text-slate-500 mt-1">{sub}</div>}
    </div>
  );
}

function MiniStat({ label, val }) {
  return (
    <div className="bg-white p-3.5 rounded-xl border border-slate-200 flex items-center justify-between">
      <span className="text-xs text-slate-600">{label}</span>
      <span className="text-sm font-bold text-slate-900">{val}</span>
    </div>
  );
}