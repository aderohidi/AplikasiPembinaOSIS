<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Sistem Manajemen Ekstrakurikuler & OSIS - SMP BPS&K II JAKARTA</title>

  <!-- Google Fonts: Inter & Plus Jakarta Sans -->
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&family=Plus+Jakarta+Sans:wght@600;700;800&display=swap" rel="stylesheet" />

  <!-- Tailwind CSS via CDN -->
  <script src="https://cdn.tailwindcss.com"></script>
  <script>
    tailwind.config = {
      theme: {
        extend: {
          fontFamily: {
            sans: ['Inter', 'sans-serif'],
            display: ['Plus Jakarta Sans', 'sans-serif'],
          },
          colors: {
            brand: {
              50: '#eef2ff',
              100: '#e0e7ff',
              500: '#4f46e5',
              600: '#4338ca',
              700: '#3730a3',
              800: '#312e81',
              900: '#1e1b4b',
            },
            emerald: {
              50: '#ecfdf5',
              500: '#10b981',
              600: '#059669',
              700: '#047857',
            }
          }
        }
      }
    }
  </script>

  <!-- Font Awesome 6 Icons -->
  <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.1/css/all.min.css" />

  <!-- SheetJS (XLSX) for Excel Import & Export -->
  <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>

  <!-- html2pdf.js for PDF Export -->
  <script src="https://cdnjs.cloudflare.com/ajax/libs/html2pdf.js/0.10.1/html2pdf.bundle.min.js"></script>

  <style>
    /* Latar belakang modern berpola lembut */
    body {
      background-color: #f1f5f9;
      background-image: 
        radial-gradient(at 0% 0%, rgba(79, 70, 229, 0.08) 0px, transparent 50%),
        radial-gradient(at 100% 0%, rgba(16, 185, 129, 0.08) 0px, transparent 50%),
        radial-gradient(at 100% 100%, rgba(59, 130, 246, 0.06) 0px, transparent 50%);
      background-attachment: fixed;
    }

    /* Custom Scrollbar */
    ::-webkit-scrollbar {
      width: 7px;
      height: 7px;
    }
    ::-webkit-scrollbar-track {
      background: #f1f5f9;
    }
    ::-webkit-scrollbar-thumb {
      background: #cbd5e1;
      border-radius: 9999px;
    }
    ::-webkit-scrollbar-thumb:hover {
      background: #94a3b8;
    }

    /* Kop Surat Garis Ganda Resmi Indonesia */
    .kop-divider {
      border-top: 3px solid #0f172a;
      border-bottom: 1px solid #0f172a;
      height: 3px;
      margin-top: 10px;
      margin-bottom: 14px;
    }

    /* Ukuran Kertas Preview A4 & F4 */
    .paper-sheet {
      background: #ffffff;
      color: #000000;
      box-shadow: 0 20px 25px -5px rgba(0, 0, 0, 0.1), 0 8px 10px -6px rgba(0, 0, 0, 0.1);
      margin: 0 auto;
      transition: all 0.3s ease;
      font-family: 'Times New Roman', Times, serif;
    }
    .paper-a4 {
      width: 210mm;
      min-height: 297mm;
      padding: 15mm 18mm;
    }
    .paper-f4 {
      width: 215mm;
      min-height: 330mm;
      padding: 15mm 18mm;
    }

    @media (max-width: 900px) {
      .paper-wrapper {
        overflow-x: auto;
        padding-bottom: 1rem;
      }
    }

    /* Tabel Laporan Resmi */
    .report-table {
      width: 100%;
      border-collapse: collapse;
      font-size: 11pt;
    }
    .report-table th,
    .report-table td {
      border: 1px solid #1e293b;
      padding: 6px 8px;
      vertical-align: top;
    }
    .report-table th {
      background-color: #f1f5f9 !important;
      font-weight: bold;
      text-align: center;
      -webkit-print-color-adjust: exact;
      print-color-adjust: exact;
    }

    /* Konfigurasi Cetak / Print */
    @media print {
      body {
        background: #ffffff !important;
        margin: 0 !important;
        padding: 0 !important;
      }
      .no-print {
        display: none !important;
      }
      .print-only-area {
        display: block !important;
        width: 100% !important;
        margin: 0 !important;
        padding: 0 !important;
      }
      .paper-sheet {
        box-shadow: none !important;
        margin: 0 !important;
        width: 100% !important;
        min-height: auto !important;
        padding: 0 !important;
      }
      tr {
        break-inside: avoid;
      }
    }
  </style>
  <!-- Placeholder dynamic @page style -->
  <style id="dynamic-print-page">
    @page {
      size: A4 portrait;
      margin: 12mm 15mm;
    }
  </style>
</head>
<body class="text-slate-800 antialiased min-h-screen flex flex-col">

  <!-- Toast Notification Container -->
  <div id="toast-container" class="no-print fixed bottom-5 right-5 z-50 flex flex-col gap-2 max-w-sm w-full pointer-events-none px-4 sm:px-0"></div>

  <!-- Custom Modal Dialog (Pengganti alert/confirm) -->
  <div id="custom-modal" class="no-print fixed inset-0 z-50 hidden items-center justify-center bg-slate-900/60 backdrop-blur-sm p-4">
    <div class="bg-white rounded-2xl shadow-2xl max-w-md w-full overflow-hidden border border-slate-100 animate-fade-in">
      <div class="p-5 border-b border-slate-100 flex items-center gap-3">
        <div id="modal-icon" class="w-10 h-10 rounded-xl bg-amber-100 text-amber-600 flex items-center justify-center text-lg">
          <i class="fa-solid fa-triangle-exclamation"></i>
        </div>
        <h3 id="modal-title" class="font-display font-bold text-lg text-slate-900">Konfirmasi</h3>
      </div>
      <div class="p-5 text-sm text-slate-600 leading-relaxed" id="modal-body">
        Apakah Anda yakin ingin melanjutkan tindakan ini?
      </div>
      <div class="px-5 py-3.5 bg-slate-50 flex justify-end gap-2.5">
        <button id="modal-cancel-btn" class="px-4 py-2 rounded-xl text-sm font-medium text-slate-600 hover:bg-slate-200/70 transition">
          Batal
        </button>
        <button id="modal-confirm-btn" class="px-4 py-2 rounded-xl text-sm font-semibold text-white bg-indigo-600 hover:bg-indigo-700 shadow-sm transition">
          Ya, Lanjutkan
        </button>
      </div>
    </div>
  </div>

  <!-- Modal Edit / Tambah Siswa -->
  <div id="student-modal" class="no-print fixed inset-0 z-50 hidden items-center justify-center bg-slate-900/60 backdrop-blur-sm p-4">
    <div class="bg-white rounded-2xl shadow-2xl max-w-lg w-full overflow-hidden border border-slate-100">
      <div class="px-6 py-4 bg-gradient-to-r from-indigo-700 to-blue-700 text-white flex items-center justify-between">
        <h3 id="student-modal-title" class="font-display font-bold text-lg flex items-center gap-2">
          <i class="fa-solid fa-user-plus"></i> Tambah Data Siswa
        </h3>
        <button onclick="closeStudentModal()" class="text-white/80 hover:text-white p-1">
          <i class="fa-solid fa-xmark text-lg"></i>
        </button>
      </div>
      <form id="student-form" onsubmit="saveStudentForm(event)" class="p-6 space-y-4">
        <input type="hidden" id="edit-student-id" />
        <div class="grid grid-cols-1 sm:grid-cols-3 gap-4">
          <div>
            <label class="block text-xs font-semibold text-slate-600 uppercase tracking-wider mb-1.5">Nomor / Absen</label>
            <input type="text" id="input-student-no" required placeholder="Contoh: 1"
              class="w-full px-3.5 py-2.5 rounded-xl border border-slate-300 focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 text-sm" />
          </div>
          <div class="sm:col-span-2">
            <label class="block text-xs font-semibold text-slate-600 uppercase tracking-wider mb-1.5">Kelas</label>
            <input type="text" id="input-student-class" required placeholder="Contoh: VIII-A"
              class="w-full px-3.5 py-2.5 rounded-xl border border-slate-300 focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 text-sm" />
          </div>
        </div>
        <div>
          <label class="block text-xs font-semibold text-slate-600 uppercase tracking-wider mb-1.5">Nama Lengkap Siswa</label>
          <input type="text" id="input-student-name" required placeholder="Masukkan nama lengkap siswa..."
            class="w-full px-3.5 py-2.5 rounded-xl border border-slate-300 focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 text-sm" />
        </div>
        <div>
          <div class="flex items-center justify-between mb-1.5">
            <label class="block text-xs font-semibold text-slate-600 uppercase tracking-wider">Pilih Ekstrakurikuler / Organisasi (Boleh &gt; 1)</label>
            <span id="selected-ekskul-count" class="text-[11px] font-bold px-2 py-0.5 rounded-full bg-indigo-50 text-indigo-700">0 dipilih</span>
          </div>
          <div id="input-student-ekskul-grid" class="grid grid-cols-2 sm:grid-cols-3 gap-2 max-h-48 overflow-y-auto p-3 rounded-xl border border-slate-300 bg-slate-50/70">
            <!-- Checkbox 15 Ekskul dirender via JS -->
          </div>
          <p class="text-[11px] text-slate-500 mt-1">Centang satu atau beberapa ekstrakurikuler/organisasi yang diikuti siswa.</p>
        </div>
        <div class="pt-3 flex justify-end gap-2.5 border-t border-slate-100">
          <button type="button" onclick="closeStudentModal()" class="px-4 py-2.5 rounded-xl text-sm font-medium text-slate-600 hover:bg-slate-100 transition">
            Batal
          </button>
          <button type="submit" class="px-5 py-2.5 rounded-xl text-sm font-semibold text-white bg-indigo-600 hover:bg-indigo-700 shadow-md shadow-indigo-200 transition flex items-center gap-2">
            <i class="fa-solid fa-check"></i> Simpan Data
          </button>
        </div>
      </form>
    </div>
  </div>

  <!-- Modal Login / Kunci Pembina OSIS & Ubah PIN -->
  <div id="pembina-auth-modal" class="no-print fixed inset-0 z-50 hidden items-center justify-center bg-slate-900/60 backdrop-blur-sm p-4">
    <div class="bg-white rounded-2xl shadow-2xl max-w-md w-full overflow-hidden border border-slate-100">
      <div class="px-6 py-4 bg-gradient-to-r from-slate-900 to-indigo-900 text-white flex items-center justify-between">
        <h3 class="font-display font-bold text-lg flex items-center gap-2">
          <i class="fa-solid fa-shield-halved text-amber-400"></i> Akses Khusus Pembina OSIS
        </h3>
        <button onclick="closePembinaAuthModal()" class="text-white/80 hover:text-white p-1">
          <i class="fa-solid fa-xmark text-lg"></i>
        </button>
      </div>
      <div id="pembina-auth-body" class="p-6 space-y-4">
        <!-- Konten dinamis: Login PIN atau Panel Kelola PIN Pembina -->
      </div>
    </div>
  </div>

  <!-- Modal Koneksi & Sinkronisasi Spreadsheet (Google Sheets & Excel Database) -->
  <div id="spreadsheet-modal" class="no-print fixed inset-0 z-50 hidden items-center justify-center bg-slate-900/60 backdrop-blur-sm p-4 overflow-y-auto">
    <div class="bg-white rounded-2xl shadow-2xl max-w-3xl w-full overflow-hidden border border-slate-100 my-auto">
      <div class="px-6 py-4 bg-gradient-to-r from-emerald-800 to-teal-800 text-white flex items-center justify-between">
        <h3 class="font-display font-bold text-lg flex items-center gap-2">
          <i class="fa-solid fa-table"></i> Koneksi &amp; Sinkronisasi Spreadsheet (Google Sheets / Excel)
        </h3>
        <button onclick="closeSpreadsheetModal()" class="text-white/80 hover:text-white p-1">
          <i class="fa-solid fa-xmark text-lg"></i>
        </button>
      </div>

      <div class="p-6 space-y-5 max-h-[82vh] overflow-y-auto">
        <!-- Bagian 1: Koneksi Live Google Sheets via Google Apps Script -->
        <div class="p-4 rounded-2xl bg-emerald-50/60 border border-emerald-200 space-y-3">
          <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <h4 class="font-display font-bold text-emerald-950 text-base flex items-center gap-2">
              <i class="fa-brands fa-google-drive text-emerald-600"></i> 1. Sinkronisasi Cloud Google Sheets
            </h4>
            <span id="gsheet-status-badge" class="text-[11px] font-bold px-2.5 py-1 rounded-full bg-slate-200 text-slate-700">
              Belum Terhubung
            </span>
          </div>

          <div>
            <label class="block text-xs font-semibold text-slate-700 mb-1">URL Web App Google Apps Script:</label>
            <input type="url" id="gsheet-webapp-url" oninput="saveSpreadsheetConfig()"
              placeholder="https://script.google.com/macros/s/AKfycb.../exec"
              class="w-full px-3.5 py-2.5 rounded-xl border border-emerald-300 bg-white text-xs sm:text-sm focus:ring-2 focus:ring-emerald-500" />
          </div>

          <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-3 pt-1">
            <label class="inline-flex items-center gap-2.5 cursor-pointer select-none">
              <input type="checkbox" id="gsheet-autosync-toggle" onchange="saveSpreadsheetConfig()"
                class="w-4 h-4 rounded text-emerald-600 focus:ring-emerald-500 border-slate-300" />
              <span class="text-xs sm:text-sm font-semibold text-slate-800">Auto-Sync otomatis ke Google Sheets setiap ada perubahan</span>
            </label>
            <div class="text-[11px] text-slate-500" id="gsheet-last-sync-text">Terakhir sync: -</div>
          </div>

          <div class="flex flex-wrap gap-2.5 pt-2">
            <button type="button" onclick="syncPushToGoogleSheets(false)"
              class="px-4 py-2 rounded-xl text-xs sm:text-sm font-bold bg-emerald-600 text-white hover:bg-emerald-700 shadow-sm transition flex items-center gap-2">
              <i class="fa-solid fa-cloud-arrow-up"></i> Kirim / Sinkronkan ke Google Sheets
            </button>
            <button type="button" onclick="syncPullFromGoogleSheets()"
              class="px-4 py-2 rounded-xl text-xs sm:text-sm font-bold bg-white text-emerald-800 border border-emerald-300 hover:bg-emerald-100/60 transition flex items-center gap-2">
              <i class="fa-solid fa-cloud-arrow-down"></i> Tarik Data dari Spreadsheet
            </button>
          </div>
        </div>

        <!-- Bagian 2: Panduan & Skrip Google Apps Script Siap Salin -->
        <div class="p-4 rounded-2xl bg-slate-50 border border-slate-200 space-y-3">
          <div class="flex items-center justify-between gap-2">
            <h4 class="font-display font-bold text-slate-900 text-sm flex items-center gap-2">
              <i class="fa-solid fa-code text-indigo-600"></i> Cara Menghubungkan ke Google Spreadsheet (3 Langkah Mudah)
            </h4>
            <button type="button" onclick="copyAppsScriptCode()"
              class="px-3 py-1.5 rounded-lg text-xs font-bold bg-indigo-600 text-white hover:bg-indigo-700 transition flex items-center gap-1.5">
              <i class="fa-regular fa-copy"></i> Salin Kode Apps Script
            </button>
          </div>
          <ol class="list-decimal list-inside text-xs text-slate-600 space-y-1">
            <li>Buka <strong>Google Sheets</strong> baru, lalu klik menu <strong>Ekstensi (Extensions) &rarr; Apps Script</strong>.</li>
            <li>Hapus kode lama, tempel kode di bawah ini, lalu klik <strong>Terapkan (Deploy) &rarr; Deployment baru &rarr; Aplikasi Web</strong> (Akses: <em>Siapa saja / Anyone</em>).</li>
            <li>Salin <strong>URL Aplikasi Web</strong> yang muncul, tempelkan pada kolom di atas, lalu klik <strong>Kirim / Sinkronkan</strong>.</li>
          </ol>
          <textarea id="apps-script-code-box" readonly rows="6"
            class="w-full p-3 rounded-xl bg-slate-900 text-emerald-300 font-mono text-[11px] leading-relaxed border border-slate-700 focus:outline-none"></textarea>
        </div>

        <!-- Bagian 3: Sinkronisasi Database Spreadsheet Lengkap (.xlsx Multi-Sheet) -->
        <div class="p-4 rounded-2xl bg-indigo-50/50 border border-indigo-200 space-y-3">
          <h4 class="font-display font-bold text-indigo-950 text-base flex items-center gap-2">
            <i class="fa-solid fa-file-excel text-indigo-600"></i> 2. Sinkronisasi File Spreadsheet Lokal (.XLSX Multi-Sheet)
          </h4>
          <p class="text-xs text-slate-600 leading-relaxed">
            Simpan seluruh database lengkap (Siswa, Multi-Ekskul, Absensi H/S/I/A, Nilai Kinerja OSIS, Predikat, Deskripsi, &amp; Pengaturan Sekolah) ke file Excel atau gabungkan kembali tanpa menghapus data lama.
          </p>
          <div class="flex flex-wrap gap-2.5">
            <button type="button" onclick="exportFullDatabaseXlsx()"
              class="px-4 py-2 rounded-xl text-xs sm:text-sm font-bold bg-indigo-600 text-white hover:bg-indigo-700 shadow-sm transition flex items-center gap-2">
              <i class="fa-solid fa-download"></i> Ekspor Database Lengkap (.XLSX)
            </button>
            <label class="cursor-pointer px-4 py-2 rounded-xl text-xs sm:text-sm font-bold bg-white text-indigo-700 border border-indigo-300 hover:bg-indigo-100/60 transition flex items-center gap-2">
              <i class="fa-solid fa-upload"></i> Impor &amp; Gabungkan dari Spreadsheet (.XLSX)
              <input type="file" accept=".xlsx,.xls" onchange="importFullDatabaseXlsx(event)" class="hidden" />
            </label>
          </div>
        </div>
      </div>
    </div>
  </div>

  <!-- HEADER NAVBAR (NO PRINT) -->
  <header class="no-print bg-gradient-to-r from-slate-900 via-indigo-950 to-slate-900 text-white shadow-xl border-b border-indigo-800/40 sticky top-0 z-40">
    <div class="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-3.5">
      <div class="flex flex-col md:flex-row md:items-center md:justify-between gap-4">
        <!-- Brand & School Title -->
        <div class="flex items-center gap-3.5">
          <div id="header-logo-preview" class="w-12 h-12 rounded-2xl bg-white/10 backdrop-blur border border-white/20 p-1.5 flex items-center justify-center shrink-0 overflow-hidden shadow-inner">
            <!-- Logo rendered dynamically -->
          </div>
          <div>
            <div class="flex items-center gap-2 flex-wrap">
              <span class="px-2 py-0.5 text-[10px] font-bold uppercase tracking-wider rounded-full bg-emerald-500/20 text-emerald-300 border border-emerald-400/30">
                Portal Pembina OSIS
              </span>
              <span id="header-year-badge" class="text-xs text-indigo-200 font-medium">Tahun Pelajaran 2026 - 2027</span>
            </div>
            <h1 id="header-school-name" class="font-display font-extrabold text-lg sm:text-xl tracking-tight text-white leading-snug">
              SMP BPS&K II JAKARTA
            </h1>
            <p class="text-xs text-slate-300 hidden sm:block">Sistem Penilaian Kinerja OSIS, Rekap Absensi & Laporan Ekstrakurikuler</p>
          </div>
        </div>

        <!-- Quick Stats & Reset -->
        <div class="flex items-center gap-2 sm:gap-2.5 flex-wrap">
          <div class="px-3 py-1.5 rounded-xl bg-white/10 border border-white/10 text-xs flex items-center gap-2">
            <i class="fa-solid fa-users text-emerald-400"></i>
            <span>Siswa: <strong id="stat-total-students" class="text-white">0</strong></span>
          </div>
          <div class="px-3 py-1.5 rounded-xl bg-white/10 border border-white/10 text-xs flex items-center gap-2">
            <i class="fa-solid fa-layer-group text-amber-400"></i>
            <span>Keanggotaan: <strong id="stat-total-enrollments" class="text-white">0</strong></span>
          </div>

          <!-- Tombol Koneksi Spreadsheet -->
          <button onclick="openSpreadsheetModal()" id="btn-spreadsheet-status"
            class="px-3 py-1.5 rounded-xl bg-emerald-500/20 hover:bg-emerald-500/30 text-emerald-200 border border-emerald-400/30 text-xs font-semibold transition flex items-center gap-1.5">
            <i class="fa-solid fa-table"></i>
            <span>Spreadsheet</span>
            <span id="navbar-sync-dot" class="w-2 h-2 rounded-full bg-slate-400"></span>
          </button>

          <!-- Tombol Mode Proteksi / Pembina OSIS -->
          <button onclick="openPembinaAuthModal()" id="btn-pembina-lock"
            class="px-3 py-1.5 rounded-xl bg-amber-500/20 hover:bg-amber-500/30 text-amber-200 border border-amber-400/40 text-xs font-bold transition flex items-center gap-1.5">
            <i class="fa-solid fa-lock"></i>
            <span>Mode Terkunci</span>
          </button>

          <!-- Tombol Reset Default (Terkunci jika bukan Pembina OSIS) -->
          <button onclick="confirmResetAll()" id="btn-reset-default" title="Reset ke Data Awal (Khusus Pembina OSIS)"
            class="px-3 py-1.5 rounded-xl bg-rose-500/10 text-rose-300/60 border border-rose-400/20 text-xs font-medium transition flex items-center gap-1.5">
            <i class="fa-solid fa-lock text-[10px]"></i>
            <span class="hidden sm:inline">Reset Default</span>
          </button>
        </div>
      </div>

      <!-- Banner Status Keamanan Data -->
      <div id="security-status-banner" class="mt-3 px-3.5 py-2 rounded-xl bg-amber-500/15 border border-amber-400/30 flex flex-col sm:flex-row sm:items-center justify-between gap-2 text-xs">
        <div class="flex items-center gap-2 text-amber-200">
          <i class="fa-solid fa-shield-halved text-amber-400"></i>
          <span id="security-banner-text">
            <strong>Perlindungan Data Aktif:</strong> Semua data tersimpan permanen dan <strong>tidak dapat dihapus</strong> kecuali setelah membuka kunci <strong>Pembina OSIS</strong> (PIN Default: <code class="px-1.5 py-0.5 rounded bg-black/30 text-amber-300 font-mono">202627</code>).
          </span>
        </div>
        <div class="flex items-center gap-2 shrink-0">
          <button onclick="openPembinaAuthModal()" id="banner-auth-action-btn"
            class="px-3 py-1 rounded-lg bg-amber-400 text-slate-950 font-bold hover:bg-amber-300 transition">
            Buka Kunci Pembina OSIS
          </button>
        </div>
      </div>

      <!-- Navigation Tabs -->
      <nav class="mt-4 flex gap-1.5 overflow-x-auto pb-1 no-scrollbar">
        <button onclick="switchTab('siswa')" id="tab-btn-siswa"
          class="tab-btn px-4 py-2.5 rounded-xl text-xs sm:text-sm font-semibold flex items-center gap-2 transition whitespace-nowrap bg-indigo-600 text-white shadow-md">
          <i class="fa-solid fa-user-graduate"></i> 1. Data Siswa & Upload
        </button>
        <button onclick="switchTab('absensi')" id="tab-btn-absensi"
          class="tab-btn px-4 py-2.5 rounded-xl text-xs sm:text-sm font-semibold flex items-center gap-2 transition whitespace-nowrap text-slate-300 hover:bg-white/10 hover:text-white">
          <i class="fa-solid fa-calendar-check"></i> 2. Rekap Absensi Latihan
        </button>
        <button onclick="switchTab('penilaian')" id="tab-btn-penilaian"
          class="tab-btn px-4 py-2.5 rounded-xl text-xs sm:text-sm font-semibold flex items-center gap-2 transition whitespace-nowrap text-slate-300 hover:bg-white/10 hover:text-white">
          <i class="fa-solid fa-award"></i> 3. Penilaian & Deskripsi Otomatis
        </button>
        <button onclick="switchTab('materi')" id="tab-btn-materi"
          class="tab-btn px-4 py-2.5 rounded-xl text-xs sm:text-sm font-semibold flex items-center gap-2 transition whitespace-nowrap text-slate-300 hover:bg-white/10 hover:text-white">
          <i class="fa-solid fa-book-open"></i> 4. Bank Materi & Deskripsi (15 Ekskul)
        </button>
        <button onclick="switchTab('laporan')" id="tab-btn-laporan"
          class="tab-btn px-4 py-2.5 rounded-xl text-xs sm:text-sm font-semibold flex items-center gap-2 transition whitespace-nowrap text-slate-300 hover:bg-white/10 hover:text-white">
          <i class="fa-solid fa-print"></i> 5. Kop Surat & Cetak Laporan (A4/F4)
        </button>
      </nav>
    </div>
  </header>

  <!-- MAIN CONTENT CONTAINER -->
  <main class="flex-1 max-w-7xl w-full mx-auto px-4 sm:px-6 lg:px-8 py-6">

    <!-- =================================================================== -->
    <!-- TAB 1: MANAJEMEN DATA SISWA & UPLOAD EXCEL/CSV                      -->
    <!-- =================================================================== -->
    <section id="tab-siswa" class="tab-content no-print space-y-6">
      <!-- Upload & Action Card -->
      <div class="bg-white rounded-2xl shadow-sm border border-slate-200/80 p-5 sm:p-6">
        <div class="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4 pb-5 border-b border-slate-100">
          <div>
            <h2 class="font-display font-bold text-lg sm:text-xl text-slate-900 flex items-center gap-2">
              <span class="w-8 h-8 rounded-lg bg-indigo-100 text-indigo-600 flex items-center justify-center text-sm">
                <i class="fa-solid fa-users"></i>
              </span>
              Manajemen Data Siswa (Multi-Ekstrakurikuler)
            </h2>
            <p class="text-xs sm:text-sm text-slate-500 mt-1">
              Siswa boleh memilih lebih dari 1 ekstrakurikuler. Unggah Excel/CSV (kolom: <strong>Nomor, Nama Siswa, Kelas, Ekstrakurikuler</strong> dipisah koma) atau tambah manual.
            </p>
          </div>
          <div class="flex flex-wrap items-center gap-2.5">
            <button onclick="downloadStudentTemplate()"
              class="px-3.5 py-2.5 rounded-xl text-xs sm:text-sm font-semibold bg-emerald-50 text-emerald-700 hover:bg-emerald-100 border border-emerald-200 transition flex items-center gap-2">
              <i class="fa-solid fa-file-excel"></i> Download Template Excel
            </button>
            <label class="cursor-pointer px-3.5 py-2.5 rounded-xl text-xs sm:text-sm font-semibold bg-indigo-50 text-indigo-700 hover:bg-indigo-100 border border-indigo-200 transition flex items-center gap-2">
              <i class="fa-solid fa-cloud-arrow-up"></i> Upload Excel / CSV
              <input type="file" id="excel-upload-input" accept=".xlsx,.xls,.csv" onchange="handleExcelUpload(event)" class="hidden" />
            </label>
            <button onclick="openAddStudentModal()"
              class="px-4 py-2.5 rounded-xl text-xs sm:text-sm font-semibold bg-indigo-600 text-white hover:bg-indigo-700 shadow-md shadow-indigo-200 transition flex items-center gap-2">
              <i class="fa-solid fa-plus"></i> Tambah Siswa
            </button>
          </div>
        </div>

        <!-- Default Ekskul selector saat upload file tanpa kolom ekskul -->
        <div class="mt-4 p-3.5 rounded-xl bg-slate-50 border border-slate-200/70 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div class="flex items-center gap-2.5 text-xs sm:text-sm text-slate-600">
            <i class="fa-solid fa-circle-info text-indigo-500 text-base"></i>
            <span>Jika file Excel tidak memiliki kolom <strong>Ekstrakurikuler</strong> (atau kosong), masukkan otomatis ke:</span>
          </div>
          <select id="upload-default-ekskul" class="px-3 py-2 rounded-xl border border-slate-300 bg-white text-xs sm:text-sm font-medium text-slate-800 focus:ring-2 focus:ring-indigo-500">
          </select>
        </div>

        <!-- Filter & Search Bar -->
        <div class="mt-5 grid grid-cols-1 sm:grid-cols-12 gap-3">
          <div class="sm:col-span-5 relative">
            <i class="fa-solid fa-magnifying-glass absolute left-3.5 top-1/2 -translate-y-1/2 text-slate-400 text-sm"></i>
            <input type="text" id="search-student" oninput="renderStudentTable()" placeholder="Cari nama siswa, nomor, atau kelas..."
              class="w-full pl-10 pr-4 py-2.5 rounded-xl border border-slate-300 text-sm focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500" />
          </div>
          <div class="sm:col-span-4">
            <select id="filter-student-ekskul" onchange="renderStudentTable()"
              class="w-full px-3.5 py-2.5 rounded-xl border border-slate-300 text-sm bg-white focus:ring-2 focus:ring-indigo-500">
              <option value="ALL">Semua Ekstrakurikuler & OSIS</option>
            </select>
          </div>
          <div class="sm:col-span-3 flex justify-end">
            <button id="btn-delete-all-students" onclick="confirmDeleteAllStudents()"
              class="w-full sm:w-auto px-4 py-2.5 rounded-xl text-xs sm:text-sm font-semibold text-slate-400 bg-slate-100 border border-slate-200 transition flex items-center justify-center gap-2">
              <i class="fa-solid fa-lock"></i> Hapus Semua Data
            </button>
          </div>
        </div>

        <!-- Tabel Data Siswa -->
        <div class="mt-5 overflow-x-auto rounded-xl border border-slate-200">
          <table class="w-full text-left border-collapse text-sm">
            <thead>
              <tr class="bg-slate-100 text-slate-700 text-xs uppercase tracking-wider border-b border-slate-200">
                <th class="py-3.5 px-4 font-bold w-20 text-center">Nomor</th>
                <th class="py-3.5 px-4 font-bold">Nama Siswa</th>
                <th class="py-3.5 px-4 font-bold w-28 text-center">Kelas</th>
                <th class="py-3.5 px-4 font-bold">Ekstrakurikuler / Organisasi Diikuti</th>
                <th class="py-3.5 px-4 font-bold w-32 text-center">Aksi</th>
              </tr>
            </thead>
            <tbody id="student-table-body" class="divide-y divide-slate-100 bg-white">
              <!-- Rendered via JS -->
            </tbody>
          </table>
        </div>
      </div>
    </section>

    <!-- =================================================================== -->
    <!-- TAB 2: REKAP ABSENSI LATIHAN EKSTRAKURIKULER                        -->
    <!-- =================================================================== -->
    <section id="tab-absensi" class="tab-content no-print hidden space-y-6">
      <div class="bg-white rounded-2xl shadow-sm border border-slate-200/80 p-5 sm:p-6">
        <div class="flex flex-col md:flex-row md:items-center md:justify-between gap-4 pb-5 border-b border-slate-100">
          <div>
            <h2 class="font-display font-bold text-lg sm:text-xl text-slate-900 flex items-center gap-2">
              <span class="w-8 h-8 rounded-lg bg-emerald-100 text-emerald-600 flex items-center justify-center text-sm">
                <i class="fa-solid fa-calendar-check"></i>
              </span>
              Rekap Absensi Latihan & Kegiatan
            </h2>
            <p class="text-xs sm:text-sm text-slate-500 mt-1">
              Catat jumlah kehadiran <strong>Hadir (H)</strong>, <strong>Sakit (S)</strong>, <strong>Izin (I)</strong>, dan <strong>Alpa (A)</strong>. Persentase kehadiran dihitung otomatis.
            </p>
          </div>
          <div class="flex flex-wrap items-center gap-2.5">
            <select id="absensi-filter-ekskul" onchange="renderAbsensiTable()"
              class="px-3.5 py-2.5 rounded-xl border border-slate-300 bg-white text-sm font-semibold text-slate-800 focus:ring-2 focus:ring-emerald-500">
              <option value="ALL">Semua Ekskul & OSIS</option>
            </select>
            <button onclick="batchMarkPresent()"
              class="px-4 py-2.5 rounded-xl text-xs sm:text-sm font-semibold bg-emerald-600 text-white hover:bg-emerald-700 shadow-sm transition flex items-center gap-2">
              <i class="fa-solid fa-check-double"></i> +1 Hadir Semua (Filter Aktif)
            </button>
          </div>
        </div>

        <div class="mt-5 overflow-x-auto rounded-xl border border-slate-200">
          <table class="w-full text-left border-collapse text-sm">
            <thead>
              <tr class="bg-slate-100 text-slate-700 text-xs uppercase tracking-wider border-b border-slate-200">
                <th class="py-3.5 px-3 font-bold w-16 text-center">No</th>
                <th class="py-3.5 px-4 font-bold">Nama Siswa</th>
                <th class="py-3.5 px-3 font-bold text-center">Kelas</th>
                <th class="py-3.5 px-3 font-bold">Ekskul</th>
                <th class="py-3.5 px-2 font-bold text-center text-emerald-700 w-24">Hadir (H)</th>
                <th class="py-3.5 px-2 font-bold text-center text-amber-700 w-24">Sakit (S)</th>
                <th class="py-3.5 px-2 font-bold text-center text-blue-700 w-24">Izin (I)</th>
                <th class="py-3.5 px-2 font-bold text-center text-rose-700 w-24">Alpa (A)</th>
                <th class="py-3.5 px-3 font-bold text-center w-24">Total</th>
                <th class="py-3.5 px-3 font-bold text-center w-28">Kehadiran</th>
              </tr>
            </thead>
            <tbody id="absensi-table-body" class="divide-y divide-slate-100 bg-white">
              <!-- Rendered via JS -->
            </tbody>
          </table>
        </div>
      </div>
    </section>

    <!-- =================================================================== -->
    <!-- TAB 3: PENILAIAN KINERJA OSIS & DESKRIPSI OTOMATIS EKSKUL           -->
    <!-- =================================================================== -->
    <section id="tab-penilaian" class="tab-content no-print hidden space-y-6">
      <div class="bg-white rounded-2xl shadow-sm border border-slate-200/80 p-5 sm:p-6">
        <div class="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4 pb-5 border-b border-slate-100">
          <div>
            <h2 class="font-display font-bold text-lg sm:text-xl text-slate-900 flex items-center gap-2">
              <span class="w-8 h-8 rounded-lg bg-amber-100 text-amber-600 flex items-center justify-center text-sm">
                <i class="fa-solid fa-award"></i>
              </span>
              Penilaian Kinerja OSIS & Deskripsi Capaian Ekstrakurikuler
            </h2>
            <p class="text-xs sm:text-sm text-slate-500 mt-1">
              Deskripsi dan capaian kerja ringkas &amp; padat. Khusus <strong>OSIS</strong> dinilai berdasarkan 4 indikator kinerja organisasi.
            </p>
          </div>
          <div class="flex flex-wrap items-center gap-2.5">
            <select id="nilai-filter-ekskul" onchange="renderPenilaianList()"
              class="px-3.5 py-2.5 rounded-xl border border-slate-300 bg-white text-sm font-semibold text-slate-800 focus:ring-2 focus:ring-indigo-500">
              <option value="ALL">Semua Ekskul & OSIS</option>
            </select>
            <button onclick="generateAllDescriptions()"
              class="px-4 py-2.5 rounded-xl text-xs sm:text-sm font-semibold bg-gradient-to-r from-indigo-600 to-purple-600 text-white hover:from-indigo-700 hover:to-purple-700 shadow-md transition flex items-center gap-2">
              <i class="fa-solid fa-wand-magic-sparkles"></i> Generate Deskripsi Otomatis
            </button>
          </div>
        </div>

        <!-- Daftar Kartu Penilaian Per Keanggotaan (Siswa + Ekskul) -->
        <div id="penilaian-cards-container" class="mt-6 space-y-4">
          <!-- Rendered via JS -->
        </div>
      </div>
    </section>

    <!-- =================================================================== -->
    <!-- TAB 4: BANK MATERI & DESKRIPSI SIAP PAKAI (15 EKSKUL)                -->
    <!-- =================================================================== -->
    <section id="tab-materi" class="tab-content no-print hidden space-y-6">
      <div class="bg-white rounded-2xl shadow-sm border border-slate-200/80 p-5 sm:p-6">
        <div class="flex flex-col md:flex-row md:items-center md:justify-between gap-4 pb-5 border-b border-slate-100">
          <div>
            <h2 class="font-display font-bold text-lg sm:text-xl text-slate-900 flex items-center gap-2">
              <span class="w-8 h-8 rounded-lg bg-purple-100 text-purple-600 flex items-center justify-center text-sm">
                <i class="fa-solid fa-book-open"></i>
              </span>
              Bank Materi Latihan & Template Deskripsi (15 Ekskul & OSIS)
            </h2>
            <p class="text-xs sm:text-sm text-slate-500 mt-1">
              Seluruh 15 ekstrakurikuler sudah terisi materi & deskripsi siap pakai. Anda juga dapat menyunting template di bawah ini kapan saja.
            </p>
          </div>
          <div class="w-full md:w-72">
            <select id="materi-ekskul-selector" onchange="renderMateriEditor()"
              class="w-full px-3.5 py-2.5 rounded-xl border border-indigo-300 bg-indigo-50/50 text-sm font-bold text-indigo-950 focus:ring-2 focus:ring-indigo-500">
            </select>
          </div>
        </div>

        <!-- Editor Materi & Deskripsi untuk Ekskul Terpilih -->
        <div id="materi-editor-box" class="mt-6 space-y-5">
          <!-- Rendered via JS -->
        </div>
      </div>
    </section>

    <!-- =================================================================== -->
    <!-- TAB 5: PENGATURAN KOP SURAT, TTD PEMBINA & PRATINJAU CETAK (A4/F4)  -->
    <!-- =================================================================== -->
    <section id="tab-laporan" class="tab-content space-y-6">
      <!-- Panel Kontrol & Pengaturan (Disembunyikan saat Print) -->
      <div class="no-print grid grid-cols-1 lg:grid-cols-12 gap-6">
        
        <!-- Kolom Kiri: Pengaturan Kop Surat & Logo Sekolah -->
        <div class="lg:col-span-6 bg-white rounded-2xl shadow-sm border border-slate-200/80 p-5 sm:p-6 space-y-4">
          <div class="flex items-center justify-between border-b border-slate-100 pb-3">
            <h3 class="font-display font-bold text-base sm:text-lg text-slate-900 flex items-center gap-2">
              <i class="fa-solid fa-building-columns text-indigo-600"></i> Pengaturan Kop Surat & Logo
            </h3>
            <span class="text-[11px] font-medium px-2.5 py-0.5 rounded-full bg-indigo-50 text-indigo-700">Editable</span>
          </div>

          <!-- Upload Logo Sekolah -->
          <div class="flex items-center gap-4 p-3.5 rounded-xl bg-slate-50 border border-slate-200/80">
            <div id="settings-logo-preview" class="w-16 h-16 rounded-xl bg-white border border-slate-200 p-1.5 flex items-center justify-center shrink-0 overflow-hidden">
              <!-- Logo preview -->
            </div>
            <div class="flex-1 space-y-2">
              <p class="text-xs font-semibold text-slate-700">Logo Sekolah (JPG/PNG/SVG)</p>
              <div class="flex flex-wrap gap-2">
                <label class="cursor-pointer px-3 py-1.5 rounded-lg text-xs font-semibold bg-indigo-600 text-white hover:bg-indigo-700 transition inline-flex items-center gap-1.5">
                  <i class="fa-solid fa-upload"></i> Ganti Logo
                  <input type="file" accept="image/*" onchange="handleLogoUpload(event)" class="hidden" />
                </label>
                <button type="button" onclick="resetDefaultLogo()" class="px-3 py-1.5 rounded-lg text-xs font-medium bg-white border border-slate-300 text-slate-600 hover:bg-slate-100 transition">
                  Logo Default
                </button>
              </div>
            </div>
          </div>

          <!-- 4 Baris Kop Surat Sesuai Permintaan -->
          <div class="space-y-3">
            <div>
              <label class="block text-xs font-semibold text-slate-600 mb-1">Garis Pertama (Judul Laporan)</label>
              <input type="text" id="kop-line-1" oninput="updateKopSettings()"
                class="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm font-semibold focus:ring-2 focus:ring-indigo-500" />
            </div>
            <div>
              <label class="block text-xs font-semibold text-slate-600 mb-1">Garis Kedua (Nama Sekolah)</label>
              <input type="text" id="kop-line-2" oninput="updateKopSettings()"
                class="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm font-bold focus:ring-2 focus:ring-indigo-500" />
            </div>
            <div>
              <label class="block text-xs font-semibold text-slate-600 mb-1">Garis Ketiga (Tahun Pelajaran)</label>
              <input type="text" id="kop-line-3" oninput="updateKopSettings()"
                class="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm focus:ring-2 focus:ring-indigo-500" />
            </div>
            <div>
              <label class="block text-xs font-semibold text-slate-600 mb-1">Garis Keempat (Alamat Sekolah)</label>
              <input type="text" id="kop-line-4" oninput="updateKopSettings()"
                class="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm focus:ring-2 focus:ring-indigo-500" />
            </div>
          </div>
        </div>

        <!-- Kolom Kanan: Tanda Tangan Pembina OSIS & Opsi Ekspor -->
        <div class="lg:col-span-6 bg-white rounded-2xl shadow-sm border border-slate-200/80 p-5 sm:p-6 flex flex-col justify-between space-y-4">
          <div class="space-y-4">
            <div class="flex items-center justify-between border-b border-slate-100 pb-3">
              <h3 class="font-display font-bold text-base sm:text-lg text-slate-900 flex items-center gap-2">
                <i class="fa-solid fa-signature text-emerald-600"></i> Tanda Tangan Pembina OSIS
              </h3>
              <span class="text-[11px] font-medium px-2.5 py-0.5 rounded-full bg-emerald-50 text-emerald-700">Khusus Pembina OSIS</span>
            </div>

            <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1">Tempat & Tanggal Laporan</label>
                <input type="text" id="ttd-date" oninput="updateKopSettings()"
                  class="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm focus:ring-2 focus:ring-emerald-500" />
              </div>
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1">Jabatan Penandatangan</label>
                <input type="text" id="ttd-role" oninput="updateKopSettings()"
                  class="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm font-medium focus:ring-2 focus:ring-emerald-500" />
              </div>
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1">Nama Lengkap Pembina OSIS</label>
                <input type="text" id="ttd-name" oninput="updateKopSettings()" placeholder="Nama & Gelar Pembina OSIS"
                  class="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm font-bold focus:ring-2 focus:ring-emerald-500" />
              </div>
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1">NIP / NUPTK (Opsional)</label>
                <input type="text" id="ttd-nip" oninput="updateKopSettings()" placeholder="Contoh: NIP. 19850412..."
                  class="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm focus:ring-2 focus:ring-emerald-500" />
              </div>
            </div>

            <!-- Upload Tanda Tangan Digital / Stempel -->
            <div class="p-3 rounded-xl bg-slate-50 border border-slate-200/80 flex items-center justify-between gap-3">
              <div class="text-xs text-slate-600">
                <span class="font-semibold text-slate-800 block">Tanda Tangan Digital / Stempel (Opsional)</span>
                <span>Unggah gambar PNG transparan agar tampil di atas nama Pembina OSIS.</span>
              </div>
              <div class="flex items-center gap-2 shrink-0">
                <label class="cursor-pointer px-3 py-1.5 rounded-lg text-xs font-semibold bg-emerald-600 text-white hover:bg-emerald-700 transition">
                  <i class="fa-solid fa-pen-nib"></i> Upload TTD
                  <input type="file" accept="image/*" onchange="handleSignatureUpload(event)" class="hidden" />
                </label>
                <button type="button" onclick="clearSignature()" class="px-2.5 py-1.5 rounded-lg text-xs font-medium bg-white border border-slate-300 text-slate-600 hover:bg-slate-100">
                  Hapus
                </button>
              </div>
            </div>
          </div>

          <!-- Filter Laporan, Ukuran Kertas (A4/F4), & Tombol Download -->
          <div class="pt-4 border-t border-slate-100 space-y-3">
            <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1">Filter Ekstrakurikuler di Laporan</label>
                <select id="report-filter-ekskul" onchange="renderReportPreview()"
                  class="w-full px-3 py-2 rounded-xl border border-slate-300 bg-white text-sm font-semibold text-slate-800">
                  <option value="ALL">Semua Ekstrakurikuler & OSIS</option>
                </select>
              </div>
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1">Ukuran Kertas Cetak</label>
                <div class="grid grid-cols-2 gap-2 bg-slate-100 p-1 rounded-xl">
                  <button type="button" id="btn-size-a4" onclick="setPaperSize('A4')"
                    class="py-1.5 rounded-lg text-xs font-bold bg-indigo-600 text-white shadow-sm transition">
                    A4 (210×297mm)
                  </button>
                  <button type="button" id="btn-size-f4" onclick="setPaperSize('F4')"
                    class="py-1.5 rounded-lg text-xs font-bold text-slate-600 hover:text-slate-900 transition">
                    F4 (215×330mm)
                  </button>
                </div>
              </div>
            </div>

            <!-- 4 Tombol Ekspor & Cetak -->
            <div class="grid grid-cols-2 sm:grid-cols-4 gap-2.5 pt-2">
              <button type="button" onclick="window.print()"
                class="px-3 py-2.5 rounded-xl text-xs font-bold bg-slate-900 text-white hover:bg-slate-800 shadow-sm transition flex items-center justify-center gap-1.5">
                <i class="fa-solid fa-print"></i> Cetak / Print
              </button>
              <button type="button" onclick="exportToPDF()"
                class="px-3 py-2.5 rounded-xl text-xs font-bold bg-rose-600 text-white hover:bg-rose-700 shadow-sm transition flex items-center justify-center gap-1.5">
                <i class="fa-solid fa-file-pdf"></i> Download PDF
              </button>
              <button type="button" onclick="exportToExcel()"
                class="px-3 py-2.5 rounded-xl text-xs font-bold bg-emerald-600 text-white hover:bg-emerald-700 shadow-sm transition flex items-center justify-center gap-1.5">
                <i class="fa-solid fa-file-excel"></i> Download Excel
              </button>
              <button type="button" onclick="exportToWord()"
                class="px-3 py-2.5 rounded-xl text-xs font-bold bg-blue-600 text-white hover:bg-blue-700 shadow-sm transition flex items-center justify-center gap-1.5">
                <i class="fa-solid fa-file-word"></i> Download Word
              </button>
            </div>
          </div>
        </div>
      </div>

      <!-- AREA PRATINJAU KERTAS LAPORAN (A4 / F4) -->
      <div class="paper-wrapper print-only-area">
        <div id="printable-report-area" class="paper-sheet paper-a4">
          <!-- KOP SURAT -->
          <div class="flex items-center gap-4">
            <div id="report-logo-box" class="w-20 h-20 flex items-center justify-center shrink-0">
              <!-- Logo Sekolah -->
            </div>
            <div class="flex-1 text-center leading-tight">
              <div id="preview-kop-1" class="text-[14pt] font-bold uppercase tracking-wide">LAPORAN EKSTRAKURIKULER</div>
              <div id="preview-kop-2" class="text-[16pt] font-extrabold uppercase tracking-wider mt-0.5">SMP BPS&K II JAKARTA</div>
              <div id="preview-kop-3" class="text-[12pt] font-bold mt-0.5">Tahun Pelajaran 2026 - 2027</div>
              <div id="preview-kop-4" class="text-[10.5pt] italic mt-0.5">Jalan Bina Karya No. 2 Kompleks Bina Marga I, Duren Sawit</div>
            </div>
            <!-- Penyeimbang kanan agar teks kop tepat berada di tengah halaman -->
            <div class="w-20 hidden sm:block shrink-0"></div>
          </div>

          <!-- Garis Ganda Resmi -->
          <div class="kop-divider"></div>

          <!-- Judul Sub-Laporan & Ringkasan Materi -->
          <div class="mb-3">
            <div class="flex justify-between items-baseline mb-2">
              <h2 id="preview-report-subtitle" class="text-[12pt] font-bold uppercase underline">
                REKAPITULASI KEHADIRAN & PENILAIAN EKSTRAKURIKULER
              </h2>
              <span id="preview-paper-label" class="no-print text-[9pt] font-sans px-2 py-0.5 rounded bg-slate-100 text-slate-500">
                Ukuran: A4
              </span>
            </div>

            <!-- Kotak Materi Ekskul (Tampil otomatis jika memfilter 1 ekskul spesifik) -->
            <div id="preview-materi-box" class="hidden mb-3 p-2.5 border border-slate-400 bg-slate-50/70 text-[10pt]">
              <div class="font-bold mb-0.5">Materi &amp; Capaian Kerja Pokok:</div>
              <div id="preview-materi-text" class="leading-snug"></div>
            </div>
          </div>

          <!-- Tabel Utama Laporan -->
          <table class="report-table">
            <thead>
              <tr>
                <th style="width: 34px;">No</th>
                <th style="width: 165px;">Nama Siswa</th>
                <th style="width: 60px;">Kelas</th>
                <th style="width: 115px;">Ekstrakurikuler</th>
                <th style="width: 90px;">Absensi<br><span style="font-size: 8.5pt; font-weight: normal;">(H/S/I/A)</span></th>
                <th style="width: 68px;">Predikat</th>
                <th>Deskripsi Capaian &amp; Kinerja</th>
              </tr>
            </thead>
            <tbody id="preview-report-tbody">
              <!-- Diisi dinamis oleh JS -->
            </tbody>
          </table>

          <!-- Blok Tanda Tangan (HANYA Pembina OSIS di kanan bawah) -->
          <div class="mt-8 flex justify-end">
            <div class="w-64 text-left text-[11pt] leading-snug">
              <div id="preview-ttd-date">Jakarta, 16 Desember 2026</div>
              <div id="preview-ttd-role" class="font-normal">Pembina OSIS</div>

              <!-- Area Tanda Tangan Digital / Ruang Kosong TTD -->
              <div class="h-20 my-1 flex items-center justify-start">
                <img id="preview-ttd-img" src="" alt="Tanda Tangan Pembina OSIS" class="max-h-20 object-contain hidden" />
              </div>

              <div id="preview-ttd-name" class="font-bold underline">Pembina OSIS SMP BPS&K II Jakarta</div>
              <div id="preview-ttd-nip" class="text-[10pt]"></div>
            </div>
          </div>
        </div>
      </div>
    </section>

  </main>

  <!-- FOOTER (NO PRINT) -->
  <footer class="no-print bg-white border-t border-slate-200 py-4 px-4 mt-10">
    <div class="max-w-7xl mx-auto flex flex-col sm:flex-row items-center justify-between gap-2 text-xs text-slate-500">
      <div>
        &copy; 2026/2027 <strong>SMP BPS&K II JAKARTA</strong> &mdash; Sistem Manajemen Ekstrakurikuler & OSIS.
      </div>
      <div class="flex flex-wrap items-center gap-3">
        <span id="footer-last-log" class="text-slate-500 italic">Aktivitas terakhir: Sistem siap digunakan</span>
        <span class="flex items-center gap-1.5 text-emerald-600 font-medium">
          <i class="fa-solid fa-cloud-check"></i> Data tersimpan permanen di browser (Auto-Save)
        </span>
      </div>
    </div>
  </footer>

  <!-- ===================================================================== -->
  <!-- JAVASCRIPT APPLICATION LOGIC                                          -->
  <!-- ===================================================================== -->
  <script>
    // DAFTAR 15 EKSTRAKURIKULER & ORGANISASI
    const EKSKUL_LIST = [
      "OSIS",
      "Pramuka",
      "Paskibra",
      "Palang Merah Remaja",
      "Futsal",
      "Basket",
      "Badminton",
      "Voli",
      "Band",
      "Modern Dance",
      "Tari Tradisional",
      "Silat",
      "KIR",
      "Gambar",
      "Hadroh/Marawis"
    ];

    // BANK MATERI & DESKRIPSI SINGKAT SIAP PAKAI (15 EKSKUL)
    const DEFAULT_EKSKUL_DATA = {
      "OSIS": {
        materi: "Kepemimpinan dasar (LDKS), manajemen program kerja, keprotokolan upacara, dan koordinasi kegiatan kesiswaan.",
        desc: {
          A: "Sangat disiplin, berjiwa pemimpin, dan bertanggung jawab penuh menyukseskan program kerja OSIS.",
          B: "Aktif berorganisasi, disiplin menjalankan tugas kepanitiaan, dan mampu bekerja sama dalam tim OSIS.",
          C: "Cukup aktif mengikuti rapat dan kegiatan OSIS serta melaksanakan tugas sesuai arahan pengurus.",
          D: "Perlu meningkatkan kehadiran rapat dan tanggung jawab dalam pelaksanaan program kerja OSIS."
        }
      },
      "Pramuka": {
        materi: "Peraturan Baris-Berbaris (PBB), tali-temali (pionering), sandi & semaphore, pertolongan pertama, dan kemandirian regu.",
        desc: {
          A: "Sangat terampil dalam kepramukaan, disiplin tinggi, dan menjadi teladan kemandirian di regu.",
          B: "Menguasai materi dasar kepramukaan, aktif berlatih, dan kompak bekerja sama dalam regu.",
          C: "Cukup menguasai teknik dasar kepramukaan dan mengikuti latihan rutin dengan baik.",
          D: "Perlu bimbingan dalam kedisiplinan latihan dan penguasaan keterampilan dasar kepramukaan."
        }
      },
      "Paskibra": {
        materi: "PBB dasar hingga formasi tingkat lanjut, tata upacara bendera (TUB), pengibaran bendera, dan ketahanan fisik.",
        desc: {
          A: "Sangat tegas, kompak, dan menguasai formasi PBB serta tata upacara bendera dengan sangat baik.",
          B: "Disiplin mengikuti latihan PBB dan mampu bertugas sebagai pasukan pengibar bendera dengan baik.",
          C: "Cukup menguasai gerakan dasar PBB dan mengikuti jadwal latihan rutin secara tertib.",
          D: "Perlu meningkatkan ketahanan fisik, konsentrasi, dan kekompakan gerakan baris-berbaris."
        }
      },
      "Palang Merah Remaja": {
        materi: "Pertolongan Pertama Pada Kecelakaan (P3K), perawatan keluarga, kesehatan remaja, dan kesiapsiagaan siaga medis sekolah.",
        desc: {
          A: "Sangat sigap, terampil melakukan penanganan P3K, dan berdedikasi tinggi dalam tugas siaga medis.",
          B: "Menguasai teknik dasar pertolongan pertama dan aktif bertugas menjaga kesehatan lingkungan sekolah.",
          C: "Cukup memahami prosedur dasar P3K dan mengikuti latihan kepalangmerahan dengan baik.",
          D: "Perlu pendalaman materi pertolongan pertama dan keaktifan dalam tugas piket kesehatan."
        }
      },
      "Futsal": {
        materi: "Teknik dasar passing, control, dribbling, shooting, pola pertahanan-penyerangan, dan sportivitas bertanding.",
        desc: {
          A: "Sangat terampil mengolah bola, memiliki visi bermain tinggi, dan menjunjung sportivitas tim.",
          B: "Menguasai teknik dasar futsal dengan baik, aktif berlatih fisik, dan bekerja sama dalam tim.",
          C: "Cukup menguasai teknik dasar passing dan kontrol bola serta rutin mengikuti latihan.",
          D: "Perlu meningkatkan stamina fisik, akurasi umpan, dan kerja sama tim saat bertanding."
        }
      },
      "Basket": {
        materi: "Teknik dribbling, chest/bounce pass, lay-up, shooting, pola bertahan (man-to-man/zone), dan kerja sama tim.",
        desc: {
          A: "Sangat tangkas dalam dribbling dan shooting, serta mampu membangun koordinasi tim dengan sangat baik.",
          B: "Menguasai teknik dasar bola basket dan menunjukkan perkembangan fisik serta kerja sama yang baik.",
          C: "Cukup menguasai teknik dasar permainan basket dan aktif mengikuti sesi latihan rutin.",
          D: "Perlu melatih kelincahan dribbling, akurasi lemparan, dan kedisiplinan mengikuti latihan."
        }
      },
      "Badminton": {
        materi: "Teknik memegang raket (grip), footwork, servis, pukulan lob, dropshot, smash, dan strategi permainan tunggal/ganda.",
        desc: {
          A: "Sangat lincah dalam footwork, memiliki pukulan akurat, dan konsisten berprestasi dalam latihan.",
          B: "Menguasai teknik dasar pukulan badminton dan aktif berlatih meningkatkan kelincahan permainan.",
          C: "Cukup menguasai servis dan pukulan dasar serta mengikuti program latihan dengan tertib.",
          D: "Perlu bimbingan pada kelincahan langkah kaki (footwork) dan ketepatan pukulan dasar."
        }
      },
      "Voli": {
        materi: "Teknik servis bawah/atas, passing bawah, passing atas, smash, blocking, dan rotasi posisi tim.",
        desc: {
          A: "Sangat menguasai teknik passing, servis, dan smash serta mampu menjaga kekompakan rotasi tim.",
          B: "Terampil melakukan servis dan passing bola voli dengan baik serta aktif dalam latihan tim.",
          C: "Cukup menguasai teknik dasar passing bawah/atas dan mengikuti latihan rutin secara teratur.",
          D: "Perlu melatih kekuatan servis, akurasi passing, dan koordinasi posisi di lapangan."
        }
      },
      "Band": {
        materi: "Penguasaan instrumen musik/vokal, pembacaan progresi akor, penjagaan tempo, dinamika aransemen, dan kekompakan panggung.",
        desc: {
          A: "Sangat musikal, menguasai instrumen/vokal dengan matang, dan harmonis dalam penampilan grup band.",
          B: "Mampu memainkan instrumen/vokal sesuai tempo dan aktif berkolaborasi dalam aransemen lagu.",
          C: "Cukup menguasai teknik dasar instrumen/vokal dan mengikuti latihan studio dengan baik.",
          D: "Perlu meningkatkan kepekaan tempo, penguasaan akor, dan kekompakan bermain bersama grup."
        }
      },
      "Modern Dance": {
        materi: "Olah tubuh, kelenturan, kepekaan ritme musik modern, eksplorasi koreografi, dan sinkronisasi formasi grup.",
        desc: {
          A: "Sangat ekspresif, lincah menguasai koreografi modern, dan kompak menjaga keselarasan formasi.",
          B: "Mampu mengikuti ketukan ritme dan menghafal gerakan koreografi dengan baik dan penuh semangat.",
          C: "Cukup mampu mengikuti gerakan dasar tari modern dan aktif berlatih bersama tim.",
          D: "Perlu melatih kelenturan tubuh, kepercayaan diri, dan ketepatan ritme gerakan."
        }
      },
      "Tari Tradisional": {
        materi: "Wiraga, wirama, wirasa, ragam gerak tari Nusantara, penghayatan karakter tari, dan kekompakan pola lantai.",
        desc: {
          A: "Sangat luwes, menjiwai karakter tari tradisional Nusantara, dan selaras dalam pola lantai.",
          B: "Menguasai ragam gerak dasar tari daerah dengan baik dan aktif melestarikan seni budaya.",
          C: "Cukup menguasai urutan gerak tari tradisional dan mengikuti latihan rutin dengan tertib.",
          D: "Perlu bimbingan dalam keluwesan gerak, ketepatan irama, dan penghayatan ekspresi tari."
        }
      },
      "Silat": {
        materi: "Sikap pasang, kuda-kuda, pola langkah, pukulan, tendangan, tangkisan, jurus tunggal IPSI, dan pengendalian diri.",
        desc: {
          A: "Sangat tangguh, menguasai jurus dan teknik bela diri pencak silat dengan disiplin serta sportif.",
          B: "Menguasai teknik dasar kuda-kuda, tangkisan, dan jurus silat dengan baik dan penuh semangat.",
          C: "Cukup menguasai gerakan dasar pencak silat dan mematuhi etika perguruan selama latihan.",
          D: "Perlu melatih kekuatan kuda-kuda, kelenturan fisik, dan kedisiplinan berlatih jurus."
        }
      },
      "KIR": {
        materi: "Identifikasi masalah ilmiah, metodologi penelitian sederhana, eksperimen terapan, dan penulisan karya tulis ilmiah.",
        desc: {
          A: "Sangat kritis, kreatif merancang eksperimen, dan mampu menyusun karya tulis ilmiah secara sistematis.",
          B: "Mampu melakukan pengamatan ilmiah sederhana dan aktif berdiskusi menyusun laporan penelitian.",
          C: "Cukup memahami langkah dasar metode ilmiah dan berpartisipasi dalam kegiatan kelompok KIR.",
          D: "Perlu bimbingan dalam merumuskan ide penelitian dan menyusun sistematika penulisan ilmiah."
        }
      },
      "Gambar": {
        materi: "Teknik sketsa, perspektif, arsiran cahaya-bayangan, komposisi warna, dan ilustrasi seni rupa dua dimensi.",
        desc: {
          A: "Sangat kreatif, menguasai teknik perspektif dan pewarnaan dengan hasil karya seni rupa yang estetis.",
          B: "Mampu membuat sketsa dan komposisi warna dengan baik serta tekun menyelesaikan karya gambar.",
          C: "Cukup menguasai teknik dasar menggambar dan pewarnaan serta aktif mengikuti latihan berkarya.",
          D: "Perlu melatih ketekunan membuat sketsa dasar, proporsi bentuk, dan perpaduan warna."
        }
      },
      "Hadroh/Marawis": {
        materi: "Teknik pukulan dasar rebana/marawis, variasi ketukan naik-turun, harmonisasi vokal shalawat, dan kekompakan tim.",
        desc: {
          A: "Sangat mahir memainkan ritme hadroh/marawis, harmonis dengan vokal shalawat, dan kompak dalam tim.",
          B: "Menguasai pukulan dasar rebana/marawis dan aktif berlatih menjaga kekompakan irama grup.",
          C: "Cukup menguasai ketukan dasar hadroh/marawis dan mengikuti latihan rutin dengan tertib.",
          D: "Perlu melatih ketepatan tempo pukulan alat dan keselarasan irama bersama anggota grup."
        }
      }
    };

    // LOGO DEFAULT SEKOLAH (SVG EMBLEM SMP BPS&K II JAKARTA)
    const DEFAULT_LOGO_SVG = `
      <svg viewBox="0 0 100 100" class="w-full h-full" xmlns="http://www.w3.org/2000/svg">
        <defs>
          <linearGradient id="shieldGrad" x1="0%" y1="0%" x2="100%" y2="100%">
            <stop offset="0%" stop-color="#1e3a8a" />
            <stop offset="100%" stop-color="#3730a3" />
          </linearGradient>
        </defs>
        <path d="M50 5 L90 20 V52 C90 76 72 91 50 96 C28 91 10 76 10 52 V20 Z" fill="url(#shieldGrad)" stroke="#f59e0b" stroke-width="4"/>
        <circle cx="50" cy="46" r="22" fill="#ffffff" opacity="0.14"/>
        <path d="M32 56 L50 34 L68 56 Z" fill="#fbbf24"/>
        <rect x="36" y="56" width="28" height="6" rx="2" fill="#ffffff"/>
        <text x="50" y="76" font-family="Arial, sans-serif" font-size="11" font-weight="bold" fill="#ffffff" text-anchor="middle">BPS&amp;K II</text>
      </svg>
    `;

    // PENGATURAN DEFAULT KOP SURAT & TTD PEMBINA OSIS
    const DEFAULT_SETTINGS = {
      kop1: "LAPORAN EKSTRAKURIKULER",
      kop2: "SMP BPS&K II JAKARTA",
      kop3: "Tahun Pelajaran 2026 - 2027",
      kop4: "Jalan Bina Karya No. 2 Kompleks Bina Marga I, Duren Sawit",
      ttdDate: "Jakarta, 16 Desember 2026",
      ttdRole: "Pembina OSIS",
      ttdName: "Pembina OSIS SMP BPS&K II Jakarta",
      ttdNip: "",
      paperSize: "A4",
      logoDataUrl: "",
      ttdImageDataUrl: ""
    };

    // HELPER MEMBUAT OBJEK KEANGGOTAAN EKSKUL / OSIS
    function createEnrollmentObj(ekskul, overrides = {}) {
      const pred = overrides.predikat || "B";
      const defaultDesc = DEFAULT_EKSKUL_DATA[ekskul]?.desc?.[pred] || "";
      const obj = {
        ekskul,
        hadir: overrides.hadir !== undefined ? overrides.hadir : 12,
        sakit: overrides.sakit !== undefined ? overrides.sakit : 0,
        izin: overrides.izin !== undefined ? overrides.izin : 0,
        alpa: overrides.alpa !== undefined ? overrides.alpa : 0,
        predikat: pred,
        deskripsi: overrides.deskripsi !== undefined ? overrides.deskripsi : defaultDesc
      };
      if (ekskul === "OSIS") {
        obj.osisScores = overrides.osisScores || {
          disiplin: 90,
          pemimpin: 88,
          tanggungJawab: 90,
          kerjasama: 89
        };
      }
      return obj;
    }

    // DATA CONTOH AWAL SISWA (MULTI-EKSTRAKURIKULER)
    const INITIAL_STUDENTS = [
      {
        id: "st-init-1",
        no: "1",
        name: "Rafi Pratama Putra",
        kelas: "VIII-A",
        enrollments: [
          createEnrollmentObj("OSIS", {
            hadir: 14,
            sakit: 0,
            izin: 0,
            alpa: 0,
            predikat: "A",
            osisScores: { disiplin: 94, pemimpin: 92, tanggungJawab: 95, kerjasama: 93 },
            deskripsi: DEFAULT_EKSKUL_DATA["OSIS"].desc.A
          }),
          createEnrollmentObj("Paskibra", {
            hadir: 13,
            sakit: 1,
            izin: 0,
            alpa: 0,
            predikat: "A",
            deskripsi: DEFAULT_EKSKUL_DATA["Paskibra"].desc.A
          })
        ]
      },
      {
        id: "st-init-2",
        no: "2",
        name: "Nadia Azzahra Putri",
        kelas: "VIII-B",
        enrollments: [
          createEnrollmentObj("OSIS", {
            hadir: 13,
            sakit: 0,
            izin: 1,
            alpa: 0,
            predikat: "A",
            osisScores: { disiplin: 91, pemimpin: 90, tanggungJawab: 92, kerjasama: 91 },
            deskripsi: DEFAULT_EKSKUL_DATA["OSIS"].desc.A
          }),
          createEnrollmentObj("Palang Merah Remaja", {
            hadir: 12,
            sakit: 0,
            izin: 0,
            alpa: 0,
            predikat: "B",
            deskripsi: DEFAULT_EKSKUL_DATA["Palang Merah Remaja"].desc.B
          })
        ]
      },
      {
        id: "st-init-3",
        no: "3",
        name: "Dimas Saputra",
        kelas: "VII-A",
        enrollments: [
          createEnrollmentObj("Pramuka", {
            hadir: 12,
            sakit: 1,
            izin: 0,
            alpa: 0,
            predikat: "B",
            deskripsi: DEFAULT_EKSKUL_DATA["Pramuka"].desc.B
          }),
          createEnrollmentObj("Futsal", {
            hadir: 14,
            sakit: 0,
            izin: 0,
            alpa: 0,
            predikat: "A",
            deskripsi: DEFAULT_EKSKUL_DATA["Futsal"].desc.A
          })
        ]
      }
    ];

    // STATE APLIKASI
    const STORAGE_KEY = "smp_bpsk2_ekskul_osis_v2";
// ... existing code ... -->
