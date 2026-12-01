<!DOCTYPE html>
<html lang="id">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <meta name="csrf-token" content="{{ csrf_token() }}">
    <title>Tabel Data - GasGuard</title>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap" rel="stylesheet">
    <link rel="stylesheet" href="{{ asset('style.css') }}">
    <link rel="icon" type="image/png" href="{{ asset('favicon.png') }}">
    <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
    <script src="{{ asset('gasguard.js') }}"></script>
  <script src="{{ asset('gasstatus.js') }}"></script>
    <script>
  if (localStorage.getItem('gasguard_dark_mode') === 'enabled') {
    document.documentElement.classList.add('dark-mode-active');
  }
</script>
  <style>
    /* Mode gelap: nama operator lebih cerah & tombol Keluar tidak putih */
    .dark-mode-active .sidebar .user-name { color: #F1F5F9 !important; }
    .dark-mode-active .sidebar .btn-logout {
      background-color: #DC2626 !important;
      border-color: #EF4444 !important;
      color: #FFFFFF !important;
    }
    .dark-mode-active .sidebar .btn-logout:hover { background-color: #B91C1C !important; }

    /* Tombol hapus baris */
    .btn-delete-row {
      background: #fef2f2;
      border: 1px solid #fecaca;
      color: #dc2626;
      border-radius: 6px;
      padding: 4px 10px;
      cursor: pointer;
      font-size: 12px;
      font-weight: 500;
      transition: all 0.2s ease;
    }
    .btn-delete-row:hover { background: #fee2e2; }
    .btn-delete-row:disabled { opacity: 0.5; cursor: not-allowed; }
    .dark-mode-active .btn-delete-row {
      background: #DC2626;
      border-color: #EF4444;
      color: #FFFFFF;
    }
    .dark-mode-active .btn-delete-row:hover { background: #B91C1C; }
  </style>
</head>
<body class="dashboard-body">

  <audio id="alertSound" src="https://assets.mixkit.co/active_storage/sfx/2869/2869-preview.mp3" preload="auto"></audio>
  <div id="toastContainer" style="position: fixed; top: 20px; right: 20px; z-index: 10000; display: flex; flex-direction: column; gap: 10px;"></div>

  <div class="dashboard-wrapper">
    <!-- SIDEBAR KIRI -->
    <aside class="sidebar">
      <div class="sidebar-header">
        <div class="brand-logo">
          <img src="{{ asset('favicon.png') }}" alt="Logo GasGuard" class="logo-img">
          <div>
            <strong>Gas<span>Guard</span></strong>
            <small>Monitoring Gas & Analitik</small>
          </div>
        </div>
      </div>

      <nav class="sidebar-menu">
        <a href="{{ route('dashboard') }}" class="nav-item">
          <span class="nav-icon">🏠</span>
          <span>Beranda</span>
        </a>
        <a href="{{ route('data.table') }}" class="nav-item active">
          <span class="nav-icon">📋</span>
          <span>Data Monitoring</span>
        </a>
        <a href="{{ route('excel.view') }}" class="nav-item">
          <span class="nav-icon">📊</span>
          <span>Lembar Kerja</span>
        </a>
        <a href="{{ route('mom.analysis') }}" class="nav-item">
          <span class="nav-icon">📈</span>
          <span>Analisis Bulanan</span>
        </a>
        <a href="{{ route('activity.logs') }}" class="nav-item">
          <span class="nav-icon">⏱️</span>
          <span>Riwayat Sistem</span>
        </a>
        <a href="{{ route('settings') }}" class="nav-item">
          <span class="nav-icon">⚙️</span>
          <span>Pengaturan</span>
        </a>
      </nav>

      <div class="user-profile-section" style="padding: 15px; border-top: 1px solid #e5e7eb; margin-top: auto;">
        <div class="user-info" style="display: flex; align-items: center; gap: 10px; margin-bottom: 12px;">
          <div class="user-avatar" style="width: 36px; height: 36px; background-color: #f3f4f6; border-radius: 50%; display: flex; align-items: center; justify-content: center; font-size: 18px;">
            👤
          </div>
          <div class="user-details" style="display: flex; flex-direction: column;">
            <span class="user-name" style="font-weight: 600; font-size: 14px; color: #1f2937; line-height: 1.2;">Operator ROGM</span>
            <small class="user-role" style="font-size: 12px; color: #6b7280;">Petugas Lapangan</small>
          </div>
        </div>

        <a href="{{ route('logout') }}" class="btn-logout" onclick="return confirm('Apakah Anda yakin ingin keluar dari sistem GasGuard?')" style="display: flex; align-items: center; justify-content: center; gap: 6px; width: 100%; padding: 8px 12px; background-color: #fef2f2; border: 1px solid #fecaca; border-radius: 6px; color: #dc2626; font-size: 13px; font-weight: 500; text-decoration: none; transition: all 0.2s ease;">
          <span>🚪</span>
          <span>Keluar</span>
        </a>
      </div>
    </aside>

    <!-- KONTEN UTAMA -->
    <main class="main-content">
      <header class="topbar">
        <div>
          <h2>Tabel Data Pemantauan</h2>
          <p class="subtitle">Log data metrologi dan parameter operasional gas dari seluruh lokasi aktif.</p>
        </div>
        <div class="topbar-right" style="display: flex; gap: 10px; align-items: center;">
          <button type="button" id="btnRestore" class="btn-export" onclick="restoreHidden()" style="display: none;">
            ↩️ Pulihkan Data (<span id="hiddenCount">0</span>)
          </button>
          <button type="button" id="btnExport" class="btn-export" onclick="exportToExcel()">
            📥 Ekspor CSV / Excel
          </button>
        </div>
      </header>

      <!-- FILTER TOOLBAR -->
      <div class="filter-toolbar" style="display: flex; gap: 12px; align-items: center; margin-bottom: 20px; flex-wrap: wrap;">
        <div class="search-box" style="position: relative; flex: 1; min-width: 250px;">
          <span class="search-icon" style="position: absolute; left: 12px; top: 50%; transform: translateY(-50%); color: #64748b;">🔍</span>
          <input type="text" id="searchInput" placeholder="Cari Tahun atau Bulan..." onkeyup="filterData()" style="width: 100%; padding: 10px 12px 10px 36px; border: 1px solid #cbd5e1; border-radius: 8px; font-size: 0.875rem;">
        </div>

        <select id="statusFilter" class="filter-select" onchange="filterData()" style="padding: 10px 12px; border: 1px solid #cbd5e1; border-radius: 8px; font-size: 0.875rem;">
          <option value="">Semua Status</option>
          <option value="Normal">Normal</option>
          <option value="Bahaya">Bahaya</option>
        </select>
      </div>

      <!-- KARTU TABEL DATA -->
      <section class="dashboard-table-card">
        <div class="table-responsive">
          <table id="monitoringTable" class="custom-table">
            <thead>
              <tr>
                <th style="text-align: center;">No</th>
                <th style="text-align: center;">Tahun</th>
                <th>Bulan</th>
                <th style="text-align: center;">Rata-rata ORF P in (psig)</th>
                <th style="text-align: center;">Min (psig)</th>
                <th style="text-align: center;">Max (psig)</th>
                <th style="text-align: center;">Delta (Max-Min)</th>
                <th style="text-align: center;">Status Operasional</th>
                <th style="text-align: center;">Aksi</th>
              </tr>
            </thead>
            <tbody id="history-table-body">
              <tr>
                <td colspan="9" style="text-align: center; padding: 1.5rem;">Memuat data...</td>
              </tr>
            </tbody>
          </table>
        </div>

        <div class="table-pagination">
          <span class="pagination-info" id="paginationInfo">Menampilkan data...</span>
          <div class="pagination-buttons" id="paginationButtonsContainer"></div>
        </div>
      </section>
    </main>
  </div>

<script>
  const CSRF = document.querySelector('meta[name="csrf-token"]').content;

  async function api(method, path, body) {
    const res = await fetch('/api' + path, {
      method: method,
      headers: {
        'Content-Type': 'application/json',
        'Accept': 'application/json',
        'X-CSRF-TOKEN': CSRF
      },
      body: body ? JSON.stringify(body) : undefined
    });

    let result;
    try {
      result = await res.json();
    } catch (e) {
      throw new Error('Respon server tidak valid (HTTP ' + res.status + ')');
    }

    if (result && result.errors) {
      const first = Object.values(result.errors)[0];
      return { status: 'error', message: Array.isArray(first) ? first[0] : result.message };
    }
    if (!res.ok && !result.status) {
      return { status: 'error', message: result.message || ('HTTP ' + res.status) };
    }
    return result;
  }

  let logsData = [];
  let filteredData = [];
  let currentPage = 1;
  const rowsPerPage = 7;

  document.addEventListener('DOMContentLoaded', () => {
    if (localStorage.getItem('gasguard_dark_mode') === 'enabled') {
      document.body.classList.add('dark-mode-active');
    }

    const savedName = localStorage.getItem('user_name');
    const savedRole = localStorage.getItem('user_role');
    const savedAvatar = localStorage.getItem('user_avatar');

    const sidebarName = document.querySelector('.sidebar .user-name');
    const sidebarRole = document.querySelector('.sidebar .user-role');
    const sidebarAvatar = document.querySelector('.sidebar .user-avatar');

    if (savedName && sidebarName) sidebarName.textContent = savedName;
    if (savedRole && sidebarRole) sidebarRole.textContent = savedRole;
    if (savedAvatar && sidebarAvatar) {
      sidebarAvatar.innerHTML = `<img src="${savedAvatar}" alt="Avatar" style="width:100%; height:100%; border-radius:50%; object-fit:cover;">`;
    }

    loadLogsFromDatabase();
    GG.onVisible(loadLogsFromDatabase);
    GG.onChange(function (s) { if (s === 'history') loadLogsFromDatabase(); }); // data selalu segar saat kembali ke halaman ini
  });

  async function loadLogsFromDatabase() {
    try {
      const result = await api('GET', '/get-history');

      if (result.status === 'success') {
        const hidden = getHidden();
        logsData = result.data.filter(GG.isMonthlyRow).filter(item => !hidden.has(rowKey(item.no, item.tahun, item.bulan))).map(item => ({
          dbId: parseInt(item.id),
          no: item.no,
          tahun: item.tahun,
          bulan: item.bulan,
          rata_rata: parseFloat(item.rata_rata_orf_p_in || 0).toFixed(1),
          min: parseFloat(item.min_psig || 0).toFixed(1),
          max: parseFloat(item.max_psig || 0).toFixed(1),
          delta: parseFloat(item.delta_psig || 0).toFixed(1),
          status: computeStatus(item.rata_rata_orf_p_in, item.min_psig, item.max_psig)
        }));

        logsData.sort((a, b) => a.no - b.no);
        updateRestoreButton();

        // Pertahankan filter pencarian/status yang sedang aktif setelah data dimuat ulang
        const searchVal = document.getElementById('searchInput').value.toLowerCase();
        const statusVal = document.getElementById('statusFilter').value;
        filteredData = logsData.filter(item => {
          const matchSearch = String(item.tahun).toLowerCase().includes(searchVal) ||
                              String(item.bulan).toLowerCase().includes(searchVal);
          const matchStatus = !statusVal || item.status === statusVal;
          return matchSearch && matchStatus;
        });

        renderTable(filteredData);
      } else {
        alert('Gagal memuat data dari database: ' + result.message);
      }
    } catch (error) {
      console.error('Error koneksi API:', error);
      alert('Terjadi kesalahan koneksi ke server.');
    }
  }

  function renderTable(data) {
    const tableBody = document.getElementById('history-table-body');
    const paginationInfo = document.getElementById('paginationInfo');
    const paginationButtonsContainer = document.getElementById('paginationButtonsContainer');

    if (!data || data.length === 0) {
      tableBody.innerHTML = '<tr><td colspan="9" style="text-align:center; padding: 1.5rem;">Data tidak ditemukan.</td></tr>';
      if (paginationInfo) paginationInfo.textContent = 'Menampilkan 0 entri';
      if (paginationButtonsContainer) paginationButtonsContainer.innerHTML = '';
      return;
    }

    const totalPages = Math.ceil(data.length / rowsPerPage);
    if (currentPage > totalPages) currentPage = totalPages;
    if (currentPage < 1) currentPage = 1;

    const startIdx = (currentPage - 1) * rowsPerPage;
    const endIdx = startIdx + rowsPerPage;
    const paginatedItems = data.slice(startIdx, endIdx);

    let rowsHtml = '';
    paginatedItems.forEach(item => {
      const isDanger = item.status === 'Bahaya';
      const statusBadge = isDanger
        ? `<span class="status-pill status-danger" style="background-color: #fee2e2; color: #991b1b; padding: 4px 8px; border-radius: 4px; font-weight: 600;">Bahaya</span>`
        : `<span class="status-pill status-success" style="background-color: #dcfce7; color: #166534; padding: 4px 8px; border-radius: 4px; font-weight: 600;">Normal</span>`;

      rowsHtml += `
        <tr>
          <td style="text-align: center;"><strong>${item.no}</strong></td>
          <td style="text-align: center;">${item.tahun}</td>
          <td>${item.bulan}</td>
          <td style="text-align: center; font-weight: 600;">${item.rata_rata}</td>
          <td style="text-align: center; color: #64748b;">${item.min}</td>
          <td style="text-align: center; color: #64748b;">${item.max}</td>
          <td style="text-align: center;">${item.delta}</td>
          <td style="text-align: center;">${statusBadge}</td>
          <td style="text-align: center;">
            <button type="button" class="btn-delete-row" onclick="deleteRow(${item.no}, '${item.tahun}', '${item.bulan}')">
              🗑️ Hapus
            </button>
          </td>
        </tr>
      `;
    });

    tableBody.innerHTML = rowsHtml;
    if (paginationInfo) {
      paginationInfo.textContent = `Menampilkan ${startIdx + 1}-${Math.min(endIdx, data.length)} dari ${data.length} entri`;
    }

    let buttonsHtml = '';
    buttonsHtml += `<button class="page-btn ${currentPage === 1 ? 'disabled' : ''}" onclick="changePage(${currentPage - 1})">&laquo; Sebelumnya</button>`;

    for (let i = 1; i <= totalPages; i++) {
      buttonsHtml += `<button class="page-btn ${i === currentPage ? 'active' : ''}" onclick="changePage(${i})">${i}</button>`;
    }

    buttonsHtml += `<button class="page-btn ${currentPage === totalPages ? 'disabled' : ''}" onclick="changePage(${currentPage + 1})">Berikutnya &raquo;</button>`;

    if (paginationButtonsContainer) {
      paginationButtonsContainer.innerHTML = buttonsHtml;
    }
  }

  function changePage(page) {
    const totalPages = Math.ceil(filteredData.length / rowsPerPage);
    if (page >= 1 && page <= totalPages) {
      currentPage = page;
      renderTable(filteredData);
    }
  }

  function filterData() {
    const searchVal = document.getElementById('searchInput').value.toLowerCase();
    const statusVal = document.getElementById('statusFilter').value;

    filteredData = logsData.filter(item => {
      const matchSearch = String(item.tahun).toLowerCase().includes(searchVal) || 
                          String(item.bulan).toLowerCase().includes(searchVal);
      const matchStatus = !statusVal || item.status === statusVal;
      return matchSearch && matchStatus;
    });

    currentPage = 1;
    renderTable(filteredData);
  }

  // ===== Hapus dari tampilan Data Monitoring saja =====
  // Data sumber tetap ada di Lembar Kerja / database, sehingga Beranda,
  // Lembar Kerja, dan Analisis Bulanan tidak ikut berubah.
  const HIDDEN_KEY = 'gasguard_monitoring_hidden';

  function rowKey(no, tahun, bulan) {
    return `${no}|${tahun}|${bulan}`;
  }

  function getHidden() {
    try {
      return new Set(JSON.parse(localStorage.getItem(HIDDEN_KEY) || '[]'));
    } catch (e) {
      return new Set();
    }
  }

  function saveHidden(set) {
    localStorage.setItem(HIDDEN_KEY, JSON.stringify([...set]));
  }

  function updateRestoreButton() {
    const n = getHidden().size;
    document.getElementById('hiddenCount').textContent = n;
    document.getElementById('btnRestore').style.display = n > 0 ? '' : 'none';
  }

  function deleteRow(no, tahun, bulan) {
    const label = `${bulan} ${tahun}`;
    if (!confirm(`Hapus data "${label}" dari Data Monitoring?\nData di Lembar Kerja dan halaman lain tidak ikut terhapus.`)) return;

    const hidden = getHidden();
    hidden.add(rowKey(no, tahun, bulan));
    saveHidden(hidden);

    logsData = logsData.filter(item => rowKey(item.no, item.tahun, item.bulan) !== rowKey(no, tahun, bulan));
    filterData();
    updateRestoreButton();

    GG.logActivity({
      category: 'delete',
      category_name: '🗑️ Hapus Data',
      activity_name: 'Hapus Data dari Data Monitoring',
      description: `Operator menghapus data ${label} (No ${no}) dari tampilan Data Monitoring. Data di Lembar Kerja tidak berubah.`,
      meta_info: 'Halaman: Data Monitoring'
    });
  }

  function restoreHidden() {
    const n = getHidden().size;
    if (!n || !confirm(`Tampilkan kembali ${n} data yang sebelumnya dihapus dari Data Monitoring?`)) return;
    localStorage.removeItem(HIDDEN_KEY);
    loadLogsFromDatabase();
  }

  function exportToExcel() {
    if (!filteredData || filteredData.length === 0) {
      alert("Tidak ada data untuk diekspor!");
      return;
    }

    const exportList = filteredData.map(item => ({
      "No": item.no,
      "Tahun": item.tahun,
      "Bulan": item.bulan,
      "Rata-rata ORF P in (psig)": parseFloat(item.rata_rata),
      "Min (psig)": parseFloat(item.min),
      "Max (psig)": parseFloat(item.max),
      "Delta (Max-Min)": parseFloat(item.delta),
      "Status Operasional": item.status
    }));

    const worksheet = XLSX.utils.json_to_sheet(exportList);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Data Monitoring Gas");
    XLSX.writeFile(workbook, `Data_Monitoring_Gas_${new Date().toISOString().slice(0, 10)}.xlsx`);

    GG.logActivity({
      category: 'export',
      category_name: '📊 Ekspor Laporan',
      activity_name: 'Ekspor Data Monitoring',
      description: `Operator mengekspor ${exportList.length} baris Data Monitoring ke Excel.`,
      meta_info: 'Halaman: Data Monitoring'
    });
  }
</script>

</body>
</html>