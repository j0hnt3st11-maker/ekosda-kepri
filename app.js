// Dashboard Perekonomian dan Sumber Daya Alam — Provinsi Kepulauan Riau (RPJMD 2025-2029)
// Tempelkan link Publish to Web (CSV) Google Sheets di bawah ini jika ingin otomatis memuat dari Google Drive saat dibuka online:
const GSHEETS_CSV_URL = 'https://docs.google.com/spreadsheets/d/e/2PACX-1vS9PbjDPQTayMoA7bb7lTUo5wW3Nk3e_BSlffDHdJZzhxV81YfsUN9-ZPuj4BJg-BYndfF5GYV10ZRs/pub?gid=0&single=true&output=csv';
const STORAGE_KEY = 'ekosda_kepri_data_v1';
const THEME_KEY = 'ekosda_kepri_theme';

let appData = null;
let currentView = 'overview';
let selectedYear = '2025';
let corrScaleMode = 'raw'; // 'raw' | 'norm'
let corrChartType = 'line'; // 'line' | 'combo'
let sectorGroupMode = 'opd'; // 'opd' | 'urusan'
let editingIndId = null;

let overviewChartInstance = null;
let mainCorrChartInstance = null;
let sparklineInstances = [];

const YEARS = ['2025', '2026', '2027', '2028', '2029'];
const ALL_YEARS = ['2023', '2024', '2025', '2026', '2027', '2028', '2029'];

// ---------- INITIALIZATION ----------
document.addEventListener('DOMContentLoaded', () => {
  initTheme();
  loadData();
  bindEvents();
  populateCorrelationSelectors();
  renderAll();
  if (GSHEETS_CSV_URL) {
    document.getElementById('gsheetsUrlInput').value = GSHEETS_CSV_URL;
    loadFromGoogleSheets(GSHEETS_CSV_URL, true);
  }
  lucide.createIcons();
});

function loadData() {
  localStorage.removeItem(STORAGE_KEY); // Pastikan tidak menyimpan data indikator di drive lokal
  appData = JSON.parse(JSON.stringify(window.EKOSDA_DEFAULT_DATA));
  updateStorageStatus(false);
}

function saveData() {
  // Penyimpanan lokal dinonaktifkan; gunakan Google Sheets di Google Drive sebagai sumber data
  updateStorageStatus(false);
}

function updateStorageStatus(isCloud) {
  const el = document.getElementById('storageStatusText');
  const gsBadge = document.getElementById('gsheetsBadge');
  if (el) {
    el.textContent = isCloud
      ? `Terhubung ke Google Drive (Google Sheets) — ${appData.indicators.length} indikator dimuat langsung dari cloud.`
      : `Menggunakan dataset bawaan RPJMD Kepri 2025–2029 (${appData.indicators.length} indikator, tanpa simpan lokal).`;
  }
  if (gsBadge) {
    gsBadge.textContent = isCloud ? 'Terhubung Cloud' : 'Belum Terhubung';
    gsBadge.className = isCloud
      ? 'text-[10px] font-bold uppercase tracking-wider px-2 py-0.5 rounded-full badge-success'
      : 'text-[10px] font-bold uppercase tracking-wider px-2 py-0.5 rounded-full badge-neutral';
  }
  const badge = document.getElementById('datasetBadge');
  if (badge) badge.textContent = `${appData.indicators.length} Indikator EKOSDA`;
}

function normalizeGoogleSheetsUrl(url) {
  const u = (url || '').trim();
  if (!u) return '';
  if (u.includes('output=csv') || u.includes('tqx=out:csv') || u.includes('format=csv')) return u;
  const match = u.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (match && !u.includes('/d/e/')) {
    return `https://docs.google.com/spreadsheets/d/${match[1]}/gviz/tq?tqx=out:csv`;
  }
  return u;
}

async function loadFromGoogleSheets(rawUrl, silent = false) {
  const csvUrl = normalizeGoogleSheetsUrl(rawUrl);
  if (!csvUrl) {
    if (!silent) showToast('Masukkan link Google Sheets CSV terlebih dahulu.');
    return;
  }
  if (typeof XLSX === 'undefined') {
    showToast('Pustaka pembaca CSV belum termuat. Periksa koneksi internet.');
    return;
  }
  try {
    if (!silent) showToast('Mengambil data dari Google Drive (Google Sheets)...');
    const res = await fetch(csvUrl, { cache: 'no-store' });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const csvText = await res.text();
    const wb = XLSX.read(csvText, { type: 'string' });
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
    let updatedCount = 0;
    rows.forEach((r) => {
      const ind = appData.indicators.find((i) => i.id === r.Kode || i.name === r.Nama_Indikator);
      if (ind) {
        if (r.Realisasi_2025 !== undefined && r.Realisasi_2025 !== '') {
          const v = Number(String(r.Realisasi_2025).replace(',', '.'));
          if (!isNaN(v)) ind.realisasi['2025'] = v;
        }
        if (r.Realisasi_2026 !== undefined && r.Realisasi_2026 !== '') {
          const v = Number(String(r.Realisasi_2026).replace(',', '.'));
          if (!isNaN(v)) ind.realisasi['2026'] = v;
        }
        if (r.Catatan_Kendala !== undefined && String(r.Catatan_Kendala).trim() !== '') {
          ind.notes = String(r.Catatan_Kendala).trim();
        }
        updatedCount++;
      }
    });
    updateStorageStatus(true);
    renderAll();
    showToast(`Berhasil memuat ${updatedCount} indikator dari Google Sheets!`);
  } catch (err) {
    console.error(err);
    updateStorageStatus(false);
    showToast('Gagal memuat Google Sheets. Pastikan sheet sudah di-Publish to Web (CSV).');
  }
}

function resetToDefaultData() {
  localStorage.removeItem(STORAGE_KEY);
  appData = JSON.parse(JSON.stringify(window.EKOSDA_DEFAULT_DATA));
  updateStorageStatus(false);
  populateCorrelationSelectors();
  renderAll();
  showToast('Data dikembalikan ke dataset awal RPJMD Kepri 2025–2029.');
}

// ---------- THEME ----------
function initTheme() {
  const savedTheme = localStorage.getItem(THEME_KEY);
  if (savedTheme === 'dark') {
    document.documentElement.classList.add('dark');
  }
  syncThemeIcons();
}

function toggleTheme() {
  document.documentElement.classList.toggle('dark');
  const isDark = document.documentElement.classList.contains('dark');
  localStorage.setItem(THEME_KEY, isDark ? 'dark' : 'light');
  syncThemeIcons();
  renderChartsOnly();
}

function syncThemeIcons() {
  const isDark = document.documentElement.classList.contains('dark');
  const sun = document.getElementById('themeIconSun');
  const moon = document.getElementById('themeIconMoon');
  if (sun && moon) {
    sun.classList.toggle('hidden', !isDark);
    moon.classList.toggle('hidden', isDark);
  }
}

// ---------- EVENTS ----------
function bindEvents() {
  document.getElementById('themeToggleBtn').addEventListener('click', toggleTheme);

  document.getElementById('aiStandbyBtn').addEventListener('click', () => {
    showToast('Fitur Analisa AI sedang dalam mode Standby (belum diaktifkan).');
  });

  document.getElementById('globalYearSelect').addEventListener('change', (e) => {
    selectedYear = e.target.value;
    document.querySelectorAll('.active-year-label').forEach((el) => {
      el.textContent = selectedYear === 'all' ? '2025–2029' : selectedYear;
    });
    renderAll();
  });

  document.getElementById('mobileViewSelect').addEventListener('change', (e) => {
    switchView(e.target.value);
  });

  document.querySelectorAll('#mainNavTabs .nav-tab').forEach((btn) => {
    btn.addEventListener('click', () => switchView(btn.dataset.view));
  });

  ['corrInd1', 'corrInd2', 'corrInd3'].forEach((id) => {
    document.getElementById(id).addEventListener('change', renderMainCorrelationChart);
  });

  document.getElementById('scaleRawBtn').addEventListener('click', () => {
    corrScaleMode = 'raw';
    syncToggleButtons();
    renderMainCorrelationChart();
  });
  document.getElementById('scaleNormBtn').addEventListener('click', () => {
    corrScaleMode = 'norm';
    syncToggleButtons();
    renderMainCorrelationChart();
  });
  document.getElementById('chartLineBtn').addEventListener('click', () => {
    corrChartType = 'line';
    syncToggleButtons();
    renderMainCorrelationChart();
  });
  document.getElementById('chartComboBtn').addEventListener('click', () => {
    corrChartType = 'combo';
    syncToggleButtons();
    renderMainCorrelationChart();
  });

  document.getElementById('regionMetricSelect').addEventListener('change', renderRegions);

  document.getElementById('matrixSearch').addEventListener('input', renderMatrix);
  document.getElementById('matrixClusterFilter').addEventListener('change', renderMatrix);
  document.getElementById('matrixStatusFilter').addEventListener('change', renderMatrix);

  document.getElementById('groupByOpdBtn').addEventListener('click', () => {
    sectorGroupMode = 'opd';
    syncSectorToggleButtons();
    document.getElementById('sectorDetailPanel').classList.add('hidden');
    renderSectors();
  });
  document.getElementById('groupByUrusanBtn').addEventListener('click', () => {
    sectorGroupMode = 'urusan';
    syncSectorToggleButtons();
    document.getElementById('sectorDetailPanel').classList.add('hidden');
    renderSectors();
  });

  const gsBtn = document.getElementById('connectGsheetsBtn');
  if (gsBtn) {
    gsBtn.addEventListener('click', () => {
      const url = document.getElementById('gsheetsUrlInput').value;
      loadFromGoogleSheets(url, false);
    });
  }

  const uploadEl = document.getElementById('excelUploadInput');
  if (uploadEl && !uploadEl.disabled) {
    uploadEl.addEventListener('change', handleExcelUpload);
  }
}

function syncSectorToggleButtons() {
  const activeCls = 'px-3.5 py-1.5 rounded-lg bg-maritime-900 text-white dark:bg-teal-600 transition';
  const idleCls = 'px-3.5 py-1.5 rounded-lg transition';
  document.getElementById('groupByOpdBtn').className = sectorGroupMode === 'opd' ? activeCls : idleCls;
  document.getElementById('groupByUrusanBtn').className = sectorGroupMode === 'urusan' ? activeCls : idleCls;
}

function syncToggleButtons() {
  const activeCls = 'px-2.5 py-1 rounded-md bg-maritime-900 text-white dark:bg-teal-600 transition';
  const idleCls = 'px-2.5 py-1 rounded-md transition';
  document.getElementById('scaleRawBtn').className = corrScaleMode === 'raw' ? activeCls : idleCls;
  document.getElementById('scaleNormBtn').className = corrScaleMode === 'norm' ? activeCls : idleCls;
  document.getElementById('chartLineBtn').className = corrChartType === 'line' ? activeCls : idleCls;
  document.getElementById('chartComboBtn').className = corrChartType === 'combo' ? activeCls : idleCls;
}

function switchView(viewName) {
  currentView = viewName;
  document.querySelectorAll('.view-section').forEach((sec) => {
    sec.classList.toggle('hidden', sec.id !== `view-${viewName}`);
  });
  document.querySelectorAll('#mainNavTabs .nav-tab').forEach((btn) => {
    const isActive = btn.dataset.view === viewName;
    btn.classList.toggle('bg-white/15', isActive);
    btn.classList.toggle('text-amber-300', isActive);
    btn.classList.toggle('text-slate-200', !isActive);
  });
  const mob = document.getElementById('mobileViewSelect');
  if (mob) mob.value = viewName;
  if (viewName === 'correlation') renderMainCorrelationChart();
  if (viewName === 'overview') renderOverviewChart();
  lucide.createIcons();
}

// ---------- HELPERS ----------
function getActiveTargetYear() {
  return selectedYear === 'all' ? '2025' : selectedYear;
}

function getLatestRealisasi(ind) {
  const yr = getActiveTargetYear();
  if (ind.realisasi && ind.realisasi[yr] !== null && ind.realisasi[yr] !== undefined) {
    return { year: yr, value: ind.realisasi[yr] };
  }
  for (let i = YEARS.length - 1; i >= 0; i--) {
    const y = YEARS[i];
    if (ind.realisasi && ind.realisasi[y] !== null && ind.realisasi[y] !== undefined) {
      return { year: y, value: ind.realisasi[y] };
    }
  }
  return { year: yr, value: null };
}

function evaluateStatus(ind, yr) {
  const t = ind.targets?.[yr];
  const r = ind.realisasi?.[yr];
  if (r === null || r === undefined) {
    return { code: 'belum', label: 'Belum Ada Data', cls: 'badge-neutral' };
  }
  if (!t || t.val === null) {
    return { code: 'tercapai', label: 'Tercatat', cls: 'badge-success' };
  }
  if (t.isRange) {
    if (r >= t.min && r <= t.max) {
      return { code: 'tercapai', label: 'Sesuai Target', cls: 'badge-success' };
    }
    if (ind.polarity === 'lower_better') {
      return r < t.min
        ? { code: 'tercapai', label: 'Lampaui Target', cls: 'badge-success' }
        : { code: 'perhatian', label: 'Di Atas Batas', cls: 'badge-warn' };
    }
    return r > t.max
      ? { code: 'tercapai', label: 'Lampaui Target', cls: 'badge-success' }
      : { code: 'perhatian', label: 'Di Bawah Target', cls: 'badge-warn' };
  }
  if (ind.polarity === 'lower_better') {
    if (r <= t.val) return { code: 'tercapai', label: 'Tercapai', cls: 'badge-success' };
    if (r <= t.val * 1.1) return { code: 'perhatian', label: 'Perlu Perhatian', cls: 'badge-warn' };
    return { code: 'perhatian', label: 'Perlu Perhatian', cls: 'badge-danger' };
  } else {
    if (r >= t.val) return { code: 'tercapai', label: 'Tercapai', cls: 'badge-success' };
    if (r >= t.val * 0.9) return { code: 'perhatian', label: 'On-Track', cls: 'badge-warn' };
    return { code: 'perhatian', label: 'Perlu Perhatian', cls: 'badge-danger' };
  }
}

function fmtNum(val) {
  if (val === null || val === undefined || isNaN(val)) return '—';
  return Number(val).toLocaleString('id-ID', { maximumFractionDigits: 3 });
}

function fmtTarget(tObj) {
  if (!tObj) return '—';
  if (tObj.isRange) return `${fmtNum(tObj.min)} – ${fmtNum(tObj.max)}`;
  if (tObj.val !== null && tObj.val !== undefined) return fmtNum(tObj.val);
  return tObj.raw || '—';
}

function getSeriesValues(ind) {
  return ALL_YEARS.map((y) => {
    if (y === '2023') return ind.baseline2023 ?? null;
    if (y === '2024') return ind.baseline2024 ?? null;
    if (ind.realisasi && ind.realisasi[y] !== null && ind.realisasi[y] !== undefined) {
      return ind.realisasi[y];
    }
    return ind.targets?.[y]?.val ?? null;
  });
}

function normalizeSeries(arr) {
  const nums = arr.filter((v) => v !== null && v !== undefined && !isNaN(v));
  if (nums.length === 0) return arr;
  const min = Math.min(...nums);
  const max = Math.max(...nums);
  if (max === min) return arr.map((v) => (v === null ? null : 50));
  return arr.map((v) => (v === null ? null : Number((((v - min) / (max - min)) * 100).toFixed(2))));
}

function pearsonR(arrA, arrB) {
  const pairs = [];
  for (let i = 0; i < arrA.length; i++) {
    if (arrA[i] !== null && arrB[i] !== null && !isNaN(arrA[i]) && !isNaN(arrB[i])) {
      pairs.push([arrA[i], arrB[i]]);
    }
  }
  if (pairs.length < 3) return null;
  const n = pairs.length;
  const meanA = pairs.reduce((s, p) => s + p[0], 0) / n;
  const meanB = pairs.reduce((s, p) => s + p[1], 0) / n;
  let num = 0, denA = 0, denB = 0;
  for (const [a, b] of pairs) {
    num += (a - meanA) * (b - meanB);
    denA += (a - meanA) ** 2;
    denB += (b - meanB) ** 2;
  }
  const den = Math.sqrt(denA * denB);
  return den === 0 ? null : num / den;
}

// ---------- RENDER ALL ----------
function renderAll() {
  renderKPIs();
  renderOverviewChart();
  renderOverviewSummaryTable();
  renderMainCorrelationChart();
  renderRegions();
  renderMatrix();
  renderSectors();
  switchView(currentView);
}

function renderChartsOnly() {
  renderKPIs();
  renderOverviewChart();
  renderMainCorrelationChart();
}

// ---------- 1. KPI CARDS ----------
function renderKPIs() {
  sparklineInstances.forEach((c) => c.destroy());
  sparklineInstances = [];

  const kpiMatchers = [
    'Laju Pertumbuhan Ekonomi',
    'Produk Domestik Regional Bruto per Kapita',
    'Tingkat Pengangguran Terbuka',
    'Tingkat Inflasi',
    'Indeks Kualitas Lingkungan Hidup',
    'Indeks Ekonomi Biru Indonesia'
  ];

  const kpiItems = kpiMatchers
    .map((m) => appData.indicators.find((i) => i.name.toLowerCase().includes(m.toLowerCase())))
    .filter(Boolean);

  const yr = getActiveTargetYear();
  const grid = document.getElementById('kpiGrid');
  grid.innerHTML = '';

  kpiItems.forEach((ind, idx) => {
    const latest = getLatestRealisasi(ind);
    const displayVal = latest.value !== null ? fmtNum(latest.value) : fmtTarget(ind.targets?.[yr]);
    const isProjected = latest.value === null;
    const status = evaluateStatus(ind, latest.year);
    const targetStr = fmtTarget(ind.targets?.[yr]);
    const sparkId = `kpi-spark-${idx}`;

    const card = document.createElement('div');
    card.className = 'card-surface rounded-2xl p-4 shadow-sm flex flex-col justify-between gap-2.5 hover:shadow-md transition';
    card.innerHTML = `
      <div class="flex items-start justify-between gap-2">
        <span class="text-xs font-bold leading-snug line-clamp-2" style="color: var(--text-secondary);">${ind.name}</span>
        <span class="text-[10px] font-bold px-2 py-0.5 rounded-full shrink-0 ${status.cls}">${isProjected ? 'Target ' + yr : status.label}</span>
      </div>
      <div class="flex items-baseline gap-1.5 tabular-nums">
        <span class="text-2xl font-extrabold tracking-tight">${displayVal}</span>
        <span class="text-xs font-semibold" style="color: var(--text-muted);">${ind.unit}</span>
      </div>
      <div class="flex items-center justify-between gap-2 pt-1">
        <div class="text-[11px]" style="color: var(--text-muted);">
          <div>Target ${yr}: <strong style="color: var(--text-primary);">${targetStr}</strong></div>
          <div>${isProjected ? 'Proyeksi RPJMD' : 'Realisasi ' + latest.year}</div>
        </div>
        <div class="w-20 h-9 shrink-0"><canvas id="${sparkId}"></canvas></div>
      </div>
    `;
    grid.appendChild(card);

    const series = getSeriesValues(ind).filter((v) => v !== null);
    const ctx = document.getElementById(sparkId).getContext('2d');
    const lineColor = ind.cluster === 'SDA' ? '#0F766E' : '#134074';
    const isDark = document.documentElement.classList.contains('dark');
    sparklineInstances.push(
      new Chart(ctx, {
        type: 'line',
        data: {
          labels: series.map((_, i) => i),
          datasets: [{
            data: series,
            borderColor: isDark && lineColor === '#134074' ? '#38BDF8' : lineColor,
            borderWidth: 2,
            pointRadius: 0,
            tension: 0.35,
            fill: false
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: { legend: { display: false }, tooltip: { enabled: false } },
          scales: { x: { display: false }, y: { display: false } }
        }
      })
    );
  });
}

// ---------- 2. OVERVIEW CORRELATION PREVIEW ----------
function renderOverviewChart() {
  if (overviewChartInstance) overviewChartInstance.destroy();
  const indGrowth = appData.indicators.find((i) => i.name.includes('Laju Pertumbuhan Ekonomi'));
  const indIklh = appData.indicators.find((i) => i.name.includes('Indeks Kualitas Lingkungan Hidup'));
  const indPdrb = appData.indicators.find((i) => i.name.includes('PDRB Industri Pengolahan'));

  if (!indGrowth || !indIklh || !indPdrb) return;
  const isDark = document.documentElement.classList.contains('dark');
  const gridColor = isDark ? 'rgba(148,163,184,0.12)' : 'rgba(15,23,42,0.08)';
  const tickColor = isDark ? '#94A3B8' : '#64748B';

  const bandMin = ALL_YEARS.map((y) => indGrowth.targets?.[y]?.min ?? null);
  const bandMax = ALL_YEARS.map((y) => indGrowth.targets?.[y]?.max ?? null);

  const ctx = document.getElementById('overviewCorrelationChart').getContext('2d');
  overviewChartInstance = new Chart(ctx, {
    type: 'line',
    data: {
      labels: ALL_YEARS,
      datasets: [
        {
          label: 'Batas Atas Target Pertumbuhan',
          data: bandMax,
          borderColor: 'transparent',
          backgroundColor: 'rgba(20, 184, 166, 0.14)',
          pointRadius: 0,
          fill: '+1',
          yAxisID: 'y',
          tension: 0.3
        },
        {
          label: 'Batas Bawah Target Pertumbuhan',
          data: bandMin,
          borderColor: 'transparent',
          pointRadius: 0,
          fill: false,
          yAxisID: 'y',
          tension: 0.3
        },
        {
          label: `${indGrowth.name} (${indGrowth.unit})`,
          data: getSeriesValues(indGrowth),
          borderColor: isDark ? '#38BDF8' : '#0B2545',
          backgroundColor: isDark ? '#38BDF8' : '#0B2545',
          borderWidth: 2.5,
          pointRadius: 4,
          tension: 0.3,
          yAxisID: 'y'
        },
        {
          label: `${indPdrb.name} (${indPdrb.unit})`,
          data: getSeriesValues(indPdrb),
          borderColor: '#0F766E',
          backgroundColor: '#0F766E',
          borderWidth: 2.5,
          pointRadius: 4,
          tension: 0.3,
          yAxisID: 'y1'
        },
        {
          label: `${indIklh.name} (${indIklh.unit})`,
          data: getSeriesValues(indIklh),
          borderColor: '#D4AF37',
          backgroundColor: '#D4AF37',
          borderWidth: 2.5,
          borderDash: [5, 4],
          pointRadius: 4,
          tension: 0.3,
          yAxisID: 'y1'
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      interaction: { mode: 'index', intersect: false },
      plugins: {
        legend: {
          labels: {
            color: tickColor,
            filter: (item) => !item.text.includes('Batas')
          }
        }
      },
      scales: {
        x: { grid: { color: gridColor }, ticks: { color: tickColor } },
        y: {
          type: 'linear',
          position: 'left',
          title: { display: true, text: 'Pertumbuhan (%)', color: tickColor },
          grid: { color: gridColor },
          ticks: { color: tickColor }
        },
        y1: {
          type: 'linear',
          position: 'right',
          title: { display: true, text: 'Kontribusi (%) / Indeks IKLH', color: tickColor },
          grid: { drawOnChartArea: false },
          ticks: { color: tickColor }
        }
      }
    }
  });
}

function renderOverviewSummaryTable() {
  const yr = getActiveTargetYear();
  const tbody = document.getElementById('overviewSummaryTable');
  const featured = appData.indicators.slice(0, 8);
  tbody.innerHTML = featured.map((ind) => {
    const st = evaluateStatus(ind, yr);
    const real = ind.realisasi?.[yr];
    return `
      <tr class="hover:bg-slate-500/5 transition">
        <td class="py-2.5 px-3 font-semibold">${ind.name} <span class="text-xs font-normal" style="color: var(--text-muted);">(${ind.unit})</span></td>
        <td class="py-2.5 px-3"><span class="text-[11px] font-semibold px-2 py-0.5 rounded-md subtle-surface">${ind.cluster}</span></td>
        <td class="py-2.5 px-3 text-right tabular-nums">${fmtNum(ind.baseline2024)}</td>
        <td class="py-2.5 px-3 text-right tabular-nums">${fmtTarget(ind.targets?.[yr])}</td>
        <td class="py-2.5 px-3 text-right tabular-nums font-bold">${real !== null && real !== undefined ? fmtNum(real) : '—'}</td>
        <td class="py-2.5 px-3 text-center"><span class="text-[11px] font-semibold px-2.5 py-0.5 rounded-full ${st.cls}">${st.label}</span></td>
      </tr>
    `;
  }).join('');
}

// ---------- 3. MULTI-INDICATOR CORRELATION (2-3 INDICATORS) ----------
function populateCorrelationSelectors() {
  const s1 = document.getElementById('corrInd1');
  const s2 = document.getElementById('corrInd2');
  const s3 = document.getElementById('corrInd3');

  const optionsHtml = appData.indicators
    .map((ind) => `<option value="${ind.id}" class="text-slate-900">[${ind.cluster}] ${ind.name} (${ind.unit})</option>`)
    .join('');

  s1.innerHTML = optionsHtml;
  s2.innerHTML = optionsHtml;
  s3.innerHTML = `<option value="" class="text-slate-900">— Tidak Dipilih (2 Indikator Saja) —</option>` + optionsHtml;

  const findId = (kw) => appData.indicators.find((i) => i.name.toLowerCase().includes(kw))?.id;
  s1.value = findId('laju pertumbuhan ekonomi') || appData.indicators[0]?.id;
  s2.value = findId('ekspor barang dan jasa') || appData.indicators[1]?.id;
  s3.value = findId('indeks kualitas lingkungan hidup') || appData.indicators[2]?.id;
}

function renderMainCorrelationChart() {
  if (mainCorrChartInstance) mainCorrChartInstance.destroy();
  const id1 = document.getElementById('corrInd1').value;
  const id2 = document.getElementById('corrInd2').value;
  const id3 = document.getElementById('corrInd3').value;

  const ind1 = appData.indicators.find((i) => i.id === id1);
  const ind2 = appData.indicators.find((i) => i.id === id2);
  const ind3 = id3 ? appData.indicators.find((i) => i.id === id3) : null;
  if (!ind1 || !ind2) return;

  const isDark = document.documentElement.classList.contains('dark');
  const gridColor = isDark ? 'rgba(148,163,184,0.12)' : 'rgba(15,23,42,0.08)';
  const tickColor = isDark ? '#94A3B8' : '#64748B';

  const raw1 = getSeriesValues(ind1);
  const raw2 = getSeriesValues(ind2);
  const raw3 = ind3 ? getSeriesValues(ind3) : null;

  const d1 = corrScaleMode === 'norm' ? normalizeSeries(raw1) : raw1;
  const d2 = corrScaleMode === 'norm' ? normalizeSeries(raw2) : raw2;
  const d3 = raw3 ? (corrScaleMode === 'norm' ? normalizeSeries(raw3) : raw3) : null;

  const datasets = [
    {
      label: `${ind1.name} (${corrScaleMode === 'norm' ? 'Skala 0–100' : ind1.unit})`,
      data: d1,
      type: corrChartType === 'combo' ? 'bar' : 'line',
      borderColor: isDark ? '#38BDF8' : '#134074',
      backgroundColor: corrChartType === 'combo' ? 'rgba(19, 64, 116, 0.45)' : (isDark ? '#38BDF8' : '#134074'),
      borderWidth: 2.5,
      pointRadius: 4,
      tension: 0.3,
      yAxisID: 'y'
    },
    {
      label: `${ind2.name} (${corrScaleMode === 'norm' ? 'Skala 0–100' : ind2.unit})`,
      data: d2,
      type: 'line',
      borderColor: '#0F766E',
      backgroundColor: '#0F766E',
      borderWidth: 2.5,
      pointRadius: 4,
      tension: 0.3,
      yAxisID: corrScaleMode === 'norm' ? 'y' : 'y1'
    }
  ];

  if (ind3 && d3) {
    datasets.push({
      label: `${ind3.name} (${corrScaleMode === 'norm' ? 'Skala 0–100' : ind3.unit})`,
      data: d3,
      type: 'line',
      borderColor: '#D4AF37',
      backgroundColor: '#D4AF37',
      borderWidth: 2.5,
      borderDash: [6, 4],
      pointRadius: 4,
      tension: 0.3,
      yAxisID: corrScaleMode === 'norm' ? 'y' : 'y1'
    });
  }

  const scales = {
    x: { grid: { color: gridColor }, ticks: { color: tickColor } },
    y: {
      type: 'linear',
      position: 'left',
      title: { display: true, text: corrScaleMode === 'norm' ? 'Indeks Normalisasi (0–100)' : ind1.unit, color: tickColor },
      grid: { color: gridColor },
      ticks: { color: tickColor }
    }
  };
  if (corrScaleMode === 'raw') {
    scales.y1 = {
      type: 'linear',
      position: 'right',
      title: { display: true, text: ind3 ? `${ind2.unit} / ${ind3.unit}` : ind2.unit, color: tickColor },
      grid: { drawOnChartArea: false },
      ticks: { color: tickColor }
    };
  }

  const ctx = document.getElementById('mainCorrelationChart').getContext('2d');
  mainCorrChartInstance = new Chart(ctx, {
    type: 'line',
    data: { labels: ALL_YEARS, datasets },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      interaction: { mode: 'index', intersect: false },
      plugins: { legend: { labels: { color: tickColor } } },
      scales
    }
  });

  // Compute descriptive Pearson r
  const r12 = pearsonR(raw1, raw2);
  const r13 = raw3 ? pearsonR(raw1, raw3) : null;
  const interpret = (r) => {
    if (r === null) return 'Data tahun beririsan belum cukup (<3 titik)';
    const abs = Math.abs(r);
    const dir = r >= 0 ? 'Searah (Positif)' : 'Berlawanan (Negatif)';
    const str = abs >= 0.7 ? 'Kuat' : abs >= 0.4 ? 'Sedang' : 'Lemah';
    return `r = ${r.toFixed(2)} (${dir}, ${str})`;
  };

  document.getElementById('pearsonSummary').innerHTML = `
    <div>• <strong>${ind1.name}</strong> vs <strong>${ind2.name}</strong>: <span class="font-semibold text-teal-600 dark:text-teal-400">${interpret(r12)}</span></div>
    ${ind3 ? `<div>• <strong>${ind1.name}</strong> vs <strong>${ind3.name}</strong>: <span class="font-semibold text-amber-600 dark:text-amber-400">${interpret(r13)}</span></div>` : ''}
  `;
}

// ---------- 4. REGIONS (7 KAB/KOTA) ----------
function renderRegions() {
  const metric = document.getElementById('regionMetricSelect').value;
  const container = document.getElementById('regionBarsContainer');
  const sorted = [...appData.regions].sort((a, b) => b[metric] - a[metric]);
  const maxVal = Math.max(...sorted.map((r) => r[metric]), 1);

  container.innerHTML = sorted.map((r, i) => {
    const pct = Math.min(100, Math.round((r[metric] / maxVal) * 100));
    const barColor = i === 0 ? '#0F766E' : i < 3 ? '#134074' : '#D4AF37';
    return `
      <div class="space-y-1">
        <div class="flex items-center justify-between text-xs">
          <span class="font-bold">${r.name}</span>
          <span class="tabular-nums font-bold">${fmtNum(r[metric])}</span>
        </div>
        <div class="w-full h-2.5 rounded-full subtle-surface overflow-hidden">
          <div class="h-full rounded-full transition-all duration-500" style="width: ${pct}%; background-color: ${barColor};"></div>
        </div>
        <p class="text-[11px] truncate" style="color: var(--text-muted);" title="${r.sector}">${r.sector}</p>
      </div>
    `;
  }).join('');
}

// ---------- 5. MATRIX TARGET VS CAPAIAN ----------
function renderMatrix() {
  const yr = getActiveTargetYear();
  const q = document.getElementById('matrixSearch').value.toLowerCase();
  const cluster = document.getElementById('matrixClusterFilter').value;
  const statusFilter = document.getElementById('matrixStatusFilter').value;

  const filtered = appData.indicators.filter((ind) => {
    if (cluster !== 'all' && ind.cluster !== cluster) return false;
    if (q && !ind.name.toLowerCase().includes(q) && !ind.opd.toLowerCase().includes(q)) return false;
    const st = evaluateStatus(ind, yr);
    if (statusFilter !== 'all' && st.code !== statusFilter) return false;
    return true;
  });

  document.getElementById('matrixCount').textContent = filtered.length;
  const tbody = document.getElementById('matrixTableBody');
  tbody.innerHTML = filtered.map((ind) => {
    const st = evaluateStatus(ind, yr);
    const real = ind.realisasi?.[yr];
    return `
      <tr class="hover:bg-slate-500/5 transition">
        <td class="py-3 px-3">
          <div class="font-semibold">${ind.name}</div>
          <div class="text-[11px]" style="color: var(--text-muted);">${ind.id} • Satuan: ${ind.unit}${ind.notes ? ` • <span class="text-amber-600 dark:text-amber-400">${ind.notes}</span>` : ''}</div>
        </td>
        <td class="py-3 px-3">
          <span class="text-[11px] font-semibold px-2 py-0.5 rounded subtle-surface">${ind.cluster}</span>
          <div class="text-[11px] mt-1" style="color: var(--text-muted);">${ind.opd}</div>
        </td>
        <td class="py-3 px-3 text-right">${fmtNum(ind.baseline2024)}</td>
        <td class="py-3 px-3 text-right font-medium">${fmtTarget(ind.targets?.[yr])}</td>
        <td class="py-3 px-3 text-right font-bold">${real !== null && real !== undefined ? fmtNum(real) : '—'}</td>
        <td class="py-3 px-3 text-center"><span class="text-[11px] font-semibold px-2.5 py-0.5 rounded-full ${st.cls}">${st.label}</span></td>
        <td class="py-3 px-3 text-center">
          <button type="button" disabled title="Tombol Edit dinonaktifkan sementara"
            class="px-2.5 py-1 rounded-lg subtle-surface text-xs font-semibold opacity-45 cursor-not-allowed">Edit</button>
        </td>
      </tr>
    `;
  }).join('');
}

// ---------- 6. SECTORS (PER OPD / PER URUSAN) ----------
function normalizeOpdName(opd) {
  if (!opd) return 'Badan Perencanaan, Penelitian dan Pengembangan Daerah';
  const clean = opd.trim();
  if (/tenaga kerja/i.test(clean) && !/pendidikan/i.test(clean) && !/korpri/i.test(clean)) {
    return 'Dinas Tenaga Kerja Dan Transmigrasi';
  }
  if (/bappeda/i.test(clean) || /perencanaan, penelitian/i.test(clean)) {
    return 'Badan Perencanaan, Penelitian dan Pengembangan Daerah';
  }
  if (/biro perekonomian/i.test(clean)) {
    return 'Biro Perekonomian dan Pembangunan';
  }
  if (/dpmptsp\s*&\s*disperindag/i.test(clean)) {
    return 'Dinas Perindustrian dan Perdagangan';
  }
  if (/dpmptsp/i.test(clean) || /penanaman modal/i.test(clean)) {
    return 'Dinas Penanaman Modal dan PTSP';
  }
  return clean;
}

function renderSectors() {
  const groups = {};
  appData.indicators.forEach((ind) => {
    const key = sectorGroupMode === 'opd' ? normalizeOpdName(ind.opd) : ind.urusanCode;
    if (!groups[key]) {
      groups[key] = {
        key,
        badge: sectorGroupMode === 'opd' ? 'OPD' : ind.urusanCode,
        title: sectorGroupMode === 'opd' ? key : ind.urusanName,
        sub: sectorGroupMode === 'opd' ? new Set() : ind.opd,
        items: []
      };
    }
    if (sectorGroupMode === 'opd') {
      groups[key].sub.add(`${ind.urusanCode} (${ind.cluster})`);
    }
    groups[key].items.push(ind);
  });

  const sorted = Object.values(groups).sort((a, b) => b.items.length - a.items.length);
  const grid = document.getElementById('sectorsGrid');
  grid.innerHTML = sorted.map((g) => {
    const filled = g.items.filter((i) => i.realisasi?.['2025'] !== null && i.realisasi?.['2025'] !== undefined).length;
    const subText = sectorGroupMode === 'opd'
      ? `Urusan: ${Array.from(g.sub).slice(0, 4).join(', ')}${g.sub.size > 4 ? '…' : ''}`
      : g.sub;
    const safeKey = g.key.replace(/\\/g, '\\\\').replace(/'/g, "\\'");
    return `
      <div onclick="showSectorDetail('${safeKey}')" class="card-surface rounded-2xl p-4 shadow-sm cursor-pointer hover:border-teal-500/60 transition space-y-2">
        <div class="flex items-center justify-between gap-2">
          <span class="text-[11px] font-bold px-2 py-0.5 rounded bg-maritime-900 text-amber-300">${g.badge}</span>
          <span class="text-xs font-semibold text-teal-600 dark:text-teal-400">${g.items.length} Indikator</span>
        </div>
        <h3 class="text-sm font-bold leading-snug">${g.title}</h3>
        <p class="text-xs line-clamp-2" style="color: var(--text-muted);">${subText}</p>
        <div class="text-[11px] pt-1" style="color: var(--text-muted);">
          Realisasi 2025 terisi: <strong>${filled}/${g.items.length}</strong> indikator
        </div>
      </div>
    `;
  }).join('');
}

function showSectorDetail(groupKey) {
  const items = appData.indicators.filter((i) =>
    sectorGroupMode === 'opd' ? normalizeOpdName(i.opd) === groupKey : i.urusanCode === groupKey
  );
  if (!items.length) return;
  document.getElementById('sectorDetailTitle').textContent =
    sectorGroupMode === 'opd' ? groupKey : `${items[0].urusanCode} — ${items[0].urusanName}`;
  document.getElementById('sectorDetailSub').textContent =
    sectorGroupMode === 'opd'
      ? `Menampilkan ${items.length} indikator lintas urusan yang diampu oleh OPD ini`
      : `OPD Pengampu: ${items[0].opd} (${items.length} indikator)`;
  document.getElementById('sectorDetailBody').innerHTML = items.map((ind) => `
    <tr>
      <td class="py-2 px-3 font-medium">
        <span class="text-[10px] font-bold px-1.5 py-0.5 rounded subtle-surface mr-1.5">${ind.urusanCode}</span>
        ${ind.name} <span class="text-xs" style="color: var(--text-muted);">(${ind.unit})</span>
      </td>
      <td class="py-2 px-3 text-right">${fmtNum(ind.baseline2024)}</td>
      <td class="py-2 px-3 text-right">${fmtTarget(ind.targets?.['2025'])}</td>
      <td class="py-2 px-3 text-right">${fmtTarget(ind.targets?.['2026'])}</td>
      <td class="py-2 px-3 text-right">${fmtTarget(ind.targets?.['2027'])}</td>
      <td class="py-2 px-3 text-right">${fmtTarget(ind.targets?.['2028'])}</td>
      <td class="py-2 px-3 text-right">${fmtTarget(ind.targets?.['2029'])}</td>
      <td class="py-2 px-3 text-right font-bold text-teal-600 dark:text-teal-400">${fmtNum(ind.realisasi?.['2025'])}</td>
    </tr>
  `).join('');
  const panel = document.getElementById('sectorDetailPanel');
  panel.classList.remove('hidden');
  panel.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
}

// ---------- 7. EDIT MODAL & EXCEL I/O ----------
function openEditModal(id) {
  const ind = appData.indicators.find((i) => i.id === id);
  if (!ind) return;
  editingIndId = id;
  document.getElementById('modalIndId').textContent = `${ind.id} • ${ind.cluster}`;
  document.getElementById('modalIndName').textContent = ind.name;
  document.getElementById('modalIndOpd').textContent = ind.opd;
  document.querySelectorAll('.modal-unit').forEach((el) => (el.textContent = ind.unit));
  document.getElementById('modalReal2025').value = ind.realisasi?.['2025'] ?? '';
  document.getElementById('modalReal2026').value = ind.realisasi?.['2026'] ?? '';
  document.getElementById('modalNotes').value = ind.notes || '';
  const modal = document.getElementById('editModal');
  modal.classList.remove('hidden');
  modal.classList.add('flex');
}

function closeEditModal() {
  const modal = document.getElementById('editModal');
  modal.classList.add('hidden');
  modal.classList.remove('flex');
  editingIndId = null;
}

function saveEditModal() {
  const ind = appData.indicators.find((i) => i.id === editingIndId);
  if (!ind) return;
  const v25 = document.getElementById('modalReal2025').value;
  const v26 = document.getElementById('modalReal2026').value;
  ind.realisasi['2025'] = v25 === '' ? null : Number(v25);
  ind.realisasi['2026'] = v26 === '' ? null : Number(v26);
  ind.notes = document.getElementById('modalNotes').value.trim();
  saveData();
  closeEditModal();
  renderAll();
  showToast(`Indikator ${ind.id} berhasil diperbarui.`);
}

function exportMasterExcel() {
  if (typeof XLSX === 'undefined') {
    showToast('Pustaka Excel (SheetJS) belum termuat. Periksa koneksi internet.');
    return;
  }
  const rows = appData.indicators.map((ind) => ({
    Kode: ind.id,
    Klaster: ind.cluster,
    Urusan: `${ind.urusanCode} - ${ind.urusanName}`,
    OPD_Pengampu: ind.opd,
    Nama_Indikator: ind.name,
    Satuan: ind.unit,
    Baseline_2024: ind.baseline2024 ?? '',
    Target_2025: ind.targets?.['2025']?.raw || '',
    Realisasi_2025: ind.realisasi?.['2025'] ?? '',
    Target_2026: ind.targets?.['2026']?.raw || '',
    Realisasi_2026: ind.realisasi?.['2026'] ?? '',
    Target_2027: ind.targets?.['2027']?.raw || '',
    Target_2028: ind.targets?.['2028']?.raw || '',
    Target_2029: ind.targets?.['2029']?.raw || '',
    Catatan_Kendala: ind.notes || ''
  }));

  const wb = XLSX.utils.book_new();
  const wsMain = XLSX.utils.json_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, wsMain, 'Master_RPJMD');

  const wsReg = XLSX.utils.json_to_sheet(appData.regions);
  XLSX.utils.book_append_sheet(wb, wsReg, 'Profil_KabKota');

  XLSX.writeFile(wb, 'Master_EKOSDA_Kepri_2025_2029.xlsx');
  showToast('Template Master_EKOSDA_Kepri_2025_2029.xlsx berhasil diunduh.');
}

function handleExcelUpload(e) {
  const file = e.target.files[0];
  if (!file || typeof XLSX === 'undefined') return;
  const reader = new FileReader();
  reader.onload = (evt) => {
    try {
      const wb = XLSX.read(evt.target.result, { type: 'array' });
      const sheetName = wb.SheetNames.includes('Master_RPJMD') ? 'Master_RPJMD' : wb.SheetNames[0];
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName]);
      let updatedCount = 0;
      rows.forEach((r) => {
        const ind = appData.indicators.find((i) => i.id === r.Kode || i.name === r.Nama_Indikator);
        if (ind) {
          if (r.Realisasi_2025 !== undefined && r.Realisasi_2025 !== '') {
            ind.realisasi['2025'] = Number(String(r.Realisasi_2025).replace(',', '.'));
          }
          if (r.Realisasi_2026 !== undefined && r.Realisasi_2026 !== '') {
            ind.realisasi['2026'] = Number(String(r.Realisasi_2026).replace(',', '.'));
          }
          if (r.Catatan_Kendala !== undefined) {
            ind.notes = String(r.Catatan_Kendala);
          }
          updatedCount++;
        }
      });
      saveData();
      renderAll();
      showToast(`Berhasil memperbarui ${updatedCount} indikator dari ${file.name}.`);
    } catch (err) {
      showToast('Gagal membaca file Excel. Pastikan format kolom sesuai template.');
    }
    e.target.value = '';
  };
  reader.readAsArrayBuffer(file);
}

function showToast(msg) {
  const el = document.getElementById('toastBanner');
  el.textContent = msg;
  el.classList.remove('hidden');
  setTimeout(() => el.classList.add('hidden'), 3500);
}
