// ═══════════════════════════════════════════════════════
//  SALES DASHBOARD — MAIN JS
// ═══════════════════════════════════════════════════════

'use strict';

// ── STATE ──────────────────────────────────────────────
const state = {
  rawData: [],
  filteredData: [],
  charts: {},
  currentPage: 1,
  rowsPerPage: 10,
  sortCol: 'Date',
  sortDir: 'desc',
  filters: { dateFrom: '', dateTo: '', region: 'all', category: 'all', salesperson: 'all' },
  searchQuery: '',
};

// ── UTILITY ────────────────────────────────────────────
const fmt = {
  currency: v => '$' + Number(v).toLocaleString('en-US', { minimumFractionDigits: 0, maximumFractionDigits: 0 }),
  number: v => Number(v).toLocaleString('en-US'),
  pct: v => (v >= 0 ? '+' : '') + v.toFixed(1) + '%',
  date: s => { const d = new Date(s); return d.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' }); },
};

function groupBy(arr, key) {
  return arr.reduce((acc, row) => {
    const k = row[key] || 'Unknown';
    if (!acc[k]) acc[k] = [];
    acc[k].push(row);
    return acc;
  }, {});
}

function sumField(arr, key) { return arr.reduce((s, r) => s + (parseFloat(r[key]) || 0), 0); }

// ── CSV / EXCEL PARSER ─────────────────────────────────
function parseCSV(text) {
  const lines = text.trim().split(/\r?\n/);
  const headers = lines[0].split(',').map(h => h.trim().replace(/^"|"$/g, ''));
  return lines.slice(1).map(line => {
    const vals = line.match(/(".*?"|[^,]+)(?=,|$)/g) || [];
    const row = {};
    headers.forEach((h, i) => { row[h] = (vals[i] || '').trim().replace(/^"|"$/g, ''); });
    return row;
  }).filter(r => Object.values(r).some(v => v !== ''));
}

async function parseExcel(buffer) {
  // Use SheetJS via CDN if available
  if (window.XLSX) {
    const wb = XLSX.read(buffer, { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const json = XLSX.utils.sheet_to_json(ws, { raw: false });
    return json.map(row => {
      const cleaned = {};
      Object.keys(row).forEach(k => { cleaned[k.trim()] = String(row[k]).trim(); });
      return cleaned;
    });
  }
  throw new Error('XLSX library not loaded');
}

// ── DATA LOADING ───────────────────────────────────────
async function loadDefaultData() {
  try {
    const res = await fetch('data/sample_data.csv');
    if (!res.ok) throw new Error('fetch failed');
    const text = await res.text();
    return parseCSV(text);
  } catch {
    return generateFallbackData();
  }
}

function generateFallbackData() {
  const products = ['Laptop Pro X','Smart Watch','Office Chair','Wireless Headphones','Standing Desk','Tablet Pro','Ergonomic Mouse','Monitor 4K','Keyboard Mech','Coffee Maker','Air Purifier','Webcam HD'];
  const categories = { 'Laptop Pro X':'Electronics','Smart Watch':'Electronics','Wireless Headphones':'Electronics','Tablet Pro':'Electronics','Monitor 4K':'Electronics','Office Chair':'Furniture','Standing Desk':'Furniture','Ergonomic Mouse':'Accessories','Keyboard Mech':'Accessories','Webcam HD':'Accessories','Coffee Maker':'Appliances','Air Purifier':'Appliances' };
  const regions = ['North','South','East','West'];
  const salespeople = ['Alice Johnson','Bob Smith','Carol White','David Lee'];
  const basePrices = { 'Laptop Pro X':1999,'Smart Watch':499,'Office Chair':399,'Wireless Headphones':299,'Standing Desk':999,'Tablet Pro':799,'Ergonomic Mouse':49,'Monitor 4K':899,'Keyboard Mech':150,'Coffee Maker':199,'Air Purifier':399,'Webcam HD':99 };
  const data = [];
  const start = new Date('2024-01-01');
  for (let i = 0; i < 200; i++) {
    const d = new Date(start); d.setDate(d.getDate() + Math.floor(Math.random() * 180));
    const prod = products[Math.floor(Math.random() * products.length)];
    const units = Math.floor(Math.random() * 50) + 5;
    const price = basePrices[prod];
    const revenue = units * price;
    const cost = revenue * (0.55 + Math.random() * 0.1);
    data.push({ Date: d.toISOString().slice(0, 10), Product: prod, Category: categories[prod], Region: regions[Math.floor(Math.random() * 4)], Units: String(units), Revenue: String(Math.round(revenue)), Cost: String(Math.round(cost)), Salesperson: salespeople[Math.floor(Math.random() * 4)] });
  }
  return data;
}

// ── FILTER & SEARCH ─────────────────────────────────────
function applyFilters() {
  let data = [...state.rawData];
  const { dateFrom, dateTo, region, category, salesperson } = state.filters;
  if (dateFrom) data = data.filter(r => r.Date >= dateFrom);
  if (dateTo) data = data.filter(r => r.Date <= dateTo);
  if (region !== 'all') data = data.filter(r => r.Region === region);
  if (category !== 'all') data = data.filter(r => r.Category === category);
  if (salesperson !== 'all') data = data.filter(r => r.Salesperson === salesperson);
  if (state.searchQuery) {
    const q = state.searchQuery.toLowerCase();
    data = data.filter(r => Object.values(r).some(v => String(v).toLowerCase().includes(q)));
  }
  state.filteredData = data;
  state.currentPage = 1;
  renderAll();
}

// ── POPULATE FILTER OPTIONS ─────────────────────────────
function populateFilters() {
  const regions = [...new Set(state.rawData.map(r => r.Region))].sort();
  const categories = [...new Set(state.rawData.map(r => r.Category))].sort();
  const salespeople = [...new Set(state.rawData.map(r => r.Salesperson))].sort();
  fillSelect('filter-region', regions);
  fillSelect('filter-category', categories);
  fillSelect('filter-salesperson', salespeople);
}

function fillSelect(id, options) {
  const sel = document.getElementById(id);
  if (!sel) return;
  const cur = sel.value;
  sel.innerHTML = '<option value="all">All</option>' + options.map(o => `<option value="${o}">${o}</option>`).join('');
  sel.value = options.includes(cur) ? cur : 'all';
}

// ── KPIs ───────────────────────────────────────────────
function renderKPIs() {
  const data = state.filteredData;
  const totalRevenue = sumField(data, 'Revenue');
  const totalCost = sumField(data, 'Cost');
  const totalProfit = totalRevenue - totalCost;
  const totalUnits = sumField(data, 'Units');
  const totalOrders = data.length;
  const avgOrderValue = totalOrders > 0 ? totalRevenue / totalOrders : 0;

  setKPI('kpi-revenue', fmt.currency(totalRevenue));
  setKPI('kpi-profit', fmt.currency(totalProfit));
  setKPI('kpi-units', fmt.number(totalUnits));
  setKPI('kpi-orders', fmt.number(totalOrders));
  setKPI('kpi-avg-order', fmt.currency(avgOrderValue));
  setKPI('kpi-margin', ((totalProfit / (totalRevenue || 1)) * 100).toFixed(1) + '%');
}

function setKPI(id, val) {
  const el = document.getElementById(id);
  if (el) el.textContent = val;
}

// ── CHARTS ─────────────────────────────────────────────
const CHART_COLORS = ['#00d4ff','#7c3aed','#f59e0b','#10b981','#f43f5e','#a855f7','#06b6d4','#84cc16'];

function chartDefaults() {
  Chart.defaults.color = '#8888aa';
  Chart.defaults.borderColor = '#1e1e35';
  Chart.defaults.font.family = "'JetBrains Mono', monospace";
  Chart.defaults.font.size = 11;
}

function destroyChart(key) {
  if (state.charts[key]) { state.charts[key].destroy(); delete state.charts[key]; }
}

// Revenue Over Time (Line)
function renderRevenueChart() {
  destroyChart('revenue');
  const data = state.filteredData;
  const byMonth = {};
  data.forEach(r => {
    const m = r.Date ? r.Date.slice(0, 7) : '?';
    if (!byMonth[m]) byMonth[m] = { revenue: 0, cost: 0 };
    byMonth[m].revenue += parseFloat(r.Revenue) || 0;
    byMonth[m].cost += parseFloat(r.Cost) || 0;
  });
  const labels = Object.keys(byMonth).sort();
  const revenues = labels.map(m => byMonth[m].revenue);
  const profits = labels.map(m => byMonth[m].revenue - byMonth[m].cost);

  const ctx = document.getElementById('chart-revenue');
  if (!ctx) return;
  state.charts.revenue = new Chart(ctx, {
    type: 'line',
    data: {
      labels: labels.map(l => { const d = new Date(l+'-01'); return d.toLocaleString('default',{month:'short',year:'2-digit'}); }),
      datasets: [
        { label: 'Revenue', data: revenues, borderColor: '#00d4ff', backgroundColor: 'rgba(0,212,255,0.08)', borderWidth: 2, pointBackgroundColor: '#00d4ff', pointRadius: 4, pointHoverRadius: 6, fill: true, tension: 0.4 },
        { label: 'Profit', data: profits, borderColor: '#10b981', backgroundColor: 'rgba(16,185,129,0.06)', borderWidth: 2, pointBackgroundColor: '#10b981', pointRadius: 4, pointHoverRadius: 6, fill: true, tension: 0.4 }
      ]
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      interaction: { mode: 'index', intersect: false },
      plugins: {
        legend: { display: false },
        tooltip: {
          backgroundColor: '#13131f', borderColor: '#3d3d6b', borderWidth: 1,
          callbacks: { label: ctx => ' ' + ctx.dataset.label + ': ' + fmt.currency(ctx.parsed.y) }
        }
      },
      scales: {
        x: { grid: { color: '#1e1e35' } },
        y: { grid: { color: '#1e1e35' }, ticks: { callback: v => '$' + (v/1000).toFixed(0) + 'k' } }
      }
    }
  });
}

// Revenue by Category (Doughnut)
function renderCategoryChart() {
  destroyChart('category');
  const grouped = groupBy(state.filteredData, 'Category');
  const labels = Object.keys(grouped);
  const values = labels.map(k => sumField(grouped[k], 'Revenue'));

  const ctx = document.getElementById('chart-category');
  if (!ctx) return;
  state.charts.category = new Chart(ctx, {
    type: 'doughnut',
    data: {
      labels,
      datasets: [{
        data: values,
        backgroundColor: CHART_COLORS.slice(0, labels.length),
        borderColor: '#0a0a0f',
        borderWidth: 3,
        hoverBorderColor: '#1e1e35',
        hoverOffset: 8
      }]
    },
    options: {
      responsive: true, maintainAspectRatio: false, cutout: '72%',
      plugins: {
        legend: { position: 'bottom', labels: { boxWidth: 10, padding: 16, color: '#8888aa' } },
        tooltip: {
          backgroundColor: '#13131f', borderColor: '#3d3d6b', borderWidth: 1,
          callbacks: { label: ctx => ' ' + ctx.label + ': ' + fmt.currency(ctx.parsed) }
        }
      }
    }
  });
}

// Revenue by Region (Bar)
function renderRegionChart() {
  destroyChart('region');
  const grouped = groupBy(state.filteredData, 'Region');
  const labels = Object.keys(grouped).sort();
  const revenues = labels.map(k => sumField(grouped[k], 'Revenue'));
  const profits = labels.map(k => sumField(grouped[k], 'Revenue') - sumField(grouped[k], 'Cost'));

  const ctx = document.getElementById('chart-region');
  if (!ctx) return;
  state.charts.region = new Chart(ctx, {
    type: 'bar',
    data: {
      labels,
      datasets: [
        { label: 'Revenue', data: revenues, backgroundColor: 'rgba(124,58,237,0.7)', borderRadius: 6, borderSkipped: false },
        { label: 'Profit', data: profits, backgroundColor: 'rgba(16,185,129,0.7)', borderRadius: 6, borderSkipped: false }
      ]
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      interaction: { mode: 'index' },
      plugins: {
        legend: { display: false },
        tooltip: {
          backgroundColor: '#13131f', borderColor: '#3d3d6b', borderWidth: 1,
          callbacks: { label: ctx => ' ' + ctx.dataset.label + ': ' + fmt.currency(ctx.parsed.y) }
        }
      },
      scales: {
        x: { grid: { display: false } },
        y: { grid: { color: '#1e1e35' }, ticks: { callback: v => '$' + (v/1000).toFixed(0) + 'k' } }
      }
    }
  });
}

// Salesperson Performance (Horizontal Bar)
function renderSalespersonChart() {
  destroyChart('salesperson');
  const grouped = groupBy(state.filteredData, 'Salesperson');
  const entries = Object.entries(grouped).map(([name, rows]) => ({ name, revenue: sumField(rows, 'Revenue') })).sort((a, b) => b.revenue - a.revenue);

  const ctx = document.getElementById('chart-salesperson');
  if (!ctx) return;
  state.charts.salesperson = new Chart(ctx, {
    type: 'bar',
    data: {
      labels: entries.map(e => e.name.split(' ')[0]),
      datasets: [{
        label: 'Revenue',
        data: entries.map(e => e.revenue),
        backgroundColor: CHART_COLORS.slice(0, entries.length),
        borderRadius: 6, borderSkipped: false
      }]
    },
    options: {
      indexAxis: 'y',
      responsive: true, maintainAspectRatio: false,
      plugins: {
        legend: { display: false },
        tooltip: {
          backgroundColor: '#13131f', borderColor: '#3d3d6b', borderWidth: 1,
          callbacks: { label: ctx => ' Revenue: ' + fmt.currency(ctx.parsed.x) }
        }
      },
      scales: {
        x: { grid: { color: '#1e1e35' }, ticks: { callback: v => '$' + (v/1000).toFixed(0) + 'k' } },
        y: { grid: { display: false } }
      }
    }
  });
}

// Units by Month (Bar sparkline)
function renderUnitsChart() {
  destroyChart('units');
  const data = state.filteredData;
  const byMonth = {};
  data.forEach(r => {
    const m = r.Date ? r.Date.slice(0, 7) : '?';
    byMonth[m] = (byMonth[m] || 0) + (parseFloat(r.Units) || 0);
  });
  const labels = Object.keys(byMonth).sort();
  const values = labels.map(m => byMonth[m]);

  const ctx = document.getElementById('chart-units');
  if (!ctx) return;
  state.charts.units = new Chart(ctx, {
    type: 'bar',
    data: {
      labels: labels.map(l => { const d = new Date(l+'-01'); return d.toLocaleString('default',{month:'short'}); }),
      datasets: [{ label: 'Units', data: values, backgroundColor: 'rgba(245,158,11,0.5)', borderColor: '#f59e0b', borderWidth: 1, borderRadius: 4, borderSkipped: false }]
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      plugins: { legend: { display: false }, tooltip: { backgroundColor: '#13131f', borderColor: '#3d3d6b', borderWidth: 1 } },
      scales: { x: { grid: { display: false } }, y: { grid: { color: '#1e1e35' } } }
    }
  });
}

// Top Products bars (custom HTML)
function renderTopProducts() {
  const grouped = groupBy(state.filteredData, 'Product');
  const entries = Object.entries(grouped).map(([name, rows]) => ({ name, revenue: sumField(rows, 'Revenue') })).sort((a,b) => b.revenue - a.revenue).slice(0, 8);
  const max = entries[0]?.revenue || 1;
  const colors = ['#00d4ff','#7c3aed','#f59e0b','#10b981','#f43f5e','#a855f7','#06b6d4','#84cc16'];
  const container = document.getElementById('top-products');
  if (!container) return;
  container.innerHTML = entries.map((e, i) => `
    <div class="product-bar">
      <span class="product-name" title="${e.name}">${e.name}</span>
      <div class="product-bar-track">
        <div class="product-bar-fill" style="width:${(e.revenue/max*100).toFixed(1)}%;background:${colors[i%colors.length]}"></div>
      </div>
      <span class="product-value">${fmt.currency(e.revenue)}</span>
    </div>
  `).join('');
}

// ── TABLE ──────────────────────────────────────────────
function sortData() {
  const col = state.sortCol;
  const dir = state.sortDir === 'asc' ? 1 : -1;
  state.filteredData.sort((a, b) => {
    let av = a[col] || '', bv = b[col] || '';
    if (['Revenue','Cost','Units'].includes(col)) { av = parseFloat(av)||0; bv = parseFloat(bv)||0; }
    if (av < bv) return -dir; if (av > bv) return dir; return 0;
  });
}

function renderTable() {
  sortData();
  const data = state.filteredData;
  const total = data.length;
  const pages = Math.ceil(total / state.rowsPerPage) || 1;
  if (state.currentPage > pages) state.currentPage = pages;
  const start = (state.currentPage - 1) * state.rowsPerPage;
  const pageData = data.slice(start, start + state.rowsPerPage);

  const tbody = document.getElementById('table-body');
  if (!tbody) return;

  if (pageData.length === 0) {
    tbody.innerHTML = `<tr><td colspan="8"><div class="empty-state"><div class="empty-icon">📊</div><p>No data matches your filters</p></div></td></tr>`;
  } else {
    tbody.innerHTML = pageData.map(r => {
      const profit = (parseFloat(r.Revenue)||0) - (parseFloat(r.Cost)||0);
      const margin = ((profit / (parseFloat(r.Revenue)||1)) * 100).toFixed(1);
      const catClass = (r.Category||'').toLowerCase().replace(/ /g,'-');
      return `
        <tr>
          <td class="td-mono">${r.Date || ''}</td>
          <td>${r.Product || ''}</td>
          <td><span class="badge badge-${catClass}">${r.Category||''}</span></td>
          <td>${r.Region || ''}</td>
          <td class="td-mono">${fmt.number(r.Units || 0)}</td>
          <td class="td-mono">${fmt.currency(r.Revenue || 0)}</td>
          <td class="${profit >= 0 ? 'profit-positive' : 'profit-negative'}">${fmt.currency(profit)} <span style="opacity:.5">(${margin}%)</span></td>
          <td>${r.Salesperson || ''}</td>
        </tr>
      `;
    }).join('');
  }

  document.getElementById('pagination-info').textContent = `Showing ${start+1}–${Math.min(start+state.rowsPerPage, total)} of ${fmt.number(total)} records`;
  renderPagination(pages);
  updateSortIcons();
}

function renderPagination(pages) {
  const container = document.getElementById('pagination-btns');
  if (!container) return;
  const cur = state.currentPage;
  let btns = `<button class="page-btn" onclick="changePage(${cur-1})" ${cur===1?'disabled':''}>‹</button>`;
  const range = [];
  for (let p = 1; p <= pages; p++) {
    if (p === 1 || p === pages || Math.abs(p - cur) <= 1) range.push(p);
    else if (range[range.length-1] !== '…') range.push('…');
  }
  range.forEach(p => {
    if (p === '…') btns += `<button class="page-btn" disabled>…</button>`;
    else btns += `<button class="page-btn ${p===cur?'active':''}" onclick="changePage(${p})">${p}</button>`;
  });
  btns += `<button class="page-btn" onclick="changePage(${cur+1})" ${cur===pages?'disabled':''}>›</button>`;
  container.innerHTML = btns;
}

window.changePage = p => { state.currentPage = p; renderTable(); };

function updateSortIcons() {
  document.querySelectorAll('thead th[data-sort]').forEach(th => {
    th.classList.remove('sorted');
    const icon = th.querySelector('.sort-icon');
    if (icon) icon.textContent = '↕';
    if (th.dataset.sort === state.sortCol) {
      th.classList.add('sorted');
      if (icon) icon.textContent = state.sortDir === 'asc' ? '↑' : '↓';
    }
  });
}

// ── RENDER ALL ─────────────────────────────────────────
function renderAll() {
  renderKPIs();
  renderRevenueChart();
  renderCategoryChart();
  renderRegionChart();
  renderSalespersonChart();
  renderUnitsChart();
  renderTopProducts();
  renderTable();
  document.getElementById('last-updated').textContent = 'Updated: ' + new Date().toLocaleTimeString();
}

// ── EVENT WIRING ───────────────────────────────────────
function wireEvents() {
  // Filters
  ['filter-region','filter-category','filter-salesperson','filter-date-from','filter-date-to'].forEach(id => {
    const el = document.getElementById(id);
    if (!el) return;
    el.addEventListener('change', () => {
      const key = id.replace('filter-','').replace(/-(.)/g, (_,c) => c.toUpperCase());
      if (key === 'dateFrom' || key === 'dateTo') state.filters[key] = el.value;
      else state.filters[key] = el.value;
      if (id === 'filter-region') state.filters.region = el.value;
      if (id === 'filter-category') state.filters.category = el.value;
      if (id === 'filter-salesperson') state.filters.salesperson = el.value;
      if (id === 'filter-date-from') state.filters.dateFrom = el.value;
      if (id === 'filter-date-to') state.filters.dateTo = el.value;
      applyFilters();
    });
  });

  // Search
  const searchInput = document.getElementById('search-input');
  if (searchInput) {
    let timer;
    searchInput.addEventListener('input', () => {
      clearTimeout(timer);
      timer = setTimeout(() => { state.searchQuery = searchInput.value; applyFilters(); }, 250);
    });
  }

  // Rows per page
  const rowsSel = document.getElementById('rows-per-page');
  if (rowsSel) rowsSel.addEventListener('change', () => { state.rowsPerPage = parseInt(rowsSel.value); state.currentPage = 1; renderTable(); });

  // Sort headers
  document.querySelectorAll('thead th[data-sort]').forEach(th => {
    th.addEventListener('click', () => {
      if (state.sortCol === th.dataset.sort) state.sortDir = state.sortDir === 'asc' ? 'desc' : 'asc';
      else { state.sortCol = th.dataset.sort; state.sortDir = 'asc'; }
      renderTable();
    });
  });

  // File upload
  const fileInput = document.getElementById('file-input');
  if (fileInput) {
    fileInput.addEventListener('change', async e => {
      const file = e.target.files[0];
      if (!file) return;
      showLoading('Parsing ' + file.name + '…');
      try {
        let data;
        if (file.name.endsWith('.csv')) {
          const text = await file.text();
          data = parseCSV(text);
        } else if (file.name.endsWith('.xlsx') || file.name.endsWith('.xls')) {
          const buffer = await file.arrayBuffer();
          data = await parseExcel(new Uint8Array(buffer));
        } else {
          throw new Error('Unsupported file type. Use CSV or XLSX.');
        }
        if (!data || data.length === 0) throw new Error('No data found in file.');
        state.rawData = data;
        state.filteredData = [...data];
        populateFilters();
        renderAll();
        showImportStatus(file.name + ' · ' + fmt.number(data.length) + ' records loaded');
      } catch (err) {
        alert('Error loading file: ' + err.message);
      } finally {
        hideLoading();
        fileInput.value = '';
      }
    });
  }

  // Load sample data button
  const sampleBtn = document.getElementById('btn-sample');
  if (sampleBtn) {
    sampleBtn.addEventListener('click', async () => {
      showLoading('Loading sample data…');
      const data = await loadDefaultData();
      state.rawData = data;
      state.filteredData = [...data];
      populateFilters();
      renderAll();
      showImportStatus('sample_data.csv · ' + fmt.number(data.length) + ' records loaded');
      hideLoading();
    });
  }

  // Reset filters
  const resetBtn = document.getElementById('btn-reset');
  if (resetBtn) {
    resetBtn.addEventListener('click', () => {
      state.filters = { dateFrom:'', dateTo:'', region:'all', category:'all', salesperson:'all' };
      state.searchQuery = '';
      ['filter-region','filter-category','filter-salesperson'].forEach(id => { const el = document.getElementById(id); if (el) el.value = 'all'; });
      ['filter-date-from','filter-date-to'].forEach(id => { const el = document.getElementById(id); if (el) el.value = ''; });
      const si = document.getElementById('search-input'); if (si) si.value = '';
      applyFilters();
    });
  }

  // Export CSV
  const exportBtn = document.getElementById('btn-export');
  if (exportBtn) {
    exportBtn.addEventListener('click', () => {
      if (!state.filteredData.length) return;
      const headers = Object.keys(state.filteredData[0]);
      const rows = [headers.join(','), ...state.filteredData.map(r => headers.map(h => JSON.stringify(r[h]||'')).join(','))];
      const blob = new Blob([rows.join('\n')], { type: 'text/csv' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = 'sales_export_' + new Date().toISOString().slice(0,10) + '.csv';
      a.click();
    });
  }
}

function showImportStatus(msg) {
  const el = document.getElementById('import-status-text');
  if (el) { el.textContent = msg; el.closest('.import-status').style.display = 'flex'; }
}

// ── LOADING ────────────────────────────────────────────
function showLoading(msg) {
  const overlay = document.getElementById('loading-overlay');
  const text = document.getElementById('loading-text');
  const bar = document.getElementById('loading-bar-fill');
  if (text) text.textContent = msg || 'Loading…';
  if (overlay) overlay.classList.remove('hidden');
  if (bar) { bar.style.width = '0'; setTimeout(() => bar.style.width = '70%', 50); }
}

function hideLoading() {
  const overlay = document.getElementById('loading-overlay');
  const bar = document.getElementById('loading-bar-fill');
  if (bar) bar.style.width = '100%';
  setTimeout(() => { if (overlay) overlay.classList.add('hidden'); }, 300);
}

// ── INIT ───────────────────────────────────────────────
async function init() {
  chartDefaults();
  showLoading('Initializing dashboard…');
  wireEvents();
  const data = await loadDefaultData();
  state.rawData = data;
  state.filteredData = [...data];
  populateFilters();
  showImportStatus('sample_data.csv · ' + fmt.number(data.length) + ' records loaded');
  renderAll();
  hideLoading();
}

document.addEventListener('DOMContentLoaded', init);
