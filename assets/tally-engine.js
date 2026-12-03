/* Shared Tally Excel/CSV Parser & Dashboard Engine */
window.TallyEngine = (() => {
  const inrFormatter = new Intl.NumberFormat('en-IN', {
    style: 'currency',
    currency: 'INR',
    maximumFractionDigits: 2
  });

  const numFormatter = new Intl.NumberFormat('en-IN', {
    maximumFractionDigits: 2
  });

  function formatINR(val) {
    if (val === null || val === undefined || isNaN(val)) return '₹0.00';
    return inrFormatter.format(val);
  }

  function formatNum(val) {
    if (val === null || val === undefined || isNaN(val)) return '0';
    return numFormatter.format(val);
  }

  function parseAmount(raw) {
    if (typeof raw === 'number') return { value: raw, side: raw < 0 ? 'Cr' : 'Dr' };
    if (!raw) return { value: 0, side: '' };
    const str = String(raw).trim();
    let side = '';
    if (/dr/i.test(str)) side = 'Dr';
    else if (/cr/i.test(str)) side = 'Cr';
    const isNeg = /^\(.*\)$/.test(str) || str.startsWith('-');
    const cleaned = str.replace(/[^0-9.]/g, '');
    let num = parseFloat(cleaned);
    if (isNaN(num)) num = 0;
    if (isNeg && num > 0) num = -num;
    return { value: Math.abs(num), signed: isNeg ? -num : num, side };
  }

  function parseQuantity(raw) {
    if (typeof raw === 'number') return { qty: raw, unit: '' };
    if (!raw) return { qty: 0, unit: '' };
    const str = String(raw).trim();
    const match = str.match(/^(-?[0-9,]+(?:\.[0-9]+)?)\s*(.*)$/);
    if (!match) return { qty: 0, unit: str };
    const qty = parseFloat(match[1].replace(/,/g, '')) || 0;
    return { qty, unit: (match[2] || '').trim() };
  }

  function parseTallyDate(raw) {
    if (!raw) return null;
    if (raw instanceof Date && !isNaN(raw)) return raw;
    if (typeof raw === 'number' && raw > 20000 && raw < 80000) {
      // Excel serial date
      const utcDays = Math.floor(raw - 25569);
      return new Date(utcDays * 86400 * 1000);
    }
    const str = String(raw).trim();
    // Formats like 12-Nov-2026 or 12-11-2026 or 2026-11-12
    const months = { jan:0, feb:1, mar:2, apr:3, may:4, jun:5, jul:6, aug:7, sep:8, oct:9, nov:10, dec:11 };
    const dmyText = str.match(/^(\d{1,2})[-\/\s]([A-Za-z]{3,9})[-\/\s](\d{2,4})$/);
    if (dmyText) {
      const d = parseInt(dmyText[1], 10);
      const m = months[dmyText[2].slice(0, 3).toLowerCase()];
      let y = parseInt(dmyText[3], 10);
      if (y < 100) y += 2000;
      if (m !== undefined) return new Date(y, m, d);
    }
    const dmyNum = str.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{2,4})$/);
    if (dmyNum) {
      const d = parseInt(dmyNum[1], 10);
      const m = parseInt(dmyNum[2], 10) - 1;
      let y = parseInt(dmyNum[3], 10);
      if (y < 100) y += 2000;
      return new Date(y, m, d);
    }
    const parsed = new Date(str);
    return isNaN(parsed) ? null : parsed;
  }

  function formatDate(d) {
    if (!d) return '-';
    return d.toLocaleDateString('en-IN', { day: '2-digit', month: 'short', year: 'numeric' });
  }

  function daysOverdue(dueDate, refDate = new Date()) {
    if (!dueDate) return null;
    const diff = Math.floor((refDate - dueDate) / (1000 * 60 * 60 * 24));
    return diff;
  }

  function detectHeaderRow(aoa, keywords) {
    let bestRow = 0;
    let bestScore = -1;
    const limit = Math.min(aoa.length, 25);
    for (let i = 0; i < limit; i++) {
      const row = aoa[i] || [];
      const nonEmpty = row.filter(c => String(c || '').trim() !== '');
      if (nonEmpty.length < 2) continue;
      let score = nonEmpty.length * 0.5;
      const joined = nonEmpty.map(c => String(c).toLowerCase()).join(' | ');
      for (const kw of keywords) {
        if (joined.includes(kw)) score += 3;
      }
      if (score > bestScore) {
        bestScore = score;
        bestRow = i;
      }
    }
    return bestRow;
  }

  function findCol(headers, candidates) {
    const lower = headers.map(h => String(h || '').trim().toLowerCase());
    for (const c of candidates) {
      const exact = lower.findIndex(h => h === c);
      if (exact !== -1) return exact;
    }
    for (const c of candidates) {
      const partial = lower.findIndex(h => h.includes(c));
      if (partial !== -1) return partial;
    }
    return -1;
  }

  function isSummaryRow(cells) {
    const text = cells.map(c => String(c || '').trim().toLowerCase()).join(' ');
    return /(grand total|sub total|subtotal|total)/.test(text);
  }

  function exportCSV(filename, headers, rows) {
    const escape = (val) => {
      const s = String(val ?? '');
      if (/[",
]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
      return s;
    };
    const csv = [headers.map(escape).join(',')]
      .concat(rows.map(r => r.map(escape).join(',')))
      .join('
');
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.click();
    URL.revokeObjectURL(url);
  }

  function initDashboard(config) {
    const state = {
      workbook: null,
      rawAoa: [],
      headerRowIdx: 0,
      records: [],
      filtered: [],
      sortKey: config.defaultSortKey || '',
      sortDir: config.defaultSortDir || 'desc',
      page: 1,
      pageSize: 25
    };

    const elFile = document.getElementById('fileInput');
    const elDrop = document.getElementById('uploadBar');
    const elSheet = document.getElementById('sheetSelect');
    const elHeaderRow = document.getElementById('headerRowInput');
    const elSearch = document.getElementById('searchInput');
    const elFilter = document.getElementById('primaryFilter');
    const elSampleBtn = document.getElementById('loadSampleBtn');
    const elExportBtn = document.getElementById('exportCsvBtn');
    const elMeta = document.getElementById('metaBanner');

    function processSheet(sheetName, forcedHeaderIdx = null) {
      const sheet = state.workbook.Sheets[sheetName];
      const aoa = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
      state.rawAoa = aoa;
      const detected = forcedHeaderIdx !== null
        ? forcedHeaderIdx
        : detectHeaderRow(aoa, config.headerKeywords);
      state.headerRowIdx = detected;
      if (elHeaderRow) elHeaderRow.value = detected + 1;

      const bannerLines = aoa.slice(0, detected)
        .map(r => r.map(c => String(c || '').trim()).filter(Boolean).join(' • '))
        .filter(Boolean);
      if (elMeta) {
        elMeta.innerHTML = bannerLines.length
          ? `<span><strong>Report Info:</strong> ${bannerLines.slice(0, 3).join(' | ')}</span>`
          : '';
      }

      const headers = (aoa[detected] || []).map(h => String(h || '').trim());
      const dataRows = aoa.slice(detected + 1).filter(r => r.some(c => String(c || '').trim() !== ''));
      state.records = config.mapRows(headers, dataRows, {
        parseAmount, parseQuantity, parseTallyDate, formatDate, daysOverdue, findCol, isSummaryRow
      });

      populateFilterOptions();
      applyFiltersAndRender();
    }

    function populateFilterOptions() {
      if (!elFilter || !config.getFilterOptions) return;
      const current = elFilter.value;
      const opts = config.getFilterOptions(state.records);
      elFilter.innerHTML = opts.map(o => `<option value="${o.value}">${o.label}</option>`).join('');
      if (opts.some(o => o.value === current)) elFilter.value = current;
    }

    function applyFiltersAndRender() {
      const q = (elSearch ? elSearch.value : '').trim().toLowerCase();
      const filterVal = elFilter ? elFilter.value : 'all';

      let list = state.records.filter(rec => {
        if (config.filterRecord && !config.filterRecord(rec, filterVal)) return false;
        if (!q) return true;
        return config.searchFields(rec).some(val => String(val || '').toLowerCase().includes(q));
      });

      if (state.sortKey) {
        const dir = state.sortDir === 'asc' ? 1 : -1;
        list.sort((a, b) => {
          const va = a[state.sortKey];
          const vb = b[state.sortKey];
          if (typeof va === 'number' && typeof vb === 'number') return (va - vb) * dir;
          if (va instanceof Date && vb instanceof Date) return (va - vb) * dir;
          return String(va || '').localeCompare(String(vb || '')) * dir;
        });
      }

      state.filtered = list;
      state.page = 1;
      config.renderKPIs(list, state.records, { formatINR, formatNum });
      renderTable();
    }

    function renderTable() {
      const tbody = document.getElementById('tableBody');
      const countEl = document.getElementById('rowCount');
      const pageInfo = document.getElementById('pageInfo');
      const total = state.filtered.length;
      const totalPages = Math.max(1, Math.ceil(total / state.pageSize));
      if (state.page > totalPages) state.page = totalPages;

      const start = (state.page - 1) * state.pageSize;
      const slice = state.filtered.slice(start, start + state.pageSize);

      if (countEl) countEl.textContent = `Showing ${slice.length} of ${total} records`;
      if (pageInfo) pageInfo.textContent = `Page ${state.page} of ${totalPages}`;

      if (!slice.length) {
        tbody.innerHTML = `<tr><td colspan="${config.colCount}" class="empty-state">No records match the current filter or no Tally file has been loaded yet.</td></tr>`;
        return;
      }

      tbody.innerHTML = slice.map(rec => config.renderRow(rec, { formatINR, formatNum, formatDate })).join('');
    }

    function loadWorkbook(wb) {
      state.workbook = wb;
      if (elSheet) {
        elSheet.innerHTML = wb.SheetNames.map(n => `<option value="${n}">${n}</option>`).join('');
      }
      processSheet(wb.SheetNames[0], null);
    }

    async function handleFile(file) {
      if (!file) return;
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array', cellDates: true });
      loadWorkbook(wb);
    }

    if (elFile) elFile.addEventListener('change', e => handleFile(e.target.files[0]));
    if (elDrop) {
      elDrop.addEventListener('dragover', e => { e.preventDefault(); elDrop.classList.add('dragover'); });
      elDrop.addEventListener('dragleave', () => elDrop.classList.remove('dragover'));
      elDrop.addEventListener('drop', e => {
        e.preventDefault();
        elDrop.classList.remove('dragover');
        if (e.dataTransfer.files[0]) handleFile(e.dataTransfer.files[0]);
      });
    }

    if (elSheet) elSheet.addEventListener('change', () => processSheet(elSheet.value, null));
    if (elHeaderRow) {
      elHeaderRow.addEventListener('change', () => {
        const val = Math.max(1, parseInt(elHeaderRow.value, 10) || 1) - 1;
        if (state.workbook) processSheet(elSheet.value, val);
      });
    }

    if (elSearch) elSearch.addEventListener('input', applyFiltersAndRender);
    if (elFilter) elFilter.addEventListener('change', applyFiltersAndRender);

    document.querySelectorAll('thead th[data-sort]').forEach(th => {
      th.addEventListener('click', () => {
        const key = th.getAttribute('data-sort');
        if (state.sortKey === key) {
          state.sortDir = state.sortDir === 'asc' ? 'desc' : 'asc';
        } else {
          state.sortKey = key;
          state.sortDir = th.classList.contains('num') ? 'desc' : 'asc';
        }
        applyFiltersAndRender();
      });
    });

    const prevBtn = document.getElementById('prevPage');
    const nextBtn = document.getElementById('nextPage');
    if (prevBtn) prevBtn.addEventListener('click', () => { if (state.page > 1) { state.page--; renderTable(); } });
    if (nextBtn) nextBtn.addEventListener('click', () => {
      const totalPages = Math.max(1, Math.ceil(state.filtered.length / state.pageSize));
      if (state.page < totalPages) { state.page++; renderTable(); }
    });

    if (elExportBtn) {
      elExportBtn.addEventListener('click', () => {
        const exp = config.getExportData(state.filtered);
        exportCSV(config.exportFilename, exp.headers, exp.rows);
      });
    }

    if (elSampleBtn) {
      elSampleBtn.addEventListener('click', () => {
        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.aoa_to_sheet(config.sampleAOA);
        XLSX.utils.book_append_sheet(wb, ws, config.sampleSheetName || 'Tally Export');
        loadWorkbook(wb);
      });
    }

    // Load sample data initially so pages render immediately on GitHub Pages
    if (config.autoLoadSample !== false && elSampleBtn) {
      elSampleBtn.click();
    }
  }

  return { initDashboard };
})();
