let columns = JSON.parse(localStorage.getItem('df_columns')) || [
  'ID',
  'Customer Name',
  'Product / Service',
  'Quantity',
  'Amount',
  'Date'
];

let rows = JSON.parse(localStorage.getItem('df_rows')) || [];
let sortAsc = true;
let barChartInstance = null;
let doughnutChartInstance = null;

function saveState() {
  localStorage.setItem('df_columns', JSON.stringify(columns));
  localStorage.setItem('df_rows', JSON.stringify(rows));
}

function showToast(msg) {
  const toast = document.getElementById('toast');
  toast.textContent = msg;
  toast.classList.add('show');
  setTimeout(() => toast.classList.remove('show'), 3000);
}

// ==================== DARK / LIGHT THEME TOGGLE ====================
const themeToggleBtn = document.getElementById('themeToggleBtn');
themeToggleBtn.addEventListener('click', () => {
  const html = document.documentElement;
  const isDark = html.getAttribute('data-theme') === 'dark';
  html.setAttribute('data-theme', isDark ? 'light' : 'dark');
  themeToggleBtn.innerHTML = isDark
    ? '<i class="fa-solid fa-moon"></i>'
    : '<i class="fa-solid fa-sun"></i>';
});

// ==================== PAGE NAVIGATION ====================
const pageInfo = {
  dashboardPage: { title: 'Dashboard & Excel Overview', sub: 'Import Excel files, edit cells directly, or export reports' },
  addDataPage: { title: 'Add New Data', sub: 'Fields automatically match your current Excel columns' },
  formatPage: { title: 'Custom Excel Format Builder', sub: 'Create columns from scratch or apply business presets' },
  analyticsPage: { title: 'Visual Analytics & Charts', sub: 'Automatic graphs generated from your table data' }
};

function openPage(pageId) {
  document.querySelectorAll('.nav-btn').forEach((b) => b.classList.toggle('active', b.dataset.page === pageId));
  document.querySelectorAll('.page-view').forEach((v) => v.classList.toggle('active', v.id === pageId));
  document.getElementById('pageTitle').textContent = pageInfo[pageId].title;
  document.getElementById('pageSubtitle').textContent = pageInfo[pageId].sub;
  if (pageId === 'analyticsPage') renderCharts();
}

document.querySelectorAll('.nav-btn').forEach((btn) => {
  btn.addEventListener('click', () => openPage(btn.dataset.page));
});

document.getElementById('quickAddBtn').addEventListener('click', () => openPage('addDataPage'));

// ==================== RENDER TABLE & KPI CARDS ====================
function renderAll(searchQuery = '') {
  const head = document.getElementById('tableHead');
  const body = document.getElementById('tableBody');
  const emptyBox = document.getElementById('emptyState');

  head.innerHTML = columns.length
    ? `<tr>
        ${columns.map((c) => `<th onclick="sortByColumn('${c}')">${c} <i class="fa-solid fa-sort"></i></th>`).join('')}
        <th>Action</th>
      </tr>`
    : '';

  const q = searchQuery.toLowerCase();
  const visibleRows = rows.filter((r) =>
    columns.some((c) => String(r[c] ?? '').toLowerCase().includes(q))
  );

  if (visibleRows.length === 0) {
    body.innerHTML = '';
    emptyBox.style.display = 'block';
  } else {
    emptyBox.style.display = 'none';
    body.innerHTML = visibleRows
      .map((row) => {
        const idx = rows.indexOf(row);
        return `
          <tr>
            ${columns
              .map(
                (col) =>
                  `<td contenteditable="true" onblur="updateCell(${idx}, '${col}', this.innerText)">${row[col] ?? ''}</td>`
              )
              .join('')}
            <td>
              <button class="row-del-btn" onclick="deleteRow(${idx})" title="Delete">
                <i class="fa-solid fa-trash"></i>
              </button>
            </td>
          </tr>
        `;
      })
      .join('');
  }

  // Update KPI Stats
  document.getElementById('statTotalRows').textContent = rows.length;
  document.getElementById('statTotalCols').textContent = columns.length;

  const numCol = columns.find((c) => /amount|total|price|sales|revenue|qty|salary/i.test(c));
  let totalSum = 0;
  if (numCol) {
    rows.forEach((r) => {
      const val = parseFloat(String(r[numCol]).replace(/[^0-9.-]+/g, ''));
      if (!isNaN(val)) totalSum += val;
    });
  }
  const avgVal = rows.length ? Math.round(totalSum / rows.length) : 0;
  document.getElementById('statNumericSum').textContent = '₹' + totalSum.toLocaleString('en-IN');
  document.getElementById('statAvgValue').textContent = '₹' + avgVal.toLocaleString('en-IN');

  renderDynamicForm();
  renderColumnTags();
}

// Inline Double-Click / Blur Cell Edit
window.updateCell = function (rowIndex, colName, newValue) {
  rows[rowIndex][colName] = newValue.trim();
  saveState();
  renderAll(document.getElementById('searchInput').value);
};

// Column Sorting
window.sortByColumn = function (colName) {
  sortAsc = !sortAsc;
  rows.sort((a, b) => {
    const valA = String(a[colName] ?? '');
    const valB = String(b[colName] ?? '');
    return sortAsc
      ? valA.localeCompare(valB, undefined, { numeric: true })
      : valB.localeCompare(valA, undefined, { numeric: true });
  });
  renderAll(document.getElementById('searchInput').value);
};

window.deleteRow = function (idx) {
  rows.splice(idx, 1);
  saveState();
  renderAll(document.getElementById('searchInput').value);
  showToast('Row deleted.');
};

// ==================== EXCEL FILE UPLOAD ====================
const uploadZone = document.getElementById('uploadZone');
const excelInput = document.getElementById('excelFileInput');

uploadZone.addEventListener('click', () => excelInput.click());
uploadZone.addEventListener('dragover', (e) => { e.preventDefault(); uploadZone.classList.add('dragover'); });
uploadZone.addEventListener('dragleave', () => uploadZone.classList.remove('dragover'));
uploadZone.addEventListener('drop', (e) => {
  e.preventDefault();
  uploadZone.classList.remove('dragover');
  if (e.dataTransfer.files.length) parseExcel(e.dataTransfer.files[0]);
});
excelInput.addEventListener('change', (e) => {
  if (e.target.files.length) parseExcel(e.target.files[0]);
});

function parseExcel(file) {
  const reader = new FileReader();
  reader.onload = (e) => {
    const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const data = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    if (!data.length) return showToast('Excel sheet is empty!');
    columns = Object.keys(data[0]);
    rows = data;
    saveState();
    renderAll();
    showToast(`Imported ${rows.length} rows & ${columns.length} columns!`);
  };
  reader.readAsArrayBuffer(file);
}

// ==================== ADD NEW DATA FORM ====================
function renderDynamicForm() {
  document.getElementById('dynamicFieldsContainer').innerHTML = columns
    .map(
      (col) => `
      <div class="field-group">
        <label>${col}</label>
        <input type="text" name="${col}" placeholder="Enter ${col}" required />
      </div>`
    )
    .join('');
}

document.getElementById('dynamicEntryForm').addEventListener('submit', (e) => {
  e.preventDefault();
  const fd = new FormData(e.target);
  const entry = {};
  columns.forEach((col) => (entry[col] = fd.get(col).trim()));
  rows.unshift(entry);
  saveState();
  e.target.reset();
  renderAll();
  openPage('dashboardPage');
  showToast('New record added!');
});

// ==================== CUSTOM FORMAT & PRESETS ====================
const presets = {
  sales: ['Invoice No', 'Client Name', 'Item Description', 'Qty', 'Amount', 'Status'],
  inventory: ['SKU Code', 'Product Name', 'Category', 'Stock Qty', 'Unit Price', 'Supplier'],
  crm: ['Lead ID', 'Contact Person', 'Company', 'Phone', 'Deal Value', 'Stage']
};

document.querySelectorAll('.preset-chip').forEach((chip) => {
  chip.addEventListener('click', () => {
    columns = [...presets[chip.dataset.preset]];
    rows = [];
    saveState();
    renderAll();
    showToast(`Applied "${chip.textContent}" format!`);
  });
});

function renderColumnTags() {
  document.getElementById('columnsList').innerHTML = columns
    .map(
      (col, i) => `
      <div class="col-pill">
        <span>${col}</span>
        <button type="button" onclick="removeCol(${i})"><i class="fa-solid fa-xmark"></i></button>
      </div>`
    )
    .join('');
}

document.getElementById('addColumnBtn').addEventListener('click', () => {
  const inp = document.getElementById('newColumnName');
  const name = inp.value.trim();
  if (!name || columns.includes(name)) return;
  columns.push(name);
  rows.forEach((r) => (r[name] = ''));
  inp.value = '';
  saveState();
  renderAll();
  showToast(`Added column "${name}"`);
});

window.removeCol = function (i) {
  if (columns.length <= 1) return showToast('Keep at least 1 column.');
  const rem = columns.splice(i, 1)[0];
  rows.forEach((r) => delete r[rem]);
  saveState();
  renderAll();
};

// ==================== LIVE CHARTS ====================
function renderCharts() {
  const labelCol = columns.find((c) => /name|product|item|category|client|company/i.test(c)) || columns[0];
  const valCol = columns.find((c) => /amount|total|price|sales|qty|value/i.test(c)) || columns[columns.length - 1];

  const labels = rows.slice(0, 8).map((r) => r[labelCol] || 'Item');
  const values = rows.slice(0, 8).map((r) => parseFloat(String(r[valCol]).replace(/[^0-9.-]+/g, '')) || 0);

  if (barChartInstance) barChartInstance.destroy();
  if (doughnutChartInstance) doughnutChartInstance.destroy();

  const colors = ['#3b82f6', '#8b5cf6', '#10b981', '#f59e0b', '#ec4899', '#06b6d4', '#6366f1', '#14b8a6'];

  barChartInstance = new Chart(document.getElementById('barChartCanvas'), {
    type: 'bar',
    data: {
      labels,
      datasets: [{ label: valCol, data: values, backgroundColor: colors, borderRadius: 8 }]
    },
    options: { responsive: true, plugins: { legend: { display: false } } }
  });

  doughnutChartInstance = new Chart(document.getElementById('doughnutChartCanvas'), {
    type: 'doughnut',
    data: {
      labels,
      datasets: [{ data: values, backgroundColor: colors, borderWidth: 0 }]
    },
    options: { responsive: true }
  });
}

// ==================== DEMO DATA, EXPORT, PRINT & CLEAR ====================
document.getElementById('loadDemoDataBtn').addEventListener('click', () => {
  columns = ['ID', 'Customer Name', 'Product / Service', 'Quantity', 'Amount', 'Date'];
  rows = [
    { ID: '101', 'Customer Name': 'Aarav Traders', 'Product / Service': 'Safety Kit Pro', Quantity: '10', Amount: '25000', Date: '2026-12-08' },
    { ID: '102', 'Customer Name': 'Mehta Corp', 'Product / Service': 'Fire Extinguisher', Quantity: '6', Amount: '14400', Date: '2026-12-08' },
    { ID: '103', 'Customer Name': 'Skyline Infra', 'Product / Service': 'Helmet & Vest Pack', Quantity: '20', Amount: '18000', Date: '2026-12-07' },
    { ID: '104', 'Customer Name': 'Nexus Tech', 'Product / Service': 'First Aid Station', Quantity: '4', Amount: '9600', Date: '2026-12-06' }
  ];
  saveState();
  renderAll();
  showToast('Demo data loaded!');
});

document.getElementById('exportExcelBtn').addEventListener('click', () => {
  if (!rows.length) return showToast('No data to export!');
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'DataFlow_Report');
  XLSX.writeFile(wb, 'DataFlow_Export.xlsx');
  showToast('Excel exported successfully!');
});

document.getElementById('downloadSampleBtn').addEventListener('click', () => {
  const sample = [
    { ID: 101, 'Customer Name': 'Rohan Shah', City: 'Vadodara', Amount: 18500, Status: 'Paid' },
    { ID: 102, 'Customer Name': 'Kavita Joshi', City: 'Surat', Amount: 24000, Status: 'Pending' }
  ];
  const ws = XLSX.utils.json_to_sheet(sample);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Template');
  XLSX.writeFile(wb, 'Sample_Excel_Format.xlsx');
  showToast('Sample template downloaded!');
});

document.getElementById('printReportBtn').addEventListener('click', () => window.print());

document.getElementById('clearAllBtn').addEventListener('click', () => {
  if (confirm('Clear all table rows?')) {
    rows = [];
    saveState();
    renderAll();
    showToast('All records cleared.');
  }
});

document.getElementById('searchInput').addEventListener('input', (e) => renderAll(e.target.value));

renderAll();