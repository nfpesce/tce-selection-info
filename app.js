// =============================================================================
// Top Choice Express Selection Info - Main Application
// =============================================================================

const EXCEL_FILE = 'GeoAnalysis_flattened.xlsx';
const PAGE_SIZE = 50;
const GEOS = ['BR', 'LA-S', 'US', 'CA', 'AE', 'GB', 'AU', 'IN'];

// Desired column order (by system short name)
const COLUMN_ORDER = [
  'SR630 V4 3Y', 'SR650 V4 3Y',
  'SR630 V3 3Y', 'SR650 V3 3Y',
  'SR250 V3 3Y',
  'SR635 V3 3Y', 'SR645 V3 3Y', 'SR655 V3 3Y', 'SR665 V3 3Y',
  'ST45 3Y', 'ST250 V3 3Y', 'ST50 V3 3Y',
  'DB610s 8x16Gb', 'DB710s 8x32GB',
  'DE120S Expansion LFF',
  'DE2000H 2U12 LFF', 'DE2000H 2U24 SFF',
  'DE240S Expansion SFF',
  'DE4200H 2U12 LFF', 'DE4200H 2U24 SFF',
  'DE4800F 2U24 SFF', 'DE4800H 2U12 LFF', 'DE4800H 2U24 SFF',
  'HX630 V4', 'HX650 V4', 'HX650 V4 Storage',
  'HX665 Storage V3', 'HX665 V3',
  'VX630 V4', 'VX650 V4', 'VX665 V3',
  'MX630 V4', 'MX650 V4',
];

// Global application data
const AppData = {
  workbook: null,
  index: [],          // [{name, description}] — derived from rawData categories
  readme: [],
  rawData: [],        // [{product, system, hardwareFC, category, description, geos:{BR,LA-S,US,CA,AE,GB,AU,IN}}]
  summaryByProduct: [],
  summaryByCategory: [],
  categories: {},     // lazy-parsed cache: { categoryName: parsedData }
  sidebarGroups: [],
};

const State = {
  currentView: 'dashboard',
  currentCategory: null,
  searchQuery: '',
  page: 1,
  highlightFC: null,
  filters: { text: '', status: 'all' },
  visibleGeos: new Set(GEOS),  // which geos are currently shown
  productFilter: null,
  pinnedSystem: null,
  categoryMode: 'specific',
  descColWidth: null,
};

// =============================================================================
// Entry point
// =============================================================================

document.addEventListener('DOMContentLoaded', init);

async function init() {
  try {
    setLoadingMessage('Fetching Excel file...');
    let buffer;
    try {
      const resp = await fetch(EXCEL_FILE);
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      buffer = await resp.arrayBuffer();
    } catch {
      buffer = await promptForFile();
      if (!buffer) throw new Error('No file was selected.');
    }

    setLoadingMessage('Parsing workbook...');
    AppData.workbook = XLSX.read(buffer, { type: 'array' });

    setLoadingMessage('Extracting data...');
    parseRawData();
    buildCategories();
    computeSummary();
    parseReadme();
    buildSidebarGroups();

    hideLoading();
    State.pinnedSystem = 'SR650 V4 3Y';
    State.productFilter = 'SR650 V4 3Y';
    renderSidebar();
    setupEventListeners();
    if (!location.hash || location.hash === '#/' || location.hash === '#/summary') {
      location.hash = '#/category/PROCESSOR';
    } else {
      handleRoute();
    }
  } catch (err) {
    showError(err.message);
  }
}

// =============================================================================
// Loading / Error UI
// =============================================================================

function setLoadingMessage(msg) {
  document.getElementById('loading-message').textContent = msg;
}

function hideLoading() {
  document.getElementById('loading-overlay').classList.add('hidden');
}

function showError(msg) {
  document.getElementById('loading-overlay').classList.add('hidden');
  document.getElementById('error-overlay').classList.remove('hidden');
  document.getElementById('error-message').textContent = msg;
}

function promptForFile() {
  return new Promise(resolve => {
    const overlay = document.getElementById('file-picker-overlay');
    const input   = document.getElementById('file-input');
    overlay.classList.remove('hidden');

    function handler(e) {
      input.removeEventListener('change', handler);
      overlay.classList.add('hidden');
      const file = e.target.files && e.target.files[0];
      if (!file) { resolve(null); return; }
      const reader = new FileReader();
      reader.onload  = ev => resolve(ev.target.result);
      reader.onerror = ()  => resolve(null);
      reader.readAsArrayBuffer(file);
    }

    input.value = '';  // reset so same file can be re-selected if needed
    input.addEventListener('change', handler);
  });
}

// =============================================================================
// Parsers
// =============================================================================

function sheetToAoA(name) {
  const sheet = AppData.workbook.Sheets[name];
  if (!sheet) return [];
  return XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null });
}

function findCol(headers, candidates) {
  for (const c of candidates) {
    const idx = headers.findIndex(h => h && h.toLowerCase() === c.toLowerCase());
    if (idx >= 0) return idx;
  }
  return -1;
}

function parseRawData() {
  const rows = sheetToAoA('Original Data');
  if (rows.length < 2) return;

  const headers = rows[0].map(h => h != null ? String(h).trim() : '');

  const colProduct  = findCol(headers, ['Product', 'product']);
  const colSystem   = findCol(headers, ['System', 'system', 'Sys']);
  const colFC       = findCol(headers, ['Hardware FC', 'FC', 'Feature Code', 'HardwareFC', 'hardwareFC']);
  const colCategory = findCol(headers, ['Category', 'category', 'Cat']);
  const colDesc     = findCol(headers, ['Description', 'description', 'Desc']);

  // Map geo column indices from header row
  const geoColIdx = {};
  for (const geo of GEOS) {
    const idx = headers.indexOf(geo);
    if (idx >= 0) geoColIdx[geo] = idx;
  }

  AppData.rawData = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    // Skip empty rows
    const productVal = colProduct >= 0 ? r[colProduct] : null;
    if (!productVal && colProduct >= 0) continue;

    const geos = {};
    for (const geo of GEOS) {
      const idx = geoColIdx[geo];
      geos[geo] = (idx != null && r[idx] != null) ? String(r[idx]).trim() : '';
    }

    AppData.rawData.push({
      product:    colProduct  >= 0 ? (r[colProduct]  || '') : '',
      system:     colSystem   >= 0 ? (r[colSystem]   || '') : '',
      hardwareFC: colFC       >= 0 ? String(r[colFC] || '') : '',
      category:   colCategory >= 0 ? (r[colCategory] || '') : '',
      description:colDesc     >= 0 ? (r[colDesc]     || '') : '',
      geos,
    });
  }
}

// Derive available categories from rawData (replaces parseIndex from INDEX sheet)
function buildCategories() {
  const cats = new Set(AppData.rawData.map(r => r.category).filter(Boolean));
  AppData.index = Array.from(cats).sort().map(name => ({ name, description: '' }));
}

// Compute summary statistics from rawData (replaces parseSummary from sheet)
function computeSummary() {
  const byProduct  = {};
  const byCategory = {};

  for (const r of AppData.rawData) {
    const sys = r.system || shortProductName(r.product);
    const cat = r.category || '';
    if (!sys) continue;

    if (!byProduct[sys])  byProduct[sys]  = { name: sys, available: 0, enabledAny: 0 };
    if (!byCategory[cat]) byCategory[cat] = { name: cat, available: 0, enabledAny: 0 };

    byProduct[sys].available++;
    byCategory[cat].available++;

    const anyEnabled = GEOS.some(g => isEnabled(r.geos[g]));
    if (anyEnabled) { byProduct[sys].enabledAny++; byCategory[cat].enabledAny++; }

    for (const g of GEOS) {
      if (!byProduct[sys][g])  byProduct[sys][g]  = 0;
      if (!byCategory[cat][g]) byCategory[cat][g] = 0;
      if (isEnabled(r.geos[g])) { byProduct[sys][g]++; byCategory[cat][g]++; }
    }
  }

  // Sort products by COLUMN_ORDER, append any unlisted
  const orderMap = new Map(COLUMN_ORDER.map((s, i) => [s, i]));
  AppData.summaryByProduct = Object.values(byProduct).sort((a, b) => {
    const ai = orderMap.has(a.name) ? orderMap.get(a.name) : COLUMN_ORDER.length;
    const bi = orderMap.has(b.name) ? orderMap.get(b.name) : COLUMN_ORDER.length;
    return ai !== bi ? ai - bi : a.name.localeCompare(b.name);
  });

  AppData.summaryByCategory = Object.values(byCategory).sort((a, b) => a.name.localeCompare(b.name));
}

function parseReadme() {
  const rows = sheetToAoA('README');
  AppData.readme = [];
  let currentSection = null;
  for (const row of rows) {
    const key = row[0] != null ? String(row[0]).trim() : '';
    const val = row[1] != null ? String(row[1]).trim() : '';
    if (key && !val) {
      currentSection = key;
      AppData.readme.push({ type: 'section', text: key });
    } else if (key && val) {
      AppData.readme.push({ type: 'entry', key, value: val, section: currentSection });
    }
  }
}

// Build category data from rawData (replaces reading individual Excel sheets)
function parseCategorySheet(categoryName) {
  if (AppData.categories[categoryName]) return AppData.categories[categoryName];

  const categoryRows = categoryName === 'All_Feature_Codes'
    ? AppData.rawData
    : AppData.rawData.filter(r => r.category === categoryName);

  // Collect unique systems, sort by COLUMN_ORDER
  const systemSet = new Set(categoryRows.map(r => r.system || shortProductName(r.product)));
  const orderMap  = new Map(COLUMN_ORDER.map((s, i) => [s, i]));
  const products  = Array.from(systemSet)
    .filter(Boolean)
    .sort((a, b) => {
      const ai = orderMap.has(a) ? orderMap.get(a) : COLUMN_ORDER.length;
      const bi = orderMap.has(b) ? orderMap.get(b) : COLUMN_ORDER.length;
      return ai !== bi ? ai - bi : a.localeCompare(b);
    })
    .map(s => ({ name: s }));

  // Group by FC
  const fcMap = new Map();
  for (const r of categoryRows) {
    const sys = r.system || shortProductName(r.product);
    if (!r.hardwareFC) continue;
    if (!fcMap.has(r.hardwareFC)) {
      fcMap.set(r.hardwareFC, { fc: r.hardwareFC, description: r.description, byProduct: new Map() });
    }
    const entry = fcMap.get(r.hardwareFC);
    // Keep most permissive values
    const existing = entry.byProduct.get(sys) || {};
    const merged   = {};
    for (const g of GEOS) {
      merged[g] = isEnabled(r.geos[g]) ? r.geos[g] : (existing[g] || r.geos[g] || '');
    }
    entry.byProduct.set(sys, merged);
  }

  const rows = [];
  for (const [, entry] of fcMap) {
    const cells = products.map(p => {
      const geos = entry.byProduct.get(p.name) || {};
      return { geos, status: getStatusFromGeos(geos) };
    });
    rows.push({ fc: entry.fc, description: entry.description, cells });
  }

  AppData.categories[categoryName] = { products, rows };
  return AppData.categories[categoryName];
}

function getStatusFromGeos(geos) {
  const enabled   = GEOS.filter(g => isEnabled(geos[g]));
  const available = GEOS.filter(g => geos[g] !== '');
  if (enabled.length === GEOS.length) return 'all';
  if (enabled.length > 0) return 'partial';
  if (available.length > 0) return 'no';
  return 'unavailable';
}

function isEnabled(val) {
  if (!val) return false;
  const v = val.toUpperCase();
  return v === 'Y' || v === 'F' || v.startsWith('Y (') || v.startsWith('Y(');
}

function isEnabledAny(geos) {
  return GEOS.some(g => isEnabled(geos[g]));
}

// =============================================================================
// Sidebar grouping (CONTROLLER_* only, numeric substitution)
// =============================================================================

function buildSidebarGroups() {
  const metaNames = ['README', 'Raw_Data', 'Original Data', 'Summary_Overview', 'INDEX', 'All_Feature_Codes', 'Category_Mapping_Rules'];
  const categoryEntries = AppData.index.filter(e => !metaNames.includes(e.name));

  const controllerEntries = [];
  const otherEntries = [];
  for (const entry of categoryEntries) {
    if (entry.name.startsWith('CONTROLLER_')) {
      controllerEntries.push(entry);
    } else {
      otherEntries.push(entry);
    }
  }

  const controllerGroups = {};
  for (const entry of controllerEntries) {
    const pattern = entry.name.replace(/\d+/g, 'X');
    if (!controllerGroups[pattern]) controllerGroups[pattern] = [];
    controllerGroups[pattern].push(entry);
  }

  const items = [];
  for (const entry of otherEntries) {
    items.push({ type: 'item', name: entry.name, description: entry.description });
  }
  for (const [pattern, entries] of Object.entries(controllerGroups)) {
    entries.sort((a, b) => a.name.localeCompare(b.name));
    items.push({
      type: 'group',
      label: formatPatternLabel(pattern),
      pattern,
      children: entries.map(e => ({
        name: e.name,
        shortLabel: formatChildLabel(e.name, pattern),
        description: e.description,
      })),
    });
  }

  AppData.sidebarGroups = items;
}

function formatPatternLabel(pattern) {
  const labelMap = {
    'CONTROLLER_X_ARRAY_X_FOR_SAS_SA': 'Controllers: Array - For SAS/SATA',
    'CONTROLLER_X_ARRAY_X_SAS_SATA_H': 'Controllers: Array - SAS/SATA HDD',
    'CONTROLLER_X_ARRAY_X_FOR_NVME':   'Controllers: Array - For NVMe',
    'CONTROLLER_X_ARRAY_X_NVME_HDD':   'Controllers: Array - NVMe HDD',
    'CONTROLLER_X_VROC_ARRAY_X':        'Controllers: VROC Array',
    'CONTROLLER_X_SW_ARRAY_X':          'Controllers: SW Array',
    'CONTROLLER_X_HS':                  'Controllers: Hot Spare',
    'CONTROLLER_X_NORAID_HDD':          'Controllers: No RAID HDD',
  };
  if (labelMap[pattern]) return labelMap[pattern];
  const suffix = pattern.replace(/^CONTROLLER_X_/, '').replace(/_X/g, '').replace(/_/g, ' ').trim();
  return 'Controllers: ' + suffix;
}

function formatChildLabel(name, pattern) {
  const nums = [];
  const regex = /\d+/g;
  let match;
  while ((match = regex.exec(name)) !== null) nums.push(match[0]);
  if (pattern.includes('VROC') && nums.length >= 2) return `Ctrl ${nums[0]} - VROC Array ${nums[1]}`;
  if (pattern.includes('SW')   && nums.length >= 2) return `Ctrl ${nums[0]} - SW Array ${nums[1]}`;
  if (nums.length >= 2) return `Ctrl ${nums[0]} - Array ${nums[1]}`;
  if (nums.length === 1) return `Ctrl ${nums[0]}`;
  return name;
}

// =============================================================================
// Sidebar rendering (split: system sidebar + category sidebar)
// =============================================================================

function renderSidebar() {
  renderSystemSidebar();
  renderCategorySidebar();
}

function renderSystemSidebar() {
  const container = document.getElementById('system-sidebar-content');
  if (!container) return;
  const systems = getAvailableSystems();
  const clearSysActive = !State.pinnedSystem;
  const allSysActive   = State.pinnedSystem === '__ALL__';

  let html = '';
  html += '<div class="nav-section-label">Systems</div>';
  html += `<div class="sys-action-row">`;
  html += `<button class="clear-sys-btn${clearSysActive ? ' active' : ''}" data-sys-action="clear">Clear</button>`;
  html += `<button class="all-sys-btn${allSysActive   ? ' active' : ''}" data-sys-action="all">All</button>`;
  html += `</div>`;
  html += '<div class="sys-btn-grid" id="sys-btn-grid">';
  for (const sys of systems) {
    const active = State.pinnedSystem === '__ALL__' || State.pinnedSystem === sys;
    html += `<button class="sys-btn${active ? ' active' : ''}" data-sys="${escapeAttr(sys)}">${escapeHTML(displaySystemName(sys))}</button>`;
  }
  html += '</div>';
  container.innerHTML = html;
}

function renderCategorySidebar() {
  const nav = document.getElementById('category-nav');
  if (!nav) return;

  const specificSystem = State.pinnedSystem && State.pinnedSystem !== '__ALL__';
  const badges   = specificSystem ? computeCategoryBadges(State.pinnedSystem) : null;
  const doFilter = State.categoryMode === 'specific' && !!badges;
  const allCatActive = State.categoryMode === 'all';

  let html = '';
  html += '<div class="nav-section-label">Categories</div>';
  html += `<div class="sys-action-row">`;
  html += `<button class="clear-sys-btn" data-cat-action="none">Clear</button>`;
  html += `<button class="all-sys-btn${allCatActive ? ' active' : ''}" data-cat-action="all">All</button>`;
  html += `</div>`;

  for (const item of AppData.sidebarGroups) {
    if (item.type === 'item') {
      const badge = badges ? (badges[item.name] || 0) : null;
      if (doFilter && badges && badge === 0) continue;
      html += navItemBadgeHTML('category/' + item.name, item.name, item.description, badge, '');
    } else {
      const groupBadge = badges ? item.children.reduce((s, c) => s + (badges[c.name] || 0), 0) : null;
      if (doFilter && badges && groupBadge === 0) continue;
      const groupId = 'grp-' + item.pattern.replace(/[^a-zA-Z0-9]/g, '_');
      html += `<div class="nav-group" data-group="${groupId}">`;
      html += `<div class="nav-group-header" onclick="toggleGroup('${groupId}')">`;
      html += `<svg class="chevron" viewBox="0 0 20 20" fill="currentColor"><path fill-rule="evenodd" d="M7.293 14.707a1 1 0 010-1.414L10.586 10 7.293 6.707a1 1 0 011.414-1.414l4 4a1 1 0 010 1.414l-4 4a1 1 0 01-1.414 0z" clip-rule="evenodd"/></svg>`;
      html += `<span>${escapeHTML(item.label)}</span>`;
      if (groupBadge !== null) {
        html += `<span class="nav-badge ml-auto">${groupBadge}</span>`;
      } else {
        html += `<span class="ml-auto text-xs text-gray-400">${item.children.length}</span>`;
      }
      html += `</div>`;
      html += `<div class="nav-group-children collapsed" id="${groupId}">`;
      for (const child of item.children) {
        const childBadge = badges ? (badges[child.name] || 0) : null;
        if (doFilter && badges && childBadge === 0) continue;
        html += navItemBadgeHTML('category/' + child.name, child.shortLabel, child.description, childBadge, '');
      }
      html += '</div></div>';
    }
  }

  nav.innerHTML = html;
  updateActiveNavItem();
}

function navItemHTML(route, label, tooltip) {
  const t = tooltip ? ` title="${escapeAttr(tooltip)}"` : '';
  return `<a class="nav-item" href="#/${route}"${t}>${escapeHTML(label)}</a>`;
}

function navItemBadgeHTML(route, label, tooltip, badge, dimClass) {
  const t = tooltip ? ` title="${escapeAttr(tooltip)}"` : '';
  const badgeHtml = badge !== null ? `<span class="nav-badge${badge === 0 ? ' zero' : ''}">${badge}</span>` : '';
  return `<a class="nav-item${dimClass || ''}" href="#/${route}"${t}>${escapeHTML(label)}${badgeHtml}</a>`;
}

function toggleGroup(groupId) {
  const children = document.getElementById(groupId);
  const header   = children.previousElementSibling;
  children.classList.toggle('collapsed');
  header.classList.toggle('open');
}

function updateActiveNavItem() {
  const hash = location.hash || '#/summary';
  // Update summary bar link
  const summaryLink = document.querySelector('.summary-bar-link');
  if (summaryLink) summaryLink.classList.toggle('active', hash === '#/summary');
  document.querySelectorAll('.nav-item').forEach(el => {
    const href      = el.getAttribute('href') || '';
    const isCatItem = href.includes('/category/');
    if (State.categoryMode === 'all' && isCatItem) {
      el.classList.add('active');
      el.classList.remove('nav-item-none');
    } else if (State.categoryMode === 'none' && isCatItem) {
      el.classList.remove('active');
    } else {
      el.classList.toggle('active', href === hash);
    }
    if (el.classList.contains('active')) {
      const group = el.closest('.nav-group-children');
      if (group) {
        group.classList.remove('collapsed');
        group.previousElementSibling.classList.add('open');
      }
    }
  });
}

// =============================================================================
// Sidebar filter
// =============================================================================

function filterSidebar(query) {
  const q = query.toLowerCase();
  document.querySelectorAll('#category-nav .nav-item').forEach(el => {
    const text  = el.textContent.toLowerCase();
    const href  = (el.getAttribute('href') || '').toLowerCase();
    const match = !q || text.includes(q) || href.includes(q);
    el.style.display = match ? '' : 'none';
  });
  document.querySelectorAll('#category-nav .nav-group').forEach(group => {
    const children        = group.querySelector('.nav-group-children');
    const visibleChildren = children.querySelectorAll('.nav-item:not([style*="display: none"])');
    group.style.display   = visibleChildren.length > 0 || !q ? '' : 'none';
    if (q && visibleChildren.length > 0) {
      children.classList.remove('collapsed');
      group.querySelector('.nav-group-header').classList.add('open');
    }
  });
}

function filterSystems(query) {
  const q = query.toLowerCase();
  document.querySelectorAll('#sys-btn-grid .sys-btn').forEach(btn => {
    const match = !q || btn.textContent.toLowerCase().includes(q);
    btn.style.display = match ? '' : 'none';
  });
}

// =============================================================================
// Routing
// =============================================================================

function handleRoute() {
  const hash = location.hash || '#/summary';
  const [pathPart, queryPart] = hash.slice(2).split('?');
  const parts = pathPart.split('/');

  State.page       = 1;
  State.filters    = { text: '', status: 'all' };
  State.productFilter = (State.pinnedSystem && State.pinnedSystem !== '__ALL__')
    ? State.pinnedSystem : null;

  if (parts[0] === 'dashboard' || parts[0] === '') {
    State.currentView = 'dashboard';
    renderDashboard();
  } else if (parts[0] === 'raw-data') {
    State.currentView = 'raw-data';
    renderRawData();
  } else if (parts[0] === 'summary') {
    State.currentView = 'summary';
    renderSummary();
  } else if (parts[0] === 'all-fc') {
    State.currentView     = 'all-fc';
    State.currentCategory = 'All_Feature_Codes';
    renderCategoryTable('All_Feature_Codes');
  } else if (parts[0] === 'all-categories') {
    State.currentView    = 'all-categories';
    State.categoryMode   = 'all';
    renderAllCategoriesView();
  } else if (parts[0] === 'no-category') {
    State.currentView  = 'no-category';
    State.categoryMode = 'none';
    renderNoCategoryView();
  } else if (parts[0] === 'category') {
    const name = decodeURIComponent(parts.slice(1).join('/'));
    State.currentView     = 'category';
    State.currentCategory = name;
    State.categoryMode    = 'specific';
    renderCategoryTable(name);
  } else if (parts[0] === 'search') {
    const params        = new URLSearchParams(queryPart || '');
    State.searchQuery   = params.get('q') || '';
    State.currentView   = 'search';
    renderSearchResults(State.searchQuery);
  }

  updateActiveNavItem();
  closeSidebar();
}

// =============================================================================
// Dashboard / Summary view
// =============================================================================

function renderDashboard() {
  const main = document.getElementById('main-content');
  const totalFC         = AppData.rawData.length;
  const totalProducts   = AppData.summaryByProduct.length;
  const totalCategories = AppData.summaryByCategory.length;

  let html = `
    <div class="mb-6">
      <h2 class="text-2xl font-bold mb-1">Dashboard</h2>
      <p class="text-gray-500 text-sm">Overview of Feature Code availability across products and geographies.</p>
    </div>
    <div class="grid grid-cols-1 sm:grid-cols-3 gap-4 mb-8">
      <div class="summary-card text-center">
        <div class="text-3xl font-bold text-blue-600">${totalFC.toLocaleString()}</div>
        <div class="text-sm text-gray-500">Total FC Records</div>
      </div>
      <div class="summary-card text-center">
        <div class="text-3xl font-bold text-emerald-600">${totalProducts}</div>
        <div class="text-sm text-gray-500">Products (CTOs)</div>
      </div>
      <div class="summary-card text-center">
        <div class="text-3xl font-bold text-amber-600">${totalCategories}</div>
        <div class="text-sm text-gray-500">Categories</div>
      </div>
    </div>
  `;

  // By Product table
  html += `<h3 class="text-lg font-semibold mb-3">By Product</h3>`;
  html += `<div class="overflow-x-auto mb-8"><table class="data-table">`;
  html += `<thead><tr>
    <th>Product (System)</th><th>Available FCs</th><th>Enabled (Any Geo)</th>
    ${GEOS.map(g => `<th>${escapeHTML(g)}</th>`).join('')}<th>Coverage</th>
  </tr></thead><tbody>`;
  for (const p of AppData.summaryByProduct) {
    const pct = p.available > 0 ? ((p.enabledAny / p.available) * 100).toFixed(1) : 0;
    html += `<tr>
      <td class="font-medium">${escapeHTML(displaySystemName(p.name))}</td>
      <td>${p.available}</td>
      <td>${p.enabledAny}</td>
      ${GEOS.map(g => `<td>${p[g] || 0}</td>`).join('')}
      <td>
        <div class="flex items-center gap-2">
          <div class="progress-bar flex-1"><div class="progress-fill bg-emerald-400" style="width:${pct}%"></div></div>
          <span class="text-xs text-gray-500 w-12 text-right">${pct}%</span>
        </div>
      </td>
    </tr>`;
  }
  html += `</tbody></table></div>`;

  // By Category table
  html += `<h3 class="text-lg font-semibold mb-3">By Category</h3>`;
  html += `<div class="overflow-x-auto"><table class="data-table">`;
  html += `<thead><tr>
    <th>Category</th><th>Available FCs</th><th>Enabled (Any Geo)</th>
    ${GEOS.map(g => `<th>${escapeHTML(g)}</th>`).join('')}
  </tr></thead><tbody>`;
  for (const c of AppData.summaryByCategory) {
    const catLink = AppData.rawData.some(r => r.category === c.name)
      ? `#/category/${encodeURIComponent(c.name)}` : null;
    const nameCell = catLink
      ? `<a href="${catLink}" class="text-blue-600 hover:underline">${escapeHTML(c.name)}</a>`
      : escapeHTML(c.name);
    html += `<tr>
      <td class="font-medium">${nameCell}</td>
      <td>${c.available}</td>
      <td>${c.enabledAny}</td>
      ${GEOS.map(g => `<td>${c[g] || 0}</td>`).join('')}
    </tr>`;
  }
  html += `</tbody></table></div>`;

  main.innerHTML = html;
}

function renderSummary() {
  renderDashboard();
  const h2 = document.querySelector('#main-content h2');
  if (h2) {
    h2.textContent = 'Summary Overview';
    h2.nextElementSibling.textContent = 'Aggregate counts of Feature Codes by product and category.';
  }
}

function renderNoCategoryView() {
  document.getElementById('main-content').innerHTML = `
    <div style="display:flex;flex-direction:column;align-items:center;justify-content:center;height:60vh;color:#9ca3af;">
      <svg width="48" height="48" fill="none" stroke="currentColor" viewBox="0 0 24 24">
        <path stroke-linecap="round" stroke-linejoin="round" stroke-width="1.5" d="M3 7h18M3 12h18M3 17h18"/>
      </svg>
      <p style="margin-top:16px;font-size:1.1rem;font-weight:500;">No category selected</p>
      <p style="margin-top:6px;font-size:0.85rem;">Select a category from the sidebar or click <strong>All Categories</strong></p>
    </div>`;
  renderSidebar();
}

// =============================================================================
// All Categories view
// =============================================================================

function renderAllCategoriesView() {
  const main = document.getElementById('main-content');
  const allSystems    = getAvailableSystems();
  const systemsToShow = (State.pinnedSystem === '__ALL__' || !State.pinnedSystem)
    ? allSystems : [State.pinnedSystem];

  const visibleGeoList = GEOS.filter(g => State.visibleGeos.has(g));
  const colspan        = visibleGeoList.length;

  const fcMap = new Map();
  for (const r of AppData.rawData) {
    const sys = r.system || shortProductName(r.product);
    if (!systemsToShow.includes(sys)) continue;
    const key = (r.category || '') + '|' + (r.hardwareFC || '');
    if (!fcMap.has(key)) {
      fcMap.set(key, { fc: r.hardwareFC || '', category: r.category || '', description: r.description || '', cells: new Map() });
    }
    const entry    = fcMap.get(key);
    const existing = entry.cells.get(sys) || {};
    const merged   = {};
    for (const g of GEOS) {
      merged[g] = isEnabled(r.geos[g]) ? r.geos[g] : (existing[g] || r.geos[g] || '');
    }
    entry.cells.set(sys, merged);
  }

  let records = Array.from(fcMap.values()).filter(r =>
    Array.from(r.cells.values()).some(geos => GEOS.some(g => isEnabled(geos[g])))
  );
  records.sort((a, b) => {
    const c = a.category.localeCompare(b.category);
    return c !== 0 ? c : a.fc.localeCompare(b.fc);
  });

  const useRotated = systemsToShow.length > 3 || colspan > 4;
  const colPx      = useRotated ? 42 : 80;
  const numSubCols = systemsToShow.length * colspan;
  const mainW      = (main.clientWidth || 900) - 40;
  const fixedW     = 90 + 100 + numSubCols * colPx;
  const descW      = Math.max(160, mainW - fixedW);

  let html = `<div class="p-4 pb-1">`;
  html += `<h1 class="text-2xl font-bold mb-1">All Categories</h1>`;
  html += `<p class="text-sm text-gray-500 mb-3">${records.length} feature codes`;
  if (State.pinnedSystem && State.pinnedSystem !== '__ALL__')
    html += ` · <strong>${escapeHTML(displaySystemName(State.pinnedSystem))}</strong>`;
  html += `</p>`;
  // Geo toggles
  html += buildGeoToggleHTML('all-categories-rerender');
  html += `</div>`;

  html += `<div class="overflow-x-auto"><table class="data-table category-table${useRotated ? '' : ' category-table-flat'}">`;
  html += `<colgroup><col style="width:90px"><col style="width:${descW}px"><col style="width:100px">`;
  for (let i = 0; i < numSubCols; i++) html += `<col style="width:${colPx}px">`;
  html += `</colgroup>`;

  html += `<thead><tr><th rowspan="2">Feature Code</th><th rowspan="2">Description</th><th rowspan="2" style="font-size:0.7rem">Category</th>`;
  for (const sys of systemsToShow) {
    if (useRotated) {
      html += `<th colspan="${colspan}" class="rotated-th"><div><span>${escapeHTML(displaySystemName(sys))}</span></div></th>`;
    } else {
      html += `<th colspan="${colspan}" class="flat-product-th">${escapeHTML(displaySystemName(sys))}</th>`;
    }
  }
  html += `</tr><tr>`;
  for (let i = 0; i < systemsToShow.length; i++) {
    for (const g of visibleGeoList) {
      html += `<th class="subheader-th">${escapeHTML(g)}</th>`;
    }
  }
  html += `</tr></thead><tbody>`;

  for (const r of records) {
    html += `<tr><td>${escapeHTML(r.fc)}</td><td>${escapeHTML(r.description)}</td>`;
    html += `<td style="font-size:0.7rem;color:#6b7280">${escapeHTML(r.category)}</td>`;
    for (const sys of systemsToShow) {
      const geos = r.cells.get(sys) || {};
      for (const g of visibleGeoList) {
        const enabled = isEnabled(geos[g]);
        html += `<td class="${enabled ? 'cell-both' : 'cell-unavailable'} text-center text-xs">${enabled ? 'Y' : '-'}</td>`;
      }
    }
    html += `</tr>`;
  }

  html += `</tbody></table></div>`;
  main.innerHTML = html;
  renderSidebar();

  // Bind geo toggle buttons
  bindGeoToggleButtons(() => renderAllCategoriesView());
}

// =============================================================================
// Raw Data view
// =============================================================================

function renderRawData() {
  const main = document.getElementById('main-content');
  let filtered = AppData.rawData;

  if (State.filters.text) {
    const q = State.filters.text.toLowerCase();
    filtered = filtered.filter(r =>
      r.hardwareFC.toLowerCase().includes(q) ||
      r.description.toLowerCase().includes(q) ||
      r.product.toLowerCase().includes(q) ||
      r.system.toLowerCase().includes(q) ||
      r.category.toLowerCase().includes(q)
    );
  }
  if (State.filters.status === 'enabled-any') {
    filtered = filtered.filter(r => isEnabledAny(r.geos));
  } else if (State.filters.status === 'partial') {
    filtered = filtered.filter(r => {
      const cnt = GEOS.filter(g => isEnabled(r.geos[g])).length;
      return cnt > 0 && cnt < GEOS.length;
    });
  } else if (State.filters.status === 'not-enabled') {
    filtered = filtered.filter(r => !isEnabledAny(r.geos));
  }

  const totalPages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  State.page = Math.min(State.page, totalPages);
  const start    = (State.page - 1) * PAGE_SIZE;
  const pageData = filtered.slice(start, start + PAGE_SIZE);

  let html = `
    <div class="mb-4">
      <h2 class="text-2xl font-bold mb-1">Raw Data</h2>
      <p class="text-gray-500 text-sm">Complete database of ${AppData.rawData.length.toLocaleString()} Feature Code records.</p>
    </div>
    <div class="filter-toolbar">
      <input type="text" id="raw-filter-text" placeholder="Filter by FC, description, product..." value="${escapeAttr(State.filters.text)}" class="flex-1 min-w-[200px]">
      <select id="raw-filter-status">
        <option value="all"${State.filters.status === 'all'         ? ' selected' : ''}>All Statuses</option>
        <option value="enabled-any"${State.filters.status === 'enabled-any' ? ' selected' : ''}>Enabled (Any Geo)</option>
        <option value="partial"${State.filters.status === 'partial'     ? ' selected' : ''}>Partial</option>
        <option value="not-enabled"${State.filters.status === 'not-enabled' ? ' selected' : ''}>Not Enabled</option>
      </select>
      <span class="text-xs text-gray-500">Showing ${filtered.length.toLocaleString()} of ${AppData.rawData.length.toLocaleString()}</span>
    </div>
    <div class="overflow-x-auto"><table class="data-table">
    <thead><tr>
      <th>Product</th><th>System</th><th>Hardware FC</th><th>Category</th><th>Description</th>
      ${GEOS.map(g => `<th>${escapeHTML(g)}</th>`).join('')}
    </tr></thead><tbody>`;

  for (const r of pageData) {
    const enabledGeos = GEOS.filter(g => isEnabled(r.geos[g]));
    html += `<tr>
      <td class="font-mono text-xs">${escapeHTML(r.product)}</td>
      <td>${escapeHTML(r.system)}</td>
      <td class="font-mono font-medium">${escapeHTML(r.hardwareFC)}</td>
      <td><a href="#/category/${encodeURIComponent(r.category)}" class="text-blue-600 hover:underline">${escapeHTML(r.category)}</a></td>
      <td style="white-space:normal;max-width:280px">${escapeHTML(r.description)}</td>
      ${GEOS.map(g => {
        const enabled = isEnabled(r.geos[g]);
        return `<td class="${enabled ? 'cell-both' : (r.geos[g] ? 'cell-no' : 'cell-unavailable')} text-center text-xs">${enabled ? 'Y' : (r.geos[g] || '-')}</td>`;
      }).join('')}
    </tr>`;
  }

  html += `</tbody></table></div>`;
  html += renderPagination(filtered.length, 'rawDataPage');
  main.innerHTML = html;

  document.getElementById('raw-filter-text').addEventListener('input', debounce(e => {
    State.filters.text = e.target.value;
    State.page = 1;
    renderRawData();
  }, 250));
  document.getElementById('raw-filter-status').addEventListener('change', e => {
    State.filters.status = e.target.value;
    State.page = 1;
    renderRawData();
  });
}

// =============================================================================
// Category Table view
// =============================================================================

function isCategoryValid(categoryName) {
  if (categoryName === 'All_Feature_Codes') return true;
  return AppData.rawData.some(r => r.category === categoryName);
}

function renderCategoryTable(categoryName) {
  const main = document.getElementById('main-content');

  if (!isCategoryValid(categoryName)) {
    main.innerHTML = `<div class="text-center py-20 text-gray-400"><p class="text-lg">Category "${escapeHTML(categoryName)}" not found.</p></div>`;
    return;
  }

  const data = parseCategorySheet(categoryName);
  if (!data.products.length && !data.rows.length) {
    main.innerHTML = `<div class="text-center py-20 text-gray-400"><p class="text-lg">No data in "${escapeHTML(categoryName)}".</p></div>`;
    return;
  }

  const visibleGeoList = GEOS.filter(g => State.visibleGeos.has(g));

  // Text filter
  let rows = data.rows;
  if (State.filters.text) {
    const q = State.filters.text.toLowerCase();
    rows = rows.filter(r => r.fc.toLowerCase().includes(q) || r.description.toLowerCase().includes(q));
  }

  // Product filter: only check that product's cells
  const hasAnyY = r => {
    if (State.productFilter) {
      const idx = data.products.findIndex(p => p.name === State.productFilter);
      if (idx >= 0) return isEnabledAny(r.cells[idx]?.geos || {});
      return false;
    }
    return r.cells.some(c => isEnabledAny(c.geos));
  };

  // Only apply system filter if that system actually has data in this category
  const systemInCategory = !State.productFilter || data.products.some(p => p.name === State.productFilter);

  if (State.pinnedSystem && State.pinnedSystem !== '__ALL__' && State.categoryMode === 'specific' && systemInCategory) {
    // Y rows first, then non-Y rows; each group sorted by FC
    rows = rows.sort((a, b) => {
      const aY = hasAnyY(a);
      const bY = hasAnyY(b);
      if (aY !== bY) return aY ? -1 : 1;
      return a.fc.localeCompare(b.fc);
    });
  } else {
    rows = rows.sort((a, b) => a.fc.localeCompare(b.fc));
  }

  const visibleProducts = (State.productFilter && systemInCategory)
    ? data.products.filter(p => p.name === State.productFilter)
    : data.products;

  const totalPages = Math.max(1, Math.ceil(rows.length / PAGE_SIZE));
  State.page = Math.min(State.page, totalPages);
  const start    = (State.page - 1) * PAGE_SIZE;
  const pageRows = rows.slice(start, start + PAGE_SIZE);

  const indexEntry = AppData.index.find(e => e.name === categoryName);
  const desc       = indexEntry ? indexEntry.description : '';

  const colspan    = visibleGeoList.length || 1;
  const useRotated = visibleProducts.length > 4 || visibleProducts.length * colspan > 8;
  const colPx      = useRotated ? 42 : 80;
  const numSubCols = visibleProducts.length * colspan;
  const mainEl     = document.getElementById('main-content');
  const mainW      = mainEl ? mainEl.clientWidth - 40 : 900;
  const fixedW     = 90 + numSubCols * colPx;
  const descW      = State.descColWidth != null ? State.descColWidth : Math.max(180, mainW - fixedW);

  let html = `
    <div class="mb-4">
      <h2 class="text-2xl font-bold mb-1">${escapeHTML(categoryName)}</h2>
      ${desc ? `<p class="text-gray-500 text-sm">${escapeHTML(desc)}</p>` : ''}
    </div>
    <div class="filter-toolbar">
      <input type="text" id="cat-filter-text" placeholder="Filter by FC or description..." value="${escapeAttr(State.filters.text)}" class="min-w-[180px]">
      <span class="text-xs text-gray-500 whitespace-nowrap">${rows.length} of ${data.rows.length} FCs</span>
      ${buildGeoToggleHTML('cat-geo-toggle')}
    </div>
  `;

  html += `<div class="overflow-x-auto"><table class="data-table category-table${useRotated ? '' : ' category-table-flat'}">`;
  html += `<colgroup><col style="width:90px"><col style="width:${descW}px">`;
  for (let i = 0; i < numSubCols; i++) html += `<col style="width:${colPx}px">`;
  html += `</colgroup>`;

  // Product header row
  html += `<thead><tr><th rowspan="2">Feature Code</th><th rowspan="2" class="desc-th">Description<div class="col-resize-handle" id="desc-resize-handle"></div></th>`;
  for (const p of visibleProducts) {
    if (useRotated) {
      html += `<th colspan="${colspan}" class="rotated-th"><div><span>${escapeHTML(displaySystemName(p.name))}</span></div></th>`;
    } else {
      html += `<th colspan="${colspan}" class="flat-product-th">${escapeHTML(displaySystemName(p.name))}</th>`;
    }
  }
  html += `</tr><tr>`;
  for (const p of visibleProducts) {
    for (const g of visibleGeoList) {
      html += `<th class="subheader-th">${escapeHTML(g)}</th>`;
    }
  }
  html += `</tr></thead><tbody>`;

  const visibleProductSet = new Set(visibleProducts.map(p => p.name));
  for (const row of pageRows) {
    const hlClass = State.highlightFC && row.fc === State.highlightFC ? ' row-highlight' : '';
    html += `<tr class="${hlClass}">`;
    html += `<td>${escapeHTML(row.fc)}</td>`;
    html += `<td>${escapeHTML(row.description)}</td>`;
    for (let i = 0; i < data.products.length; i++) {
      if (!visibleProductSet.has(data.products[i].name)) continue;
      const cell = row.cells[i];
      for (const g of visibleGeoList) {
        const enabled = isEnabled(cell.geos[g]);
        html += `<td class="${enabled ? 'cell-both' : 'cell-unavailable'} text-center text-xs">${enabled ? 'Y' : '-'}</td>`;
      }
    }
    html += `</tr>`;
  }

  html += `</tbody></table></div>`;
  html += renderPagination(rows.length, 'catPage');
  main.innerHTML = html;

  State.highlightFC = null;

  setupCategoryTablePostRender(categoryName);

  document.getElementById('cat-filter-text').addEventListener('input', debounce(e => {
    State.filters.text = e.target.value;
    State.page = 1;
    renderCategoryTable(categoryName);
  }, 250));

  bindGeoToggleButtons(() => renderCategoryTable(categoryName));
}

function setupCategoryTablePostRender(categoryName) {
  // Fix sticky sub-header: set top = height of first thead row
  const thead = document.querySelector('.category-table thead');
  if (thead) {
    const row1 = thead.querySelector('tr:first-child');
    const row2 = thead.querySelector('tr:nth-child(2)');
    if (row1 && row2) {
      const h = row1.getBoundingClientRect().height;
      row2.querySelectorAll('th').forEach(th => { th.style.top = h + 'px'; });
    }
  }

  // Description column resizer
  const handle = document.getElementById('desc-resize-handle');
  const colEl  = document.querySelector('.category-table colgroup col:nth-child(2)');
  if (!handle || !colEl) return;

  let startX, startW;
  handle.addEventListener('mousedown', e => {
    startX = e.clientX;
    startW = parseFloat(colEl.style.width) || 200;
    handle.classList.add('dragging');
    document.body.style.cursor = 'col-resize';
    document.body.style.userSelect = 'none';

    const onMove = ev => {
      const newW = Math.max(80, Math.min(700, startW + (ev.clientX - startX)));
      State.descColWidth = newW;
      colEl.style.width = newW + 'px';
    };
    const onUp = () => {
      handle.classList.remove('dragging');
      document.body.style.cursor = '';
      document.body.style.userSelect = '';
      document.removeEventListener('mousemove', onMove);
      document.removeEventListener('mouseup', onUp);
    };
    document.addEventListener('mousemove', onMove);
    document.addEventListener('mouseup', onUp);
    e.preventDefault();
    e.stopPropagation();
  });
}

// =============================================================================
// Geo toggle buttons helper
// =============================================================================

function buildGeoToggleHTML(id) {
  const allActive  = State.visibleGeos.size === GEOS.length;
  const noneActive = State.visibleGeos.size === 0;
  let html = `<div class="geo-toggle-group region-toggle" id="${id}">`;
  html += `<button class="geo-action-btn geo-clear-btn${noneActive ? ' active' : ''}" data-geo-action="clear">Clear</button>`;
  html += `<button class="geo-action-btn geo-all-btn${allActive  ? ' active' : ''}" data-geo-action="all">All</button>`;
  html += `<span class="geo-divider"></span>`;
  for (const g of GEOS) {
    const active = State.visibleGeos.has(g);
    html += `<button class="region-btn${active ? ' active' : ''}" data-geo="${escapeAttr(g)}">${escapeHTML(g)}</button>`;
  }
  html += `</div>`;
  return html;
}

function bindGeoToggleButtons(rerender) {
  document.querySelectorAll('.geo-toggle-group [data-geo-action]').forEach(btn => {
    btn.addEventListener('click', () => {
      if (btn.dataset.geoAction === 'all') {
        State.visibleGeos = new Set(GEOS);
      } else {
        State.visibleGeos = new Set();
      }
      rerender();
    });
  });
  document.querySelectorAll('.geo-toggle-group .region-btn[data-geo]').forEach(btn => {
    btn.addEventListener('click', () => {
      const g = btn.dataset.geo;
      if (State.visibleGeos.has(g)) {
        State.visibleGeos.delete(g);
      } else {
        State.visibleGeos.add(g);
      }
      rerender();
    });
  });
}

// =============================================================================
// Search results view
// =============================================================================

function renderSearchResults(query) {
  const main = document.getElementById('main-content');
  if (!query) {
    main.innerHTML = `<div class="text-center py-20 text-gray-400"><p>Enter a search term to find Feature Codes.</p></div>`;
    return;
  }

  const q = query.toLowerCase();
  const results = AppData.rawData.filter(r =>
    r.hardwareFC.toLowerCase().includes(q) ||
    r.description.toLowerCase().includes(q)
  );

  const grouped = {};
  for (const r of results) {
    if (!grouped[r.category]) grouped[r.category] = [];
    grouped[r.category].push(r);
  }

  let html = `
    <div class="mb-4">
      <h2 class="text-2xl font-bold mb-1">Search Results</h2>
      <p class="text-gray-500 text-sm">Found ${results.length} results for "${escapeHTML(query)}" across ${Object.keys(grouped).length} categories.</p>
    </div>
  `;

  if (results.length === 0) {
    html += `<div class="text-center py-16 text-gray-400">No results found.</div>`;
  }

  for (const [cat, items] of Object.entries(grouped)) {
    html += `<div class="mb-6">`;
    html += `<h3 class="text-md font-semibold mb-2">
      <a href="#/category/${encodeURIComponent(cat)}" class="text-blue-600 hover:underline">${escapeHTML(cat)}</a>
      <span class="text-gray-400 text-sm font-normal ml-2">${items.length} results</span>
    </h3>`;
    html += `<div class="overflow-x-auto"><table class="data-table"><thead><tr>
      <th>FC</th><th>Description</th><th>Product</th><th>System</th><th>Geos</th>
    </tr></thead><tbody>`;
    for (const r of items.slice(0, 20)) {
      const enabledGeos = GEOS.filter(g => isEnabled(r.geos[g])).join(', ') || '-';
      html += `<tr class="cursor-pointer" onclick="navigateToFC('${escapeAttr(cat)}','${escapeAttr(r.hardwareFC)}')">
        <td class="font-mono font-medium">${highlightMatch(r.hardwareFC, query)}</td>
        <td style="white-space:normal;max-width:300px">${highlightMatch(r.description, query)}</td>
        <td class="text-xs">${escapeHTML(r.product)}</td>
        <td class="text-xs">${escapeHTML(r.system)}</td>
        <td class="text-xs ${isEnabledAny(r.geos) ? 'cell-both' : 'cell-unavailable'}">${escapeHTML(enabledGeos)}</td>
      </tr>`;
    }
    if (items.length > 20) {
      html += `<tr><td colspan="5" class="text-center text-gray-400 text-xs">... and ${items.length - 20} more. <a href="#/category/${encodeURIComponent(cat)}" class="text-blue-600 hover:underline">View category</a></td></tr>`;
    }
    html += `</tbody></table></div></div>`;
  }

  main.innerHTML = html;
}

function navigateToFC(category, fc) {
  State.highlightFC = fc;
  location.hash = `#/category/${encodeURIComponent(category)}`;
}

function highlightMatch(text, query) {
  if (!query) return escapeHTML(text);
  const escaped = escapeHTML(text);
  const regex   = new RegExp(`(${escapeRegex(query)})`, 'gi');
  return escaped.replace(regex, '<mark class="bg-yellow-200 rounded px-0.5">$1</mark>');
}

// =============================================================================
// README Info Modal
// =============================================================================

function renderInfoModal() {
  const content = document.getElementById('info-modal-content');
  let html = '';

  html += `<h3>Color Legend</h3>`;
  html += `<table><thead><tr><th>Status</th><th>Visual</th><th>Definition</th></tr></thead><tbody>`;
  html += `<tr><td>Y (Enabled)</td><td><span class="inline-block w-6 h-4 rounded status-both"></span></td><td>Feature Code is ENABLED in this geography</td></tr>`;
  html += `<tr><td>N</td><td><span class="inline-block w-6 h-4 rounded status-no"></span></td><td>Available in source data but NOT ENABLED</td></tr>`;
  html += `<tr><td>(empty)</td><td><span class="inline-block w-6 h-4 rounded status-unavailable"></span></td><td>Not available in source data</td></tr>`;
  html += `</tbody></table>`;

  html += `<h3>Geographies</h3>`;
  html += `<p>${GEOS.map(g => `<strong>${escapeHTML(g)}</strong>`).join(' · ')}</p>`;

  for (const item of AppData.readme) {
    if (item.type === 'section') {
      html += `<h3>${escapeHTML(item.text)}</h3>`;
    } else {
      html += `<p><strong>${escapeHTML(item.key)}:</strong> ${escapeHTML(item.value)}</p>`;
    }
  }

  content.innerHTML = html;
}

// =============================================================================
// Pagination
// =============================================================================

function renderPagination(totalItems, callbackName) {
  const totalPages = Math.max(1, Math.ceil(totalItems / PAGE_SIZE));
  if (totalPages <= 1) return '';

  let html = `<div class="pagination flex items-center justify-center gap-2 mt-4 py-3">`;
  html += `<button class="page-btn" onclick="${callbackName}(${State.page - 1})" ${State.page <= 1 ? 'disabled' : ''}>&laquo; Prev</button>`;

  const range = paginationRange(State.page, totalPages);
  for (const p of range) {
    if (p === '...') {
      html += `<span class="text-gray-400 px-1">...</span>`;
    } else {
      html += `<button class="page-btn${p === State.page ? ' active' : ''}" onclick="${callbackName}(${p})">${p}</button>`;
    }
  }

  html += `<button class="page-btn" onclick="${callbackName}(${State.page + 1})" ${State.page >= totalPages ? 'disabled' : ''}>Next &raquo;</button>`;
  html += `</div>`;
  return html;
}

function paginationRange(current, total) {
  if (total <= 7) return Array.from({ length: total }, (_, i) => i + 1);
  const pages = [];
  pages.push(1);
  if (current > 3) pages.push('...');
  for (let i = Math.max(2, current - 1); i <= Math.min(total - 1, current + 1); i++) pages.push(i);
  if (current < total - 2) pages.push('...');
  pages.push(total);
  return pages;
}

window.rawDataPage = function(page) {
  State.page = page;
  renderRawData();
  document.getElementById('main-content').scrollTop = 0;
};

window.catPage = function(page) {
  State.page = page;
  renderCategoryTable(State.currentCategory);
  document.getElementById('main-content').scrollTop = 0;
};

// =============================================================================
// Event listeners
// =============================================================================

function setupEventListeners() {
  window.addEventListener('hashchange', handleRoute);

  const searchInput = document.getElementById('global-search');
  searchInput.addEventListener('keydown', e => {
    if (e.key === 'Enter' && searchInput.value.trim()) {
      location.hash = `#/search?q=${encodeURIComponent(searchInput.value.trim())}`;
    }
  });

  document.getElementById('sidebar-filter').addEventListener('input', e => {
    filterSidebar(e.target.value);
  });

  document.getElementById('system-filter').addEventListener('input', e => {
    filterSystems(e.target.value);
  });

  document.getElementById('info-btn').addEventListener('click', () => {
    renderInfoModal();
    document.getElementById('info-modal').showModal();
  });

  // System sidebar: system action buttons + system select buttons
  document.getElementById('system-sidebar-content').addEventListener('click', e => {
    const actionBtn = e.target.closest('[data-sys-action]');
    if (actionBtn) {
      if (actionBtn.dataset.sysAction === 'clear') setPinnedSystem(null);
      else if (actionBtn.dataset.sysAction === 'all') setPinnedSystem('__ALL__');
      return;
    }
    const btn = e.target.closest('[data-sys]');
    if (btn) setPinnedSystem(btn.dataset.sys || null);
  });

  // Category sidebar: category action buttons
  document.getElementById('category-nav').addEventListener('click', e => {
    const catBtn = e.target.closest('[data-cat-action]');
    if (catBtn) {
      const action = catBtn.dataset.catAction;
      location.hash = action === 'all' ? '#/all-categories' : '#/no-category';
    }
  });

  document.getElementById('info-modal').addEventListener('click', e => {
    if (e.target === e.currentTarget) e.currentTarget.close();
  });

  document.addEventListener('keydown', e => {
    if (e.key === '/' && !['INPUT', 'TEXTAREA'].includes(document.activeElement.tagName)) {
      e.preventDefault();
      searchInput.focus();
    }
  });

  setupResizeHandles();
}

function closeSidebar() { /* no-op: sidebars are always visible */ }

// =============================================================================
// Resize handles
// =============================================================================

function setupResizeHandles() {
  makeResizable(
    document.getElementById('resize-1'),
    document.getElementById('system-sidebar')
  );
  makeResizable(
    document.getElementById('resize-2'),
    document.getElementById('category-sidebar')
  );
}

function makeResizable(handle, target) {
  if (!handle || !target) return;
  let startX, startWidth;

  handle.addEventListener('mousedown', e => {
    startX     = e.clientX;
    startWidth = target.getBoundingClientRect().width;
    handle.classList.add('dragging');
    document.body.style.cursor = 'col-resize';
    document.body.style.userSelect = 'none';

    const onMove = ev => {
      const newWidth = Math.max(120, Math.min(500, startWidth + (ev.clientX - startX)));
      target.style.width = newWidth + 'px';
    };
    const onUp = () => {
      handle.classList.remove('dragging');
      document.body.style.cursor = '';
      document.body.style.userSelect = '';
      document.removeEventListener('mousemove', onMove);
      document.removeEventListener('mouseup', onUp);
    };

    document.addEventListener('mousemove', onMove);
    document.addEventListener('mouseup', onUp);
    e.preventDefault();
  });
}

// =============================================================================
// Utilities
// =============================================================================

function getAvailableSystems() {
  const knownSystems = AppData.summaryByProduct.map(p => p.name);
  const orderMap     = new Map(COLUMN_ORDER.map((s, i) => [s, i]));
  return knownSystems.sort((a, b) => {
    const ai = orderMap.has(a) ? orderMap.get(a) : COLUMN_ORDER.length;
    const bi = orderMap.has(b) ? orderMap.get(b) : COLUMN_ORDER.length;
    return ai !== bi ? ai - bi : a.localeCompare(b);
  });
}

function computeCategoryBadges(systemShortName) {
  const badges = {};
  for (const r of AppData.rawData) {
    const sShort = r.system || shortProductName(r.product);
    if (sShort !== systemShortName) continue;
    if (!badges[r.category]) badges[r.category] = 0;
    if (isEnabledAny(r.geos)) badges[r.category]++;
  }
  return badges;
}

function setPinnedSystem(name) {
  State.pinnedSystem  = name || null;
  State.productFilter = (State.pinnedSystem && State.pinnedSystem !== '__ALL__')
    ? State.pinnedSystem : null;
  State.page = 1;
  renderSidebar();
  if (State.currentView === 'category' && State.currentCategory) {
    renderCategoryTable(State.currentCategory);
  } else if (State.currentView === 'all-categories') {
    renderAllCategoriesView();
  } else if (State.currentView === 'no-category') {
    renderNoCategoryView();
  }
}

function shortProductName(name) {
  if (!name) return '';
  const match = name.match(/\(([^)]+)\)/);
  return match ? match[1] : name;
}

function displaySystemName(name) {
  if (!name) return '';
  return name
    .replace(/\s*-\s*V\d+\s+SDI\b/gi, '') // remove "- V4 SDI", "- V3 SDI", etc.
    .replace(/\[[^\]]*\]/g, '')             // remove [anything in brackets]
    .replace(/\bThinkSystem\b/gi, '')       // remove ThinkSystem
    .replace(/\bSDI\b/gi, '')              // remove any remaining SDI
    .replace(/Integrated System/gi, 'IS')
    .replace(/Certified Node/gi, 'CN')
    .replace(/\s*-\s*$/g, '')              // remove trailing " - "
    .replace(/\s+/g, ' ')                  // collapse multiple spaces
    .trim();
}

function escapeHTML(str) {
  if (str == null) return '';
  return String(str).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function escapeAttr(str) {
  return escapeHTML(str).replace(/'/g, '&#39;');
}

function escapeRegex(str) {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function debounce(fn, ms) {
  let timer;
  return (...args) => {
    clearTimeout(timer);
    timer = setTimeout(() => fn(...args), ms);
  };
}
