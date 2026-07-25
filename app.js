'use strict';

/* ---------------------------------------------------------------------
 * Default data model — transcribed from ratecalculationHVP.xlsx
 * Sheets: 3 PLY, 5ply, 7 ply, 9 ply
 * ------------------------------------------------------------------- */

const STORAGE_KEY = 'rateBoxCalculatorState.v1';

function defaultState() {
  return {
    dims: { length: 100, width: 100, height: 100 },
    qty: 1,
    sheets: {
      '3ply': {
        label: '3 Ply',
        order: 0,
        deckalOffset: 10,
        cutting: { mode: 'manual', value: 44, offset: 50 },
        conversionRate: 0,
        wastagePct: 3,
        profitPct: 0,
        freight: 0,
        paperPrinting: 0,
        layers: [
          { name: 'Ply 1', type: 'ply', bf: 16, gsm: 120, takeUp: 1, rate: 37.5 },
          { name: 'Flute 1', type: 'flute', bf: 16, gsm: 120, takeUp: 1.4, rate: 37.5 },
          { name: 'Ply 2', type: 'ply', bf: 16, gsm: 120, takeUp: 1, rate: 37.5 },
        ],
      },
      '5ply': {
        label: '5 Ply',
        order: 1,
        deckalOffset: 25,
        cutting: { mode: 'auto', value: null, offset: 50 },
        conversionRate: 11,
        wastagePct: 3,
        profitPct: 0,
        freight: 0,
        paperPrinting: 0,
        layers: [
          { name: 'Ply 1', type: 'ply', bf: 22, gsm: 150, takeUp: 1, rate: 36.5 },
          { name: 'Flute 1', type: 'flute', bf: 20, gsm: 150, takeUp: 1.4, rate: 34.5 },
          { name: 'Ply 2', type: 'ply', bf: 20, gsm: 150, takeUp: 1, rate: 34.5 },
          { name: 'Flute 2', type: 'flute', bf: 20, gsm: 150, takeUp: 1.4, rate: 34.5 },
          { name: 'Ply 3', type: 'ply', bf: 20, gsm: 150, takeUp: 1, rate: 34.5 },
        ],
      },
      '7ply': {
        label: '7 Ply',
        order: 2,
        deckalOffset: 25,
        cutting: { mode: 'auto', value: null, offset: 50 },
        conversionRate: 12,
        wastagePct: 3,
        profitPct: 0,
        freight: 0,
        paperPrinting: 0,
        layers: [
          { name: 'Ply 1', type: 'ply', bf: 20, gsm: 180, takeUp: 1, rate: 30.5 },
          { name: 'Flute 1', type: 'flute', bf: 20, gsm: 150, takeUp: 1.4, rate: 30.5 },
          { name: 'Ply 2', type: 'ply', bf: 20, gsm: 150, takeUp: 1, rate: 30.5 },
          { name: 'Flute 2', type: 'flute', bf: 20, gsm: 150, takeUp: 1.4, rate: 30.5 },
          { name: 'Ply 3', type: 'ply', bf: 20, gsm: 150, takeUp: 1, rate: 30.5 },
          { name: 'Flute 3', type: 'flute', bf: 20, gsm: 150, takeUp: 1.4, rate: 30.5 },
          { name: 'Ply 4', type: 'ply', bf: 20, gsm: 180, takeUp: 1, rate: 30.5 },
        ],
      },
      '9ply': {
        label: '9 Ply',
        order: 3,
        deckalOffset: 25,
        cutting: { mode: 'auto', value: null, offset: 50 },
        conversionRate: 12,
        wastagePct: 3.5,
        profitPct: 0,
        freight: 0,
        paperPrinting: 0,
        layers: [
          { name: 'Ply 1', type: 'ply', bf: 18, gsm: 150, takeUp: 1, rate: 35.5 },
          { name: 'Flute 1', type: 'flute', bf: 18, gsm: 150, takeUp: 1.4, rate: 34 },
          { name: 'Ply 2', type: 'ply', bf: 18, gsm: 150, takeUp: 1, rate: 34 },
          { name: 'Flute 2', type: 'flute', bf: 18, gsm: 150, takeUp: 1.4, rate: 34 },
          { name: 'Ply 3', type: 'ply', bf: 18, gsm: 150, takeUp: 1, rate: 34 },
          { name: 'Flute 3', type: 'flute', bf: 18, gsm: 150, takeUp: 1.4, rate: 34 },
          { name: 'Ply 4', type: 'ply', bf: 18, gsm: 150, takeUp: 1, rate: 34 },
          { name: 'Flute 4', type: 'flute', bf: 18, gsm: 150, takeUp: 1.4, rate: 34 },
          { name: 'Ply 5', type: 'ply', bf: 18, gsm: 150, takeUp: 1, rate: 34 },
        ],
      },
    },
  };
}

let state = loadState();

function loadState() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return defaultState();
    const parsed = JSON.parse(raw);
    // shallow-merge safety: fall back to defaults for anything missing
    const def = defaultState();
    if (!parsed.sheets || !parsed.dims) return def;
    return parsed;
  } catch (e) {
    return defaultState();
  }
}

function saveState() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
  } catch (e) { /* storage unavailable — ignore */ }
}

/* ---------------------------------------------------------------------
 * Calculation engine — direct port of the Excel formulas
 * ------------------------------------------------------------------- */

function calcSheet(sheetKey) {
  const s = state.sheets[sheetKey];
  const { length, width, height } = state.dims;

  const E = (width + height + s.deckalOffset) / 25.4; // Deckal / sheet size
  const F = s.cutting.mode === 'auto'
    ? (length + width + s.cutting.offset) / 25.4
    : s.cutting.value; // Cutting size

  const rows = s.layers.map((layer) => {
    const bs = layer.type === 'ply'
      ? (layer.bf * layer.gsm) / 1000
      : (layer.bf * layer.gsm) / 1000 / 2;
    const weight = (layer.takeUp * layer.gsm * F * E) / 1550 / 1000 * 2;
    const paperCost = weight * layer.rate;
    const conversionCost = weight * s.conversionRate;
    const wastage = paperCost * (s.wastagePct / 100);
    const rowTotal = paperCost + conversionCost + wastage;
    return { ...layer, bs, weight, paperCost, conversionCost, wastage, rowTotal };
  });

  const totals = rows.reduce((acc, r) => ({
    bs: acc.bs + r.bs,
    weight: acc.weight + r.weight,
    paperCost: acc.paperCost + r.paperCost,
    conversionCost: acc.conversionCost + r.conversionCost,
    wastage: acc.wastage + r.wastage,
  }), { bs: 0, weight: 0, paperCost: 0, conversionCost: 0, wastage: 0 });

  const materialSubtotal = totals.paperCost + totals.conversionCost + totals.wastage;
  const profit = materialSubtotal * ((s.profitPct || 0) / 100);
  const grandTotal = materialSubtotal + profit + (s.freight || 0) + (s.paperPrinting || 0);

  return { E, F, rows, totals, materialSubtotal, profit, grandTotal };
}

function calcAll() {
  const out = {};
  for (const key of Object.keys(state.sheets)) out[key] = calcSheet(key);
  return out;
}

/* ---------------------------------------------------------------------
 * Formatting helpers
 * ------------------------------------------------------------------- */

const fmt = (n, d = 4) => (Number.isFinite(n) ? n.toFixed(d) : '—');
const fmtMoney = (n, d = 2) => (Number.isFinite(n) ? '₹' + n.toFixed(d) : '—');

/* ---------------------------------------------------------------------
 * DOM building (built once; only computed spans are updated afterwards)
 * ------------------------------------------------------------------- */

const sheetOrder = Object.keys(state.sheets).sort(
  (a, b) => state.sheets[a].order - state.sheets[b].order
);

function buildUI() {
  bindDimInputs();
  buildSummaryGrid();
  buildSheetSections();
  applyStateToInputs();
  render();
}

function bindDimInputs() {
  document.getElementById('dim-length').addEventListener('input', (e) => {
    state.dims.length = parseFloat(e.target.value) || 0;
    saveState(); render();
  });
  document.getElementById('dim-width').addEventListener('input', (e) => {
    state.dims.width = parseFloat(e.target.value) || 0;
    saveState(); render();
  });
  document.getElementById('dim-height').addEventListener('input', (e) => {
    state.dims.height = parseFloat(e.target.value) || 0;
    saveState(); render();
  });
  document.getElementById('qty').addEventListener('input', (e) => {
    state.qty = parseInt(e.target.value, 10) || 1;
    saveState(); render();
  });
}

function buildSummaryGrid() {
  const grid = document.getElementById('summary-grid');
  grid.innerHTML = '';
  sheetOrder.forEach((key) => {
    const tile = document.createElement('div');
    tile.className = 'summary-tile';
    tile.id = `summary-tile-${key}`;
    tile.innerHTML = `
      <span class="badge hidden" id="badge-${key}">BEST VALUE</span>
      <div class="name">${state.sheets[key].label}</div>
      <div class="price" id="summary-price-${key}">—</div>
      <div class="batch" id="summary-batch-${key}"></div>
    `;
    grid.appendChild(tile);
  });
}

function buildSheetSections() {
  const container = document.getElementById('sheets-container');
  container.innerHTML = '';
  const template = document.getElementById('layer-row-template');

  sheetOrder.forEach((key) => {
    const s = state.sheets[key];
    const details = document.createElement('details');
    details.className = 'sheet-section';
    details.id = `sheet-${key}`;

    const summary = document.createElement('summary');
    summary.innerHTML = `<span>${s.label}</span><span class="sheet-total" id="sheet-summary-total-${key}">—</span>`;
    details.appendChild(summary);

    const body = document.createElement('div');
    body.className = 'sheet-body';

    // Settings row
    const settings = document.createElement('div');
    settings.className = 'settings-row';
    let settingsHtml = `
      <label>Conversion Cost/Kg (₹)
        <input type="number" step="any" data-sheet="${key}" data-setting="conversionRate" />
      </label>
      <label>Wastage %
        <input type="number" step="any" data-sheet="${key}" data-setting="wastagePct" />
      </label>
    `;
    if (key === '3ply') {
      settingsHtml += `
      <label>Profit %
        <input type="number" step="any" data-sheet="${key}" data-setting="profitPct" />
      </label>`;
    }
    settingsHtml += `
      <label>Freight (₹/box)
        <input type="number" step="any" data-sheet="${key}" data-setting="freight" />
      </label>
      <label>Paper Printing (₹/box)
        <input type="number" step="any" data-sheet="${key}" data-setting="paperPrinting" />
      </label>
    `;
    if (s.cutting.mode === 'manual') {
      settingsHtml += `
      <label>Cutting Size (in) <span class="hint">manual</span>
        <input type="number" step="any" data-sheet="${key}" data-setting="cuttingValue" />
      </label>`;
    }
    settings.innerHTML = settingsHtml;
    body.appendChild(settings);

    // Layer cards
    s.layers.forEach((layer, idx) => {
      const node = template.content.cloneNode(true);
      const card = node.querySelector('.layer-card');
      card.id = `layer-${key}-${idx}`;
      node.querySelector('.layer-title').textContent = `${layer.name} (${layer.type})`;
      node.querySelectorAll('[data-field]').forEach((input) => {
        input.dataset.sheet = key;
        input.dataset.layer = String(idx);
      });
      body.appendChild(node);
    });

    // Sheet totals
    const totals = document.createElement('div');
    totals.className = 'sheet-totals';
    totals.innerHTML = `
      <span>Total Weight (kg) <b id="tot-${key}-weight"></b></span>
      <span>Paper Cost <b id="tot-${key}-paperCost"></b></span>
      <span>Conversion <b id="tot-${key}-conversionCost"></b></span>
      <span>Wastage <b id="tot-${key}-wastage"></b></span>
      <span>Profit <b id="tot-${key}-profit"></b></span>
      <span>Freight + Printing <b id="tot-${key}-addons"></b></span>
      <span>Grand Total / Box <b id="tot-${key}-grandTotal"></b></span>
    `;
    body.appendChild(totals);

    details.appendChild(body);
    container.appendChild(details);
  });

  // event delegation for all sheet inputs
  container.addEventListener('input', onSheetInputChange);
}

function onSheetInputChange(e) {
  const t = e.target;
  const key = t.dataset.sheet;
  if (!key) return;
  const value = parseFloat(t.value);
  const num = Number.isFinite(value) ? value : 0;

  if (t.dataset.setting) {
    if (t.dataset.setting === 'cuttingValue') {
      state.sheets[key].cutting.value = num;
    } else {
      state.sheets[key][t.dataset.setting] = num;
    }
  } else if (t.dataset.field && t.dataset.layer !== undefined) {
    state.sheets[key].layers[Number(t.dataset.layer)][t.dataset.field] = num;
  }
  saveState();
  render();
}

/* ---------------------------------------------------------------------
 * Apply current state to input values (init + reset)
 * ------------------------------------------------------------------- */

function applyStateToInputs() {
  document.getElementById('dim-length').value = state.dims.length;
  document.getElementById('dim-width').value = state.dims.width;
  document.getElementById('dim-height').value = state.dims.height;
  document.getElementById('qty').value = state.qty;

  sheetOrder.forEach((key) => {
    const s = state.sheets[key];
    document.querySelectorAll(`[data-sheet="${key}"][data-setting]`).forEach((input) => {
      const setting = input.dataset.setting;
      input.value = setting === 'cuttingValue' ? s.cutting.value : s[setting];
    });
    s.layers.forEach((layer, idx) => {
      document.querySelectorAll(`[data-sheet="${key}"][data-layer="${idx}"][data-field]`).forEach((input) => {
        input.value = layer[input.dataset.field];
      });
    });
  });
}

/* ---------------------------------------------------------------------
 * Render computed outputs (does NOT touch input elements -> no focus loss)
 * ------------------------------------------------------------------- */

let lastResults = null;

function render() {
  const results = calcAll();
  lastResults = results;

  // find cheapest
  let bestKey = null;
  let bestVal = Infinity;
  sheetOrder.forEach((key) => {
    if (results[key].grandTotal < bestVal) {
      bestVal = results[key].grandTotal;
      bestKey = key;
    }
  });

  sheetOrder.forEach((key) => {
    const r = results[key];
    const s = state.sheets[key];

    // summary tile
    document.getElementById(`summary-price-${key}`).textContent = fmtMoney(r.grandTotal);
    document.getElementById(`summary-batch-${key}`).textContent =
      state.qty > 1 ? `Batch (${state.qty}): ${fmtMoney(r.grandTotal * state.qty)}` : '';
    document.getElementById(`summary-tile-${key}`).classList.toggle('best', key === bestKey);
    document.getElementById(`badge-${key}`).classList.toggle('hidden', key !== bestKey);

    // sheet header total
    document.getElementById(`sheet-summary-total-${key}`).textContent = fmtMoney(r.grandTotal);

    // per-layer outputs
    r.rows.forEach((row, idx) => {
      const card = document.getElementById(`layer-${key}-${idx}`);
      if (!card) return;
      card.querySelector('[data-out="bs"]').textContent = fmt(row.bs, 3);
      card.querySelector('[data-out="weight"]').textContent = fmt(row.weight, 5);
      card.querySelector('[data-out="paperCost"]').textContent = fmtMoney(row.paperCost, 4);
      card.querySelector('[data-out="conversionCost"]').textContent = fmtMoney(row.conversionCost, 4);
      card.querySelector('[data-out="wastage"]').textContent = fmtMoney(row.wastage, 4);
      card.querySelector('[data-out="rowTotal"]').textContent = fmtMoney(row.rowTotal, 4);
    });

    // sheet totals
    document.getElementById(`tot-${key}-weight`).textContent = fmt(r.totals.weight, 5);
    document.getElementById(`tot-${key}-paperCost`).textContent = fmtMoney(r.totals.paperCost, 4);
    document.getElementById(`tot-${key}-conversionCost`).textContent = fmtMoney(r.totals.conversionCost, 4);
    document.getElementById(`tot-${key}-wastage`).textContent = fmtMoney(r.totals.wastage, 4);
    document.getElementById(`tot-${key}-profit`).textContent = fmtMoney(r.profit, 4);
    document.getElementById(`tot-${key}-addons`).textContent = fmtMoney((s.freight || 0) + (s.paperPrinting || 0), 2);
    document.getElementById(`tot-${key}-grandTotal`).textContent = fmtMoney(r.grandTotal, 4);
  });
}

/* ---------------------------------------------------------------------
 * CSV export
 * ------------------------------------------------------------------- */

function csvCell(v) {
  if (v === null || v === undefined) return '';
  const s = String(v);
  return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}

function buildCsv() {
  const results = lastResults || calcAll();
  const lines = [];
  lines.push(['Rate Box Calculator Report'].map(csvCell).join(','));
  lines.push(['Generated', new Date().toLocaleString()].map(csvCell).join(','));
  lines.push([]);
  lines.push(['Box Dimensions (mm)'].map(csvCell).join(','));
  lines.push(['Length', state.dims.length].map(csvCell).join(','));
  lines.push(['Width', state.dims.width].map(csvCell).join(','));
  lines.push(['Height', state.dims.height].map(csvCell).join(','));
  lines.push(['Quantity', state.qty].map(csvCell).join(','));
  lines.push([]);

  sheetOrder.forEach((key) => {
    const s = state.sheets[key];
    const r = results[key];
    lines.push([s.label].map(csvCell).join(','));
    lines.push(['Deckal (Sheet Size, in)', fmt(r.E, 4)].map(csvCell).join(','));
    lines.push(['Cutting Size (in)', fmt(r.F, 4)].map(csvCell).join(','));
    lines.push(['Conversion Cost/Kg', s.conversionRate, 'Wastage %', s.wastagePct,
      'Profit %', s.profitPct, 'Freight', s.freight, 'Paper Printing', s.paperPrinting]
      .map(csvCell).join(','));
    lines.push(['Layer', 'Type', 'BF', 'GSM', 'Take-up', 'Rate/Kg', 'BS', 'Weight(kg)',
      'Paper Cost', 'Conversion Cost', 'Wastage', 'Row Total'].map(csvCell).join(','));
    r.rows.forEach((row) => {
      lines.push([
        row.name, row.type, row.bf, row.gsm, row.takeUp, row.rate,
        fmt(row.bs, 4), fmt(row.weight, 6), fmt(row.paperCost, 4),
        fmt(row.conversionCost, 4), fmt(row.wastage, 4), fmt(row.rowTotal, 4),
      ].map(csvCell).join(','));
    });
    lines.push(['TOTAL', '', '', '', '', '',
      fmt(r.totals.bs, 4), fmt(r.totals.weight, 6), fmt(r.totals.paperCost, 4),
      fmt(r.totals.conversionCost, 4), fmt(r.totals.wastage, 4), ''].map(csvCell).join(','));
    lines.push(['Material Subtotal', fmt(r.materialSubtotal, 4)].map(csvCell).join(','));
    lines.push(['Profit', fmt(r.profit, 4)].map(csvCell).join(','));
    lines.push(['Grand Total / Box', fmt(r.grandTotal, 4)].map(csvCell).join(','));
    lines.push(['Batch Total', fmt(r.grandTotal * state.qty, 2)].map(csvCell).join(','));
    lines.push([]);
  });

  lines.push(['SUMMARY']);
  lines.push(['Sheet', 'Total Cost / Box (₹)', 'Quantity', 'Batch Total (₹)'].map(csvCell).join(','));
  sheetOrder.forEach((key) => {
    const s = state.sheets[key];
    const r = results[key];
    lines.push([s.label, fmt(r.grandTotal, 4), state.qty, fmt(r.grandTotal * state.qty, 2)]
      .map(csvCell).join(','));
  });

  return lines.join('\n');
}

function downloadCsv() {
  const csv = buildCsv();
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const stamp = new Date().toISOString().slice(0, 19).replace(/[:T]/g, '-');
  a.href = url;
  a.download = `rate-box-report-${stamp}.csv`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

/* ---------------------------------------------------------------------
 * Actions
 * ------------------------------------------------------------------- */

function wireActions() {
  document.getElementById('downloadCsvBtn').addEventListener('click', downloadCsv);
  document.getElementById('printBtn').addEventListener('click', () => window.print());
  document.getElementById('resetBtn').addEventListener('click', () => {
    if (!confirm('Reset all values to the original Excel defaults? This clears your saved inputs.')) return;
    state = defaultState();
    saveState();
    applyStateToInputs();
    render();
  });
}

/* ---------------------------------------------------------------------
 * PWA: install prompt + service worker registration
 * ------------------------------------------------------------------- */

let deferredInstallPrompt = null;

window.addEventListener('beforeinstallprompt', (e) => {
  e.preventDefault();
  deferredInstallPrompt = e;
  document.getElementById('installBtn').classList.remove('hidden');
});

function wireInstallButton() {
  const btn = document.getElementById('installBtn');
  btn.addEventListener('click', async () => {
    if (!deferredInstallPrompt) return;
    deferredInstallPrompt.prompt();
    await deferredInstallPrompt.userChoice;
    deferredInstallPrompt = null;
    btn.classList.add('hidden');
  });
}

function registerServiceWorker() {
  if ('serviceWorker' in navigator) {
    window.addEventListener('load', () => {
      navigator.serviceWorker.register('service-worker.js').catch(() => {});
    });
  }
}

/* ---------------------------------------------------------------------
 * Init
 * ------------------------------------------------------------------- */

document.addEventListener('DOMContentLoaded', () => {
  buildUI();
  wireActions();
  wireInstallButton();
  registerServiceWorker();
});
