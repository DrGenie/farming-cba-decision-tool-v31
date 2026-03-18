(() => {
  'use strict';

  const $ = (id) => document.getElementById(id);
  const setText = (id, value) => { const el = $(id); if (el) el.textContent = value; };
  const setHtml = (id, value) => { const el = $(id); if (el) el.innerHTML = value; };
  const setClass = (id, value) => { const el = $(id); if (el) el.className = value; };
  const state = {
    workbookName: '-',
    sheetName: '-',
    cleanedRows: [],
    grouped: [],
    validation: [],
    ranking: [],
    sensitivity: [],
    selectedControl: null,
    selectedTreatment: null,
    sideA: null,
    sideB: null,
    lastRun: null
  };

  const COST_HEADERS = [
    'Seed Cost ($/ha)','Labour: Family ($/ha)','Labour: Amendment Application ($/ha)','Labour: Hired Clearing ($/ha)','Labour: Hired Tillage ($/ha)',
    'Labour: Hired Seeding/Sowing ($/ha)','Labour: Hired Weeding ($/ha)','Labour: Hired Harvesting ($/ha)','Labour: Hired Transportation ($/ha)','Labour: Other ($/ha)',
    'Machinery: Tillage ($/ha)','Machinery: Amendment Application ($/ha)','Machinery: Sowing ($/ha)','Machinery: Weeding ($/ha)','Machinery: Harvesting ($/ha)',
    'Machinery: Transport ($/ha)','Machinery: Other ($/ha)','Fertiliser Total Cost ($/ha)','Herbicide Total Cost ($/ha)','Fungicide Total Cost ($/ha)',
    'Insecticide Total Cost ($/ha)','Pesticides Total Cost ($/ha)','Fuel Total Cost ($/ha)','Marketing Total Cost ($/ha)','Repairs and Maintenance ($/ha)',
    'Support Services ($/ha)','Electricity ($/ha)','Water ($/ha)','Insurance Services ($/ha)','Overheads ($/ha)','Interest Paid on Loans ($/ha)',
    'Structure Maintenance ($/ha)','Other Direct Costs ($/ha)'
  ];

  function escapeHtml(v) {
    return String(v ?? '').replace(/[&<>"']/g, (m) => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[m]));
  }
  function n(v) {
    if (v === null || v === undefined || v === '') return null;
    const x = Number(String(v).replace(/,/g, '').trim());
    return Number.isFinite(x) ? x : null;
  }
  function fmtMoney(v) { return v === null || v === undefined || Number.isNaN(v) ? '-' : new Intl.NumberFormat('en-AU', { style:'currency', currency:'AUD', maximumFractionDigits:2 }).format(v); }
  function fmtNum(v, d=2) { return v === null || v === undefined || Number.isNaN(v) ? '-' : Number(v).toLocaleString('en-AU', { minimumFractionDigits:d, maximumFractionDigits:d }); }
  function fmtPct(v) { return v === null || v === undefined || Number.isNaN(v) ? '-' : `${fmtNum(v, 1)}%`; }

  function toast(title, message, kind='info') {
    const stack = $('toastStack'); if (!stack) return;
    const el = document.createElement('div'); el.className = `toast ${kind}`;
    el.innerHTML = `<div class="title">${escapeHtml(title)}</div><div>${escapeHtml(message)}</div>`;
    stack.appendChild(el);
    window.setTimeout(() => { el.style.opacity = '0'; el.style.transform = 'translateY(8px)'; setTimeout(() => el.remove(), 180); }, 4200);
  }

  function activateTab(name) {
    document.querySelectorAll('.tab').forEach((b) => b.classList.toggle('active', b.dataset.tab === name));
    document.querySelectorAll('.panel').forEach((p) => p.classList.toggle('active', p.id === `tab-${name}`));
  }

  async function inflateRaw(data) {
    const ds = new DecompressionStream('deflate-raw');
    const stream = new Blob([data]).stream().pipeThrough(ds);
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  function readU16(view, o) { return view.getUint16(o, true); }
  function readU32(view, o) { return view.getUint32(o, true); }
  function decode(bytes) { return new TextDecoder('utf-8').decode(bytes); }

  async function unzipEntries(arrayBuffer) {
    const view = new DataView(arrayBuffer);
    const bytes = new Uint8Array(arrayBuffer);
    let eocd = -1;
    for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 66000); i--) {
      if (readU32(view, i) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('The workbook structure could not be read. Please save the Excel file and upload it again.');
    const cdOffset = readU32(view, eocd + 16);
    const total = readU16(view, eocd + 10);
    let p = cdOffset;
    const out = new Map();
    for (let i = 0; i < total; i++) {
      if (readU32(view, p) !== 0x02014b50) break;
      const method = readU16(view, p + 10);
      const compSize = readU32(view, p + 20);
      const nameLen = readU16(view, p + 28);
      const extraLen = readU16(view, p + 30);
      const commentLen = readU16(view, p + 32);
      const localOffset = readU32(view, p + 42);
      const name = decode(bytes.slice(p + 46, p + 46 + nameLen));
      const localNameLen = readU16(view, localOffset + 26);
      const localExtraLen = readU16(view, localOffset + 28);
      const start = localOffset + 30 + localNameLen + localExtraLen;
      let content = bytes.slice(start, start + compSize);
      if (method === 8) content = await inflateRaw(content);
      else if (method !== 0) throw new Error('The workbook uses a compression method that this browser could not read.');
      out.set(name, decode(content));
      p += 46 + nameLen + extraLen + commentLen;
    }
    return out;
  }

  function xmlText(s) {
    return String(s || '').replace(/<[^>]+>/g, '').replace(/&amp;/g,'&').replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&#39;/g,"'");
  }

  function sharedStrings(xml) {
    if (!xml) return [];
    const list = [];
    const items = xml.match(/<si[\s\S]*?<\/si>/g) || [];
    items.forEach((si) => {
      const parts = [...si.matchAll(/<t(?:\s+xml:space="preserve")?>([\s\S]*?)<\/t>/g)].map((m) => xmlText(m[1]));
      list.push(parts.join(''));
    });
    return list;
  }

  function normaliseXlsxPath(target) {
    const raw = String(target || '').replace(/\\/g, '/');
    if (!raw) return '';
    if (raw.startsWith('/')) return raw.slice(1);
    if (raw.startsWith('xl/')) return raw;
    return `xl/${raw}`.replace(/\/+/g, '/');
  }

  function workbookSheets(workbookXml, relsXml) {
    const rels = {};
    const relTags = relsXml.match(/<Relationship\b[^>]*\/>/g) || [];
    relTags.forEach((tag) => {
      const id = (tag.match(/\bId="([^"]+)"/) || [])[1];
      const target = (tag.match(/\bTarget="([^"]+)"/) || [])[1];
      if (id && target) rels[id] = normaliseXlsxPath(target);
    });
    return [...workbookXml.matchAll(/<sheet[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"/g)].map((m) => ({ name:m[1], path: rels[m[2]] }));
  }

  function colIndex(ref) {
    const letters = ref.replace(/[0-9]/g,''); let x = 0;
    for (let i=0;i<letters.length;i++) x = x*26 + (letters.charCodeAt(i)-64);
    return x-1;
  }

  function parseSheet(xml, sst) {
    const rows = [];
    const rowXml = xml.match(/<row[\s\S]*?<\/row>/g) || [];
    rowXml.forEach((rx) => {
      const row = [];
      const cells = rx.match(/<c[\s\S]*?<\/c>/g) || [];
      cells.forEach((cx) => {
        const ref = (cx.match(/ r="([A-Z]+[0-9]+)"/) || [])[1];
        if (!ref) return;
        const idx = colIndex(ref);
        const t = (cx.match(/ t="([^"]+)"/) || [])[1] || 'n';
        const inline = cx.match(/<is>[\s\S]*?<t(?:\s+xml:space="preserve")?>([\s\S]*?)<\/t>[\s\S]*?<\/is>/);
        let value = '';
        if (inline) value = xmlText(inline[1]);
        else {
          const raw = (cx.match(/<v>([\s\S]*?)<\/v>/) || [])[1] || '';
          value = xmlText(raw);
          if (t === 's') value = sst[Number(value)] ?? '';
          if (t === 'b') value = value === '1' ? 'TRUE' : 'FALSE';
        }
        row[idx] = value;
      });
      rows.push(row);
    });
    return rows;
  }

  async function readWorkbook(fileOrBuffer) {
    const buffer = fileOrBuffer instanceof ArrayBuffer ? fileOrBuffer : await fileOrBuffer.arrayBuffer();
    const files = await unzipEntries(buffer);
    const workbookXml = files.get('xl/workbook.xml');
    const relsXml = files.get('xl/_rels/workbook.xml.rels');
    if (!workbookXml || !relsXml) throw new Error('The workbook did not contain the required Excel files.');
    const sst = sharedStrings(files.get('xl/sharedStrings.xml'));
    const sheets = workbookSheets(workbookXml, relsXml);
    const target = sheets.find((s) => s.name === 'Trial_Data') || sheets[0];
    if (!target || !target.path || !files.get(target.path)) throw new Error('The Trial_Data sheet could not be found.');
    return { sheetName: target.name, rows: parseSheet(files.get(target.path), sst) };
  }

  function findHeaderRow(rows) {
    for (let i = 0; i < Math.min(rows.length, 25); i++) {
      const row = rows[i].map((v) => String(v || '').trim());
      if (row.includes('Treatment ID') && row.includes('Treatment Name')) return i;
    }
    return -1;
  }

  function boolish(v) {
    const s = String(v ?? '').trim().toLowerCase();
    return ['true','1','yes','y'].includes(s);
  }

  function standardiseRows(rows) {
    const headerIndex = findHeaderRow(rows);
    if (headerIndex < 0) throw new Error('The workbook could not find the standard header row. Please use the standard template file.');
    const headers = rows[headerIndex].map((h) => String(h || '').trim());
    const idx = Object.fromEntries(headers.map((h, i) => [h, i]));
    const needed = ['Treatment ID','Replicate ID','Treatment Name','Practice Change Label','Is Control (TRUE/FALSE)','Crop Yield (t/ha)','Total Direct Costs ($/ha)'];
    const missing = needed.filter((h) => !(h in idx));
    if (missing.length) throw new Error(`Missing required columns: ${missing.join(', ')}`);
    const cleaned = [];
    for (let r = headerIndex + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      const treatmentName = String(row[idx['Treatment Name']] || '').trim();
      const treatmentId = String(row[idx['Treatment ID']] || '').trim();
      const replicateId = String(row[idx['Replicate ID']] || '').trim();
      if (!treatmentName && !treatmentId && !replicateId) continue;
      let totalDirectCosts = n(row[idx['Total Direct Costs ($/ha)']]);
      if (totalDirectCosts === null) {
        totalDirectCosts = COST_HEADERS.reduce((sum, h) => sum + (n(row[idx[h]]) || 0), 0);
      }
      cleaned.push({
        treatmentId,
        replicateId,
        treatmentName,
        practiceLabel: String(row[idx['Practice Change Label']] || '').trim(),
        isControl: boolish(row[idx['Is Control (TRUE/FALSE)']]),
        cropYield: n(row[idx['Crop Yield (t/ha)']]),
        totalDirectCosts
      });
    }
    if (!cleaned.length) throw new Error('The workbook did not contain any completed data rows.');
    return cleaned;
  }

  function validate(rows) {
    const msgs = [];
    if (!rows.some((r) => r.isControl)) msgs.push('No control rows were marked TRUE.');
    const names = new Map();
    rows.forEach((r) => {
      if (!r.treatmentName) msgs.push(`A row is missing Treatment Name.`);
      if (r.cropYield === null) msgs.push(`Yield is missing for treatment ${r.treatmentName || r.treatmentId || 'unknown'}.`);
      if (r.totalDirectCosts === null) msgs.push(`Direct costs are missing for treatment ${r.treatmentName || r.treatmentId || 'unknown'}.`);
      if (!names.has(r.treatmentId)) names.set(r.treatmentId, new Set());
      names.get(r.treatmentId).add(r.treatmentName);
    });
    names.forEach((set, id) => { if (id && set.size > 1) msgs.push(`Treatment ID ${id} is linked to more than one treatment name.`); });
    return [...new Set(msgs)].slice(0, 12);
  }

  function group(rows) {
    const map = new Map();
    rows.forEach((r) => {
      const key = r.treatmentName || r.treatmentId;
      if (!map.has(key)) map.set(key, { treatmentName:key, treatmentId:r.treatmentId, practiceLabel:r.practiceLabel, isControl:r.isControl, rows:[] });
      const g = map.get(key); g.rows.push(r); g.isControl = g.isControl || r.isControl;
    });
    return [...map.values()].map((g) => {
      const y = g.rows.map((r) => r.cropYield).filter((v) => v !== null);
      const c = g.rows.map((r) => r.totalDirectCosts).filter((v) => v !== null);
      return {
        treatmentName: g.treatmentName,
        treatmentId: g.treatmentId,
        practiceLabel: g.practiceLabel,
        isControl: g.isControl,
        avgYield: y.length ? y.reduce((a,b) => a+b,0)/y.length : null,
        avgCost: c.length ? c.reduce((a,b) => a+b,0)/c.length : null,
        replicateCount: g.rows.length
      };
    });
  }

  function populateSelect(el, items, selected) {
    if (!el) return;
    el.innerHTML = '';
    items.forEach((item) => {
      const o = document.createElement('option');
      const value = typeof item === 'string' ? item : item.treatmentName;
      o.value = value; o.textContent = value; if (value === selected) o.selected = true; el.appendChild(o);
    });
  }

  function updateSummary() {
    setText('workbookName', state.workbookName);
    setText('sheetName', state.sheetName);
    setText('rowsCount', String(state.cleanedRows.length || '-'));
    setText('treatmentsCount', String(state.grouped.length || '-'));
    setText('controlsCount', String(state.cleanedRows.filter((r) => r.isControl).length || '-'));
    setText('yieldCount', String(state.cleanedRows.filter((r) => r.cropYield !== null).length || '-'));
    const box = $('validationBox');
    if (!box) return;
    if (!state.cleanedRows.length) { box.className = 'message info'; box.textContent = 'Upload a workbook to see validation messages.'; return; }
    if (state.validation.length) {
      box.className = 'message warning';
      box.innerHTML = state.validation.map((m) => `<div>${escapeHtml(m)}</div>`).join('');
    } else {
      box.className = 'message info';
      box.textContent = 'The workbook was read successfully and passed the main validation checks.';
    }
  }

  function renderPreview(rows) {
    const thead = document.querySelector('#previewTable thead');
    const tbody = document.querySelector('#previewTable tbody');
    if (!thead || !tbody) return;
    const cols = ['Treatment ID','Replicate ID','Treatment Name','Practice Change Label','Is Control','Crop Yield (t/ha)','Total Direct Costs ($/ha)'];
    thead.innerHTML = `<tr>${cols.map((c) => `<th>${escapeHtml(c)}</th>`).join('')}</tr>`;
    tbody.innerHTML = '';
    rows.slice(0, 14).forEach((r) => {
      const tr = document.createElement('tr');
      tr.innerHTML = `<td>${escapeHtml(r.treatmentId)}</td><td>${escapeHtml(r.replicateId)}</td><td>${escapeHtml(r.treatmentName)}</td><td>${escapeHtml(r.practiceLabel)}</td><td>${r.isControl ? 'TRUE' : 'FALSE'}</td><td>${fmtNum(r.cropYield,2)}</td><td>${fmtMoney(r.totalDirectCosts)}</td>`;
      tbody.appendChild(tr);
    });
  }

  function refreshSelectors() {
    const all = state.grouped;
    if (!all.length) return;
    const controls = all.filter((x) => x.isControl);
    const nonControls = all.filter((x) => !x.isControl);
    state.selectedControl = controls.find((x) => x.treatmentName === state.selectedControl)?.treatmentName || controls[0]?.treatmentName || all[0].treatmentName;
    state.selectedTreatment = nonControls.find((x) => x.treatmentName === state.selectedTreatment)?.treatmentName || nonControls[0]?.treatmentName || all[0].treatmentName;
    state.sideA = all.find((x) => x.treatmentName === state.sideA)?.treatmentName || all[0].treatmentName;
    state.sideB = all.find((x) => x.treatmentName === state.sideB)?.treatmentName || all[Math.min(1, all.length - 1)].treatmentName;
    populateSelect($('controlSelect'), controls.length ? controls : all, state.selectedControl);
    populateSelect($('treatmentSelect'), nonControls.length ? nonControls : all, state.selectedTreatment);
    populateSelect($('sideTreatmentA'), all, state.sideA);
    populateSelect($('sideTreatmentB'), all, state.sideB);
  }

  function currentMode() { return document.querySelector('input[name="compareMode"]:checked')?.value || 'control'; }

  function discountSchedule() {
    const years = Math.max(1, n($('analysisYears').value) || 10);
    const mode = $('discountMode').value;
    const initial = (n($('discountInitial').value) || 0) / 100;
    const later = (n($('discountLater').value) || 0) / 100;
    const switchYear = Math.max(1, n($('discountSwitchYear').value) || 1);
    const rates = [];
    for (let y = 1; y <= years; y++) {
      if (mode === 'constant') rates.push(initial);
      else rates.push(y <= switchYear ? initial : later);
    }
    return { years, mode, initial, later, switchYear, rates };
  }
  function describeSchedule(s) {
    if (s.mode === 'constant') return `Constant annual discount rate of ${fmtNum(s.initial * 100, 1)}%.`;
    const label = s.mode === 'increasing' ? 'Increasing' : 'Declining';
    return `${label} schedule with ${fmtNum(s.initial*100,1)}% up to year ${s.switchYear}, then ${fmtNum(s.later*100,1)}% from year ${s.switchYear + 1}.`;
  }
  function pvFactor(rates) {
    let total = 0, disc = 1;
    for (const r of rates) { disc *= 1 + r; total += 1 / disc; }
    return total;
  }
  function computeMetrics(avgYield, avgCost, sched, price, benefitAdj=0, costAdj=0) {
    if (avgYield === null || avgCost === null) return null;
    const factor = pvFactor(sched.rates);
    const annualBenefits = avgYield * price * (1 + benefitAdj / 100);
    const annualCosts = avgCost * (1 + costAdj / 100);
    const pvBenefits = annualBenefits * factor;
    const pvCosts = annualCosts * factor;
    const npv = pvBenefits - pvCosts;
    const bcr = pvCosts === 0 ? null : pvBenefits / pvCosts;
    const gpm = pvBenefits === 0 ? null : ((pvBenefits - pvCosts) / pvBenefits) * 100;
    return { pvBenefits, pvCosts, npv, bcr, gpm };
  }

  function buildTable(rows) { return `<table><tbody>${rows.map((r) => `<tr><th>${escapeHtml(r[0])}</th><td>${escapeHtml(r[1])}</td>${r[2] !== undefined ? `<td>${escapeHtml(r[2])}</td>` : ''}</tr>`).join('')}</tbody></table>`; }

  function renderControl(control, treatment, sched, price) {
    if (!control || !treatment || !control.metrics || !treatment.metrics) return;
    const delta = treatment.metrics.npv - control.metrics.npv;
    $('sameTreatmentWarning').classList.add('hidden');
    $('headlineSummary').textContent = `${treatment.treatmentName} is being compared with ${control.treatmentName}. Under the current assumptions, the estimated net present value is ${fmtMoney(treatment.metrics.npv)} per hectare and the difference relative to the control is ${fmtMoney(delta)} per hectare.`;
    $('pvBenefits').textContent = fmtMoney(treatment.metrics.pvBenefits);
    $('pvCosts').textContent = fmtMoney(treatment.metrics.pvCosts);
    $('npvValue').textContent = fmtMoney(treatment.metrics.npv);
    $('bcrValue').textContent = fmtNum(treatment.metrics.bcr, 2);
    $('gpmValue').textContent = fmtPct(treatment.metrics.gpm);
    $('deltaValue').textContent = fmtMoney(delta);
    $('comparisonDetails').innerHTML = buildTable([
      ['Reference control', control.treatmentName],
      ['Selected treatment', treatment.treatmentName],
      ['Average yield of selected treatment', `${fmtNum(treatment.avgYield,2)} t/ha`],
      ['Average direct costs of selected treatment', fmtMoney(treatment.avgCost)],
      ['Grain price used', `${fmtMoney(price)} per tonne`],
      ['Discount schedule', describeSchedule(sched)]
    ]);
  }

  function renderSide(a, b, control, sched, price) {
    if (!a || !b || !a.metrics || !b.metrics || a.treatmentName === b.treatmentName) {
      $('sameTreatmentWarning').classList.remove('hidden');
      $('headlineSummary').textContent = 'Choose two different treatments to view a side-by-side comparison.';
      return;
    }
    $('sameTreatmentWarning').classList.add('hidden');
    $('headlineSummary').textContent = `${a.treatmentName} and ${b.treatmentName} are being compared side by side. The first treatment has an estimated NPV of ${fmtMoney(a.metrics.npv)} per hectare, while the second treatment has an estimated NPV of ${fmtMoney(b.metrics.npv)} per hectare.`;
    $('pvBenefits').textContent = `${fmtMoney(a.metrics.pvBenefits)} vs ${fmtMoney(b.metrics.pvBenefits)}`;
    $('pvCosts').textContent = `${fmtMoney(a.metrics.pvCosts)} vs ${fmtMoney(b.metrics.pvCosts)}`;
    $('npvValue').textContent = `${fmtMoney(a.metrics.npv)} vs ${fmtMoney(b.metrics.npv)}`;
    $('bcrValue').textContent = `${fmtNum(a.metrics.bcr,2)} vs ${fmtNum(b.metrics.bcr,2)}`;
    $('gpmValue').textContent = `${fmtPct(a.metrics.gpm)} vs ${fmtPct(b.metrics.gpm)}`;
    $('deltaValue').textContent = control?.metrics ? `${fmtMoney(a.metrics.npv - control.metrics.npv)} vs ${fmtMoney(b.metrics.npv - control.metrics.npv)}` : '-';
    $('comparisonDetails').innerHTML = `<table><thead><tr><th>Metric</th><th>${escapeHtml(a.treatmentName)}</th><th>${escapeHtml(b.treatmentName)}</th></tr></thead><tbody>
      <tr><th>Average yield (t/ha)</th><td>${fmtNum(a.avgYield,2)}</td><td>${fmtNum(b.avgYield,2)}</td></tr>
      <tr><th>Average direct costs ($/ha)</th><td>${fmtMoney(a.avgCost)}</td><td>${fmtMoney(b.avgCost)}</td></tr>
      <tr><th>PV benefits ($/ha)</th><td>${fmtMoney(a.metrics.pvBenefits)}</td><td>${fmtMoney(b.metrics.pvBenefits)}</td></tr>
      <tr><th>PV costs ($/ha)</th><td>${fmtMoney(a.metrics.pvCosts)}</td><td>${fmtMoney(b.metrics.pvCosts)}</td></tr>
      <tr><th>NPV ($/ha)</th><td>${fmtMoney(a.metrics.npv)}</td><td>${fmtMoney(b.metrics.npv)}</td></tr>
      <tr><th>BCR</th><td>${fmtNum(a.metrics.bcr,2)}</td><td>${fmtNum(b.metrics.bcr,2)}</td></tr>
      <tr><th>Gross profit margin (%)</th><td>${fmtPct(a.metrics.gpm)}</td><td>${fmtPct(b.metrics.gpm)}</td></tr>
      <tr><th>Difference versus control ($/ha)</th><td>${control?.metrics ? fmtMoney(a.metrics.npv - control.metrics.npv) : '-'}</td><td>${control?.metrics ? fmtMoney(b.metrics.npv - control.metrics.npv) : '-'}</td></tr>
      <tr><th>Grain price used</th><td>${fmtMoney(price)} per tonne</td><td>${fmtMoney(price)} per tonne</td></tr>
      <tr><th>Discount schedule</th><td>${escapeHtml(describeSchedule(sched))}</td><td>${escapeHtml(describeSchedule(sched))}</td></tr>
    </tbody></table>`;
  }

  function renderRanking() {
    const tbody = document.querySelector('#rankingTable tbody'); if (!tbody) return;
    tbody.innerHTML = '';
    state.ranking.forEach((r) => {
      const tr = document.createElement('tr');
      tr.innerHTML = `<td>${r.rank}</td><td>${escapeHtml(r.treatmentName)}</td><td>${fmtNum(r.avgYield,2)}</td><td>${fmtMoney(r.avgCost)}</td><td>${fmtMoney(r.metrics.pvBenefits)}</td><td>${fmtMoney(r.metrics.pvCosts)}</td><td>${fmtMoney(r.metrics.npv)}</td><td>${fmtNum(r.metrics.bcr,2)}</td><td>${fmtPct(r.metrics.gpm)}</td><td>${fmtMoney(r.deltaVsControl)}</td>`;
      tbody.appendChild(tr);
    });
  }

  function buildPrompt() {
    const schedule = describeSchedule(discountSchedule());
    const assumptions = `Assumptions\nGrain price: ${fmtMoney(n($('grainPrice').value) || 0)} per tonne\nAnalysis years: ${String(n($('analysisYears').value) || 10)}\nDiscount schedule: ${schedule}`;
    const rankingRows = state.ranking.slice(0, 8).map((r) => `| ${r.rank} | ${r.treatmentName} | ${fmtNum(r.avgYield,2)} | ${fmtMoney(r.avgCost)} | ${fmtMoney(r.metrics.pvBenefits)} | ${fmtMoney(r.metrics.pvCosts)} | ${fmtMoney(r.metrics.npv)} | ${fmtNum(r.metrics.bcr,2)} | ${fmtPct(r.metrics.gpm)} | ${fmtMoney(r.deltaVsControl)} |`).join('\n');
    const sensRows = state.sensitivity.map((s) => `| ${s.name} | ${fmtNum(s.rate,1)} | ${fmtMoney(s.price)} | ${fmtNum(s.benefit,1)} | ${fmtNum(s.cost,1)} | ${fmtMoney(s.metrics?.npv)} | ${fmtNum(s.metrics?.bcr,2)} | ${fmtPct(s.metrics?.gpm)} |`).join('\n');
    return `Use the results below to write a professional and human sounding output for farmers, advisers and project stakeholders. Do not use em dashes. Avoid bullet points in the main narrative unless absolutely necessary. Write clearly and naturally, not in an artificial or generic AI style. Use Australian spelling.\n\nPrepare the following in one response.\nFirst, write a concise interpretation of the main findings in full paragraphs.\nSecond, provide a clean results table.\nThird, write a short farmer-friendly report.\nFourth, write a one-page policy brief style summary.\nFifth, explain what the sensitivity analysis implies in plain language.\n\n${assumptions}\n\nTreatment ranking\n| Rank | Treatment | Average yield (t/ha) | Average direct costs ($/ha) | PV benefits ($/ha) | PV costs ($/ha) | NPV ($/ha) | BCR | Gross profit margin (%) | Difference versus control ($/ha) |\n|---|---|---:|---:|---:|---:|---:|---:|---:|---:|\n${rankingRows || 'No ranking available yet.'}\n\nSensitivity analysis\n| Scenario | Discount rate (%) | Grain price ($/t) | Benefits change (%) | Costs change (%) | NPV ($/ha) | BCR | Gross profit margin (%) |\n|---|---:|---:|---:|---:|---:|---:|---:|\n${sensRows || 'No sensitivity results available yet.'}`;
  }

  function updatePrompt() { const el = $('aiPromptPreview'); if (el) el.value = buildPrompt(); }

  function runAnalysis(notify=true) {
    if (!state.grouped.length) { toast('No data available', 'Upload a completed workbook before running the analysis.', 'warn'); return; }
    const sched = discountSchedule();
    $('discountLabelBox').textContent = describeSchedule(sched);
    const price = n($('grainPrice').value) || 0;
    const calc = state.grouped.map((g) => ({ ...g, metrics: computeMetrics(g.avgYield, g.avgCost, sched, price) }));
    const control = calc.find((g) => g.treatmentName === state.selectedControl) || calc.find((g) => g.isControl);
    if (!control || !control.metrics) { toast('Control not available', 'A valid control treatment with yield and direct cost data is required.', 'warn'); return; }
    state.ranking = calc.filter((g) => g.metrics).map((g) => ({ ...g, deltaVsControl: g.metrics.npv - control.metrics.npv })).sort((a,b) => b.metrics.npv - a.metrics.npv).map((g, i) => ({ ...g, rank: i + 1 }));
    if (currentMode() === 'control') {
      const treatment = state.ranking.find((g) => g.treatmentName === state.selectedTreatment) || state.ranking[0];
      renderControl(control, treatment, sched, price);
    } else {
      const a = state.ranking.find((g) => g.treatmentName === state.sideA);
      const b = state.ranking.find((g) => g.treatmentName === state.sideB);
      renderSide(a, b, control, sched, price);
    }
    renderRanking();
    renderSensitivity(false);
    updatePrompt();
    state.lastRun = { sched, price };
    const reportBtn = $('openReportBtn'); if (reportBtn) reportBtn.disabled = false;
    if (notify) toast('Analysis complete', 'Results, ranking and prompt have been updated.', 'info');
  }

  function renderSensitivity(notify=true) {
    if (!state.ranking.length) return;
    const targetName = currentMode() === 'control' ? state.selectedTreatment : state.sideA;
    const target = state.ranking.find((r) => r.treatmentName === targetName) || state.ranking[0];
    const tbody = document.querySelector('#sensitivityTable tbody'); if (!tbody || !target) return;
    const scenarios = [1,2,3].map((i) => ({
      name: `Scenario ${i}`,
      rate: n($(`s${i}Rate`).value) || 0,
      price: n($(`s${i}Price`).value) || 0,
      benefit: n($(`s${i}Benefit`).value) || 0,
      cost: n($(`s${i}Cost`).value) || 0
    }));
    state.sensitivity = scenarios.map((s) => {
      const sched = { ...discountSchedule(), rates: Array.from({ length: Math.max(1, n($('analysisYears').value) || 10) }, () => s.rate / 100) };
      return { ...s, metrics: computeMetrics(target.avgYield, target.avgCost, sched, s.price, s.benefit, s.cost) };
    });
    tbody.innerHTML = '';
    state.sensitivity.forEach((s) => {
      const tr = document.createElement('tr');
      tr.innerHTML = `<td>${s.name}</td><td>${fmtNum(s.rate,1)}</td><td>${fmtMoney(s.price)}</td><td>${fmtNum(s.benefit,1)}</td><td>${fmtNum(s.cost,1)}</td><td>${fmtMoney(s.metrics?.pvBenefits)}</td><td>${fmtMoney(s.metrics?.pvCosts)}</td><td>${fmtMoney(s.metrics?.npv)}</td><td>${fmtNum(s.metrics?.bcr,2)}</td><td>${fmtPct(s.metrics?.gpm)}</td>`;
      tbody.appendChild(tr);
    });
    updatePrompt();
    if (notify) toast('Sensitivity updated', 'Sensitivity results have been refreshed.', 'info');
  }

  function toCsv(rows) {
    const headers = ['Treatment ID','Replicate ID','Treatment Name','Practice Change Label','Is Control','Crop Yield (t/ha)','Total Direct Costs ($/ha)'];
    const lines = [headers.join(',')];
    rows.forEach((r) => lines.push([r.treatmentId,r.replicateId,r.treatmentName,r.practiceLabel,r.isControl ? 'TRUE':'FALSE',r.cropYield ?? '',r.totalDirectCosts ?? ''].map((v) => `"${String(v).replace(/"/g,'""')}"`).join(',')));
    return lines.join('\n');
  }

  function downloadBlob(filename, content, type) {
    const blob = new Blob([content], { type });
    const url = URL.createObjectURL(blob); const a = document.createElement('a');
    a.href = url; a.download = filename; document.body.appendChild(a); a.click(); a.remove(); URL.revokeObjectURL(url);
  }

  async function handleWorkbook(fileOrBuffer, fileName='uploaded_workbook.xlsx') {
    try {
      const parsed = await readWorkbook(fileOrBuffer);
      state.workbookName = fileName;
      state.sheetName = parsed.sheetName;
      state.cleanedRows = standardiseRows(parsed.rows);
      state.validation = validate(state.cleanedRows);
      state.grouped = group(state.cleanedRows);
      refreshSelectors();
      updateSummary();
      renderPreview(state.cleanedRows);
      updatePrompt();
      setClass('uploadStatus', state.validation.length ? 'status warn' : 'status ok');
      setText('uploadStatus', state.validation.length ? 'Workbook uploaded with validation messages. Review the notes below before relying on the results.' : 'Workbook uploaded successfully. You can now review results in the Results tab.');
      const csvBtn = $('downloadCsvBtn'); if (csvBtn) csvBtn.disabled = false;
      runAnalysis(false);
      activateTab('data');
      toast('Workbook uploaded', 'The workbook was read successfully and the results are ready to review.', state.validation.length ? 'warn' : 'info');
    } catch (err) {
      console.error(err);
      state.cleanedRows = []; state.grouped = []; state.ranking = []; state.validation = [err?.message || 'The workbook could not be read.'];
      setClass('uploadStatus', 'status warn');
      setText('uploadStatus', `The uploaded workbook could not be read. ${err?.message || ''}`.trim());
      updateSummary(); renderPreview([]); updatePrompt();
      toast('Upload failed', err?.message || 'The workbook could not be read.', 'warn');
    }
  }

  async function loadExample() {
    try {
      const res = await fetch('example_data.xlsx');
      if (!res.ok) throw new Error('The example workbook could not be loaded.');
      await handleWorkbook(await res.arrayBuffer(), 'example_data.xlsx');
      activateTab('results');
      toast('Example loaded', 'Example data has been loaded and the results tab has been prepared.', 'info');
    } catch (err) { console.error(err); toast('Example load failed', err?.message || 'The example workbook could not be loaded.', 'warn'); }
  }

  function openAi(base) {
    const prompt = buildPrompt();
    window.open(`${base}${encodeURIComponent(prompt)}`, '_blank', 'noopener');
  }

  function copyPrompt() {
    navigator.clipboard.writeText(buildPrompt()).then(() => toast('Prompt copied', 'The prompt has been copied to the clipboard.', 'info')).catch(() => toast('Copy failed', 'The prompt could not be copied automatically.', 'warn'));
  }

  function openReport() {
    if (!state.lastRun || !state.ranking.length) { toast('No report available', 'Run the analysis first.', 'warn'); return; }
    const assumptions = `<p><strong>Grain price:</strong> ${fmtMoney(state.lastRun.price)} per tonne</p><p><strong>Analysis years:</strong> ${String(n($('analysisYears').value) || 10)}</p><p><strong>Discount schedule:</strong> ${escapeHtml(describeSchedule(state.lastRun.sched))}</p>`;
    const rankingRows = state.ranking.map((r) => `<tr><td>${r.rank}</td><td>${escapeHtml(r.treatmentName)}</td><td>${fmtNum(r.avgYield,2)}</td><td>${fmtMoney(r.avgCost)}</td><td>${fmtMoney(r.metrics.pvBenefits)}</td><td>${fmtMoney(r.metrics.pvCosts)}</td><td>${fmtMoney(r.metrics.npv)}</td><td>${fmtNum(r.metrics.bcr,2)}</td><td>${fmtPct(r.metrics.gpm)}</td><td>${fmtMoney(r.deltaVsControl)}</td></tr>`).join('');
    const sensitivityRows = state.sensitivity.map((s) => `<tr><td>${escapeHtml(s.name)}</td><td>${fmtNum(s.rate,1)}</td><td>${fmtMoney(s.price)}</td><td>${fmtNum(s.benefit,1)}</td><td>${fmtNum(s.cost,1)}</td><td>${fmtMoney(s.metrics?.pvBenefits)}</td><td>${fmtMoney(s.metrics?.pvCosts)}</td><td>${fmtMoney(s.metrics?.npv)}</td><td>${fmtNum(s.metrics?.bcr,2)}</td><td>${fmtPct(s.metrics?.gpm)}</td></tr>`).join('');
    const html = `<!doctype html><html><head><meta charset="utf-8"><title>SOIL CRC BCA Report</title><style>
      body{font-family:Arial,sans-serif;color:#1f2b1f;margin:0;background:#f7faf5} .wrap{max-width:1080px;margin:0 auto;padding:30px}
      .hero{background:#20372b;color:#fff;border-radius:18px;padding:28px;margin-bottom:22px}.hero h1{margin:0 0 8px}.box{background:#fff;border:1px solid #d8e4d4;border-radius:16px;padding:20px;margin-bottom:18px}
      table{width:100%;border-collapse:collapse;font-size:14px}th,td{border:1px solid #dfe8da;padding:9px 10px;text-align:left}th{background:#eef5ea}
      .two{display:grid;grid-template-columns:1fr 1fr;gap:18px}@media print{body{background:#fff}.hero,.box{break-inside:avoid}}
    </style></head><body><div class="wrap">
      <div class="hero"><h1>SOIL CRC Benefit-Cost Analysis Tool</h1><p>Benefit-Cost Analysis Tool for Agricultural Production</p><p>Version 2026.01</p><p>Publisher and Developer: Frank Wogbe Agbola, The University of Newcastle, Australia</p><p>Co-Developer: Dr Mesfin Genie, The University of Newcastle, Australia</p></div>
      <div class="two"><div class="box"><h2>Selected assumptions</h2>${assumptions}</div><div class="box"><h2>Summary</h2><p>${escapeHtml($('headlineSummary').textContent)}</p></div></div>
      <div class="box"><h2>Treatment ranking</h2><table><thead><tr><th>Rank</th><th>Treatment</th><th>Average yield (t/ha)</th><th>Average direct costs ($/ha)</th><th>PV benefits ($/ha)</th><th>PV costs ($/ha)</th><th>NPV ($/ha)</th><th>BCR</th><th>Gross profit margin (%)</th><th>Difference versus control ($/ha)</th></tr></thead><tbody>${rankingRows}</tbody></table></div>
      <div class="box"><h2>Sensitivity analysis</h2><table><thead><tr><th>Scenario</th><th>Discount rate (%)</th><th>Grain price ($/t)</th><th>Benefits change (%)</th><th>Costs change (%)</th><th>PV benefits ($/ha)</th><th>PV costs ($/ha)</th><th>NPV ($/ha)</th><th>BCR</th><th>Gross profit margin (%)</th></tr></thead><tbody>${sensitivityRows}</tbody></table></div>
      <div class="box"><h2>Disclaimer</h2><p>The CRC for High Performance Soils has endeavoured to ensure that the tool provides the benefits and costs of using soil amendments and management practices in crop production. It makes no warranty regarding the accuracy of the information provided and will not be liable if the information is inaccurate, incomplete or out of date, nor will it be liable for any direct or indirect damages arising from its use. The outputs of the BCA Tool and related summary report should not be used as a substitute for seeking independent professional advice.</p></div>
    </div></body></html>`;
    const w = window.open('', '_blank', 'noopener'); if (!w) { toast('Popup blocked', 'Allow popups for this site to open the printable report.', 'warn'); return; }
    w.document.open(); w.document.write(html); w.document.close();
    toast('Report opened', 'The printable report has been opened in a new window.', 'info');
  }

  function bind() {
    document.querySelectorAll('.tab').forEach((b) => b.addEventListener('click', () => activateTab(b.dataset.tab)));
    document.querySelectorAll('.jump').forEach((b) => b.addEventListener('click', () => activateTab(b.dataset.target)));
    const fileInput = $('fileInput');
    const clickUpload = () => { if (fileInput) fileInput.click(); };
    $('openUploadBtn')?.addEventListener('click', clickUpload);
    $('uploadTile')?.addEventListener('click', clickUpload);
    fileInput?.addEventListener('change', async (e) => { const f = e.target.files?.[0]; if (f) await handleWorkbook(f, f.name); e.target.value = ''; });
    $('loadExampleBtn')?.addEventListener('click', loadExample);
    $('downloadCsvBtn')?.addEventListener('click', () => { if (!state.cleanedRows.length) return; downloadBlob('soil_crc_bca_cleaned_data.csv', toCsv(state.cleanedRows), 'text/csv;charset=utf-8'); toast('CSV downloaded', 'The cleaned CSV file has been downloaded.', 'info'); });
    $('runBtn')?.addEventListener('click', () => runAnalysis(true));
    $('runSensitivityBtn')?.addEventListener('click', () => renderSensitivity(true));
    $('openReportBtn')?.addEventListener('click', openReport);
    $('controlSelect')?.addEventListener('change', (e) => { state.selectedControl = e.target.value; runAnalysis(false); });
    $('treatmentSelect')?.addEventListener('change', (e) => { state.selectedTreatment = e.target.value; runAnalysis(false); });
    $('sideTreatmentA')?.addEventListener('change', (e) => { state.sideA = e.target.value; runAnalysis(false); });
    $('sideTreatmentB')?.addEventListener('change', (e) => { state.sideB = e.target.value; runAnalysis(false); });
    document.querySelectorAll('input[name="compareMode"]').forEach((el) => el.addEventListener('change', () => {
      const side = currentMode() === 'side';
      $('compareControlPanel')?.classList.toggle('hidden', side);
      $('compareSidePanel')?.classList.toggle('hidden', !side);
      runAnalysis(false);
    }));
    ['grainPrice','analysisYears','discountMode','discountInitial','discountLater','discountSwitchYear'].forEach((id) => $(id)?.addEventListener('change', updatePrompt));
    $('copyPromptBtn')?.addEventListener('click', copyPrompt);
    $('openChatGPTBtn')?.addEventListener('click', () => openAi('https://chatgpt.com/?q='));
    $('openCopilotBtn')?.addEventListener('click', () => openAi('https://copilot.microsoft.com/?q='));
  }

  function init() { bind(); updateSummary(); updatePrompt(); activateTab('intro'); }
  init();
})();
