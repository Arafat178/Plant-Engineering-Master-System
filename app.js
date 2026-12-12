(() => {
  'use strict';

  // GitHub Repository Excel Files
  const FILES = {
    MACHINES: 'MACHINE MASTER REGISTER EXCEL.xlsx',
    INSTRUMENTS: 'MASTER INSTRUMENT LIST.xlsx',
    RDS: 'RDS_for_App.xlsx'
  };

  // LocalStorage Keys
  const STORAGE = {
    THEME: 'eng_sys_theme',
    CACHE_MC: 'eng_cache_machines_v1',
    CACHE_INST: 'eng_cache_instruments_v1',
    CACHE_RDS: 'eng_cache_rds_v1',
    FAV_MC: 'mm_favorites',
    FAV_INST: 'mm_inst_favorites',
    FAV_RDS: 'rds_sys_favorites_v1',
    NOTE_MC: 'mm_notes',
    NOTE_INST: 'mm_inst_notes'
  };

  // Application State
  const state = {
    activeView: 'machines',
    activeAnaPanel: 'overview',
    machines: [],
    instruments: [],
    rooms: [],
    filteredMc: [],
    filteredInst: [],
    filteredRds: [],
    mcDept: 'ALL',
    instDept: 'ALL',
    rdsLevel: 'ALL',
    rdsClass: 'ALL',
    rdsMissingOnly: false,
    compareMcList: [],
    favMc: new Set(JSON.parse(localStorage.getItem(STORAGE.FAV_MC) || '[]')),
    favInst: new Set(JSON.parse(localStorage.getItem(STORAGE.FAV_INST) || '[]')),
    favRds: new Set(JSON.parse(localStorage.getItem(STORAGE.FAV_RDS) || '[]')),
    noteMc: JSON.parse(localStorage.getItem(STORAGE.NOTE_MC) || '{}'),
    noteInst: JSON.parse(localStorage.getItem(STORAGE.NOTE_INST) || '{}'),
    // Cross-Link Maps
    mcByCoreId: {},
    mcByExactId: {},
    instByMachineKey: {},
    roomsByAhuId: {},
    // Active Modal Context
    modalCtx: null
  };

  const $ = (id) => document.getElementById(id);

  // --- Initialization ---
  document.addEventListener('DOMContentLoaded', () => {
    initTheme();
    initServiceWorker();
    bindEvents();
    loadAllDatabases();
  });

  function initTheme() {
    if (localStorage.getItem(STORAGE.THEME) === 'dark') {
      document.body.classList.add('dark');
      $('themeToggle').textContent = '☀️';
    }
    $('themeToggle').addEventListener('click', () => {
      const dark = document.body.classList.toggle('dark');
      localStorage.setItem(STORAGE.THEME, dark ? 'dark' : 'light');
      $('themeToggle').textContent = dark ? '☀️' : '🌙';
    });
  }

  function initServiceWorker() {
    if ('serviceWorker' in navigator) {
      navigator.serviceWorker.register('./sw.js').catch(() => {});
    }
  }

  // --- Helpers ---
  function esc(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function fmtNum(n, dec = 1) {
    if (n === null || n === undefined || Number.isNaN(Number(n))) return '—';
    return Number(n).toLocaleString('en-US', { maximumFractionDigits: dec });
  }

  function normalizeText(str) {
    return String(str || '').toLowerCase().replace(/[^a-z0-9]/g, '');
  }

  function showToast(msg) {
    const t = $('toast');
    t.textContent = msg;
    t.classList.remove('hidden');
    clearTimeout(t._timer);
    t._timer = setTimeout(() => t.classList.add('hidden'), 2200);
  }

  function getMcKey(m) { return m.id || `SL-${m.sl}-${m.name}`; }
  function getInstKey(i) { return i.id || `INST-${i.sl}-${i.description}`; }

  function extractCoreId(id) {
    if (!id) return '';
    const p = id.trim().toUpperCase().split('-').filter(Boolean);
    if (p.length >= 4) return `${p[1]}-${p[2]}-${p[3]}`;
    if (p.length === 3) return `${p[0]}-${p[1]}-${p[2]}`;
    return '';
  }

  function parseInstId(raw) {
    const clean = String(raw || '').trim().toUpperCase();
    const p = clean.split('-').filter(Boolean);
    return {
      deptCode: p[0] || '',
      mcCode: p[1] || '',
      mcSeq: p[2] || '',
      parentCoreId: p.length >= 3 ? `${p[0]}-${p[1]}-${p[2]}` : '',
      instCode: p[3] || '',
      instSeq: p[4] || ''
    };
  }

  // --- Fetch & Parse All 3 Excel Files ---
  async function fetchExcelSheet(filename, preferredSheet = null) {
    const res = await fetch(encodeURI(`./${filename}?v=${Date.now()}`));
    if (!res.ok) throw new Error(`Cannot load ${filename}`);
    const buf = await res.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });
    const sheetName = (preferredSheet && wb.SheetNames.includes(preferredSheet))
      ? preferredSheet
      : wb.SheetNames[0];
    return XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { defval: '' });
  }

  async function loadAllDatabases(forceRefresh = false) {
    $('headerSubtitle').textContent = 'Syncing 3 Excel files from GitHub...';

    // 1. Machines
    try {
      const rawMc = await fetchExcelSheet(FILES.MACHINES);
      state.machines = rawMc
        .filter(r => String(r['Machinery/Equipment Name'] || r['ID No.'] || '').trim())
        .map((r, idx) => ({
          sl: String(r['Sl. No.'] || idx + 1).trim(),
          name: String(r['Machinery/Equipment Name'] || '').trim(),
          id: String(r['ID No.'] || '').trim(),
          model: String(r['Model'] || '').trim(),
          brand: String(r['Brand'] || '').trim(),
          capacity: String(r['Capacity'] || '').trim(),
          origin: String(r['Country of Origin'] || '').trim(),
          department: String(r['Department'] || 'Other').trim(),
          location: String(r['Location & Room'] || '').trim(),
          namePlate: String(r['NamePlate Name'] || '').trim(),
          receivingDate: String(r['Date of Receiving'] || '').trim(),
          logBy: String(r['Log Maintained By'] || '').trim()
        }));
      localStorage.setItem(STORAGE.CACHE_MC, JSON.stringify(state.machines));
    } catch (e) {
      state.machines = JSON.parse(localStorage.getItem(STORAGE.CACHE_MC) || '[]');
    }

    // 2. Instruments
    try {
      const rawInst = await fetchExcelSheet(FILES.INSTRUMENTS);
      state.instruments = rawInst
        .filter(r => String(r['Instrument Description'] || r['Instrument ID'] || r['Parent M/C'] || '').trim())
        .map((r, idx) => {
          const rawId = String(r['Instrument ID'] || '').trim();
          const parsed = parseInstId(rawId);
          return {
            sl: String(r['Sl.'] || idx + 1).trim(),
            description: String(r['Instrument Description'] || '').trim(),
            id: rawId,
            parentMc: String(r['Parent M/C'] || '').trim(),
            location: String(r['Location'] || '').trim(),
            range: String(r['Range'] || '').trim(),
            unit: String(r['Measuring Unit'] || '').trim(),
            remarks: String(r['Remarks'] || '').trim(),
            ...parsed
          };
        });
      localStorage.setItem(STORAGE.CACHE_INST, JSON.stringify(state.instruments));
    } catch (e) {
      state.instruments = JSON.parse(localStorage.getItem(STORAGE.CACHE_INST) || '[]');
    }

    // 3. RDS Rooms
    try {
      const rawRds = await fetchExcelSheet(FILES.RDS, 'RDS');
      state.rooms = rawRds
        .filter(r => String(r['Room Name'] || r['Room No.'] || r['AHU ID'] || '').trim())
        .map((r, idx) => {
          const clean = {};
          for (const [k, v] of Object.entries(r)) clean[k.trim()] = v;
          let rh = String(clean['RH (%)'] ?? '').trim();
          if (rh && !rh.endsWith('%') && rh.includes('±')) rh += '%';
          return {
            id: idx + 1,
            level: String(clean['Level'] || '').trim(),
            roomNo: String(clean['Room No.'] || '').trim(),
            roomName: String(clean['Room Name'] || '').trim(),
            length: Number(clean['Room Length (m)'] || 0),
            width: Number(clean['Room Width (m)'] || 0),
            height: Number(clean['Room Height (m)'] || 0),
            area: Number(clean['Room Area (m2)'] || 0),
            volume: Number(clean['Room Volume (m3)'] || 0),
            ahuNo: String(clean['AHU No.'] || '').trim(),
            ahuId: String(clean['AHU ID'] || '').trim(),
            temp: String(clean['Temperature (ºC)'] ?? clean['Temperature (°C)'] ?? '').trim(),
            rh,
            pressure: String(clean['Differential Room Pressure (Pa)'] || '').trim(),
            acph: Number(clean['Room ACPH'] || 0),
            roomClass: String(clean['Room Class'] || '').trim(),
            supplyAir: Number(clean['Supply Air Flow (CMH)'] || 0),
            returnAir: Number(clean['Return Air Flow (CMH)'] || 0)
          };
        });
      localStorage.setItem(STORAGE.CACHE_RDS, JSON.stringify(state.rooms));
    } catch (e) {
      state.rooms = JSON.parse(localStorage.getItem(STORAGE.CACHE_RDS) || '[]');
    }

    rebuildCrossLinks();
    populateFilterOptions();
    renderAllViews();
    if (forceRefresh) showToast('Excel files reloaded!');
  }

  // --- Smart Cross-Link: Machines <-> Instruments <-> RDS Rooms ---
  function rebuildCrossLinks() {
    state.mcByCoreId = {};
    state.mcByExactId = {};
    state.instByMachineKey = {};
    state.roomsByAhuId = {};

    // Index machines by Exact ID, Core ID, and Normalized Name
    const machinesByNormName = {};
    state.machines.forEach(m => {
      const mKey = getMcKey(m);
      state.instByMachineKey[mKey] = [];
      if (m.id) state.mcByExactId[m.id.toUpperCase()] = m;
      const core = extractCoreId(m.id);
      if (core) state.mcByCoreId[core] = m;

      const normName = normalizeText(m.name);
      if (normName) {
        if (!machinesByNormName[normName]) machinesByNormName[normName] = [];
        machinesByNormName[normName].push(m);
      }
    });

    // Link each instrument to its Parent Machine (1st by ID, 2nd by Parent M/C Name)
    state.instruments.forEach(inst => {
      let matchedMc = null;

      // Priority 1: Match by Core ID (e.g. ENG-ACR-001)
      if (inst.parentCoreId && state.mcByCoreId[inst.parentCoreId]) {
        matchedMc = state.mcByCoreId[inst.parentCoreId];
      }

      // Priority 2: Match by Parent M/C text if ID is missing or unmatched
      if (!matchedMc && inst.parentMc) {
        const parentRaw = inst.parentMc.trim();
        // Check if Parent M/C itself contains a Machine ID
        const exactByParent = state.mcByExactId[parentRaw.toUpperCase()] || state.mcByCoreId[extractCoreId(parentRaw)];
        if (exactByParent) {
          matchedMc = exactByParent;
        } else {
          const normParent = normalizeText(parentRaw);
          const candidates = machinesByNormName[normParent] || [];
          if (candidates.length === 1) {
            matchedMc = candidates[0];
          } else if (candidates.length > 1) {
            // If multiple machines share the exact same name, disambiguate using Location
            const normInstLoc = normalizeText(inst.location);
            matchedMc = candidates.find(c => normInstLoc && normalizeText(c.location).includes(normInstLoc)) || candidates[0];
          }
        }
      }

      inst.linkedMachine = matchedMc;
      if (matchedMc) {
        state.instByMachineKey[getMcKey(matchedMc)].push(inst);
      }
    });

    // Link RDS Rooms by AHU ID
    state.rooms.forEach(r => {
      const ahuKey = r.ahuId.toUpperCase();
      if (ahuKey) {
        if (!state.roomsByAhuId[ahuKey]) state.roomsByAhuId[ahuKey] = [];
        state.roomsByAhuId[ahuKey].push(r);
      }
    });
  }

  function populateFilterOptions() {
    // Machine Depts & Locations
    const depts = [...new Set(state.machines.map(m => m.department).filter(Boolean))].sort();
    $('mcDeptChips').innerHTML =
      `<button class="chip active" data-dept="ALL">All</button>
       <button class="chip" data-dept="FAV">★ Pinned</button>` +
      depts.map(d => `<button class="chip" data-dept="${esc(d)}">${esc(d)}</button>`).join('');

    const locs = [...new Set(state.machines.map(m => m.location).filter(Boolean))].sort();
    $('mcLocFilter').innerHTML = `<option value="ALL">All Locations (${locs.length})</option>` +
      locs.map(l => `<option value="${esc(l)}">${esc(l)}</option>`).join('');

    // Instrument Depts, Parents & Codes
    const instDepts = [...new Set(state.instruments.map(i => i.deptCode).filter(Boolean))].sort();
    const pendingInst = state.instruments.filter(i => !i.id).length;
    $('instDeptChips').innerHTML =
      `<button class="chip active" data-idept="ALL">All</button>
       <button class="chip" data-idept="FAV">★ Pinned</button>
       <button class="chip warn-chip" data-idept="PENDING">⚠ No ID (${pendingInst})</button>` +
      instDepts.map(d => `<button class="chip" data-idept="${esc(d)}">${esc(d)}</button>`).join('');

    const parents = [...new Set(state.instruments.map(i => i.parentMc).filter(Boolean))].sort();
    $('instParentFilter').innerHTML = `<option value="ALL">All Parent M/C (${parents.length})</option>` +
      parents.map(p => `<option value="${esc(p)}">${esc(p)}</option>`).join('');

    const codes = [...new Set(state.instruments.map(i => i.instCode).filter(Boolean))].sort();
    $('instCodeFilter').innerHTML = `<option value="ALL">All Codes (${codes.length})</option>` +
      codes.map(c => `<option value="${esc(c)}">${esc(c)}</option>`).join('');

    // RDS AHUs & Missing Count
    const ahus = [...new Set(state.rooms.map(r => r.ahuId).filter(Boolean))].sort();
    $('rdsAhuFilter').innerHTML = `<option value="ALL">All AHUs (${ahus.length})</option>` +
      ahus.map(a => `<option value="${esc(a)}">${esc(a)}</option>`).join('');

    $('rdsMissingCount').textContent = state.rooms.filter(isRdsMissing).length;
  }

  function isRdsMissing(r) {
    return !r.roomNo || !r.rh || !r.temp || !r.pressure || !r.ahuId;
  }

  function renderAllViews() {
    renderMachines();
    renderInstruments();
    renderRdsRooms();
    renderAhuList();
    updateHeader();
  }

  function updateHeader() {
    const v = state.activeView;
    if (v === 'machines') {
      $('headerTitle').textContent = 'Machine Master';
      $('headerSubtitle').textContent = `${state.machines.length} Equipment • ${state.instruments.length} Instruments`;
      $('resultCount').textContent = `${state.filteredMc.length} / ${state.machines.length}`;
    } else if (v === 'instruments') {
      $('headerTitle').textContent = 'Instrument List';
      $('headerSubtitle').textContent = 'Sensors, Gauges & Machine Links';
      $('resultCount').textContent = `${state.filteredInst.length} / ${state.instruments.length}`;
    } else if (v === 'rooms') {
      $('headerTitle').textContent = 'OSD Room Data Sheet';
      $('headerSubtitle').textContent = 'HVAC, Cleanroom Class & Airflow';
      $('resultCount').textContent = `${state.filteredRds.length} / ${state.rooms.length}`;
    } else if (v === 'ahu') {
      $('headerTitle').textContent = 'AHU Mapping';
      const totalAhus = Object.keys(state.roomsByAhuId).length;
      $('headerSubtitle').textContent = `${totalAhus} AHUs Serving ${state.rooms.length} Rooms`;
      $('resultCount').textContent = `${totalAhus} AHUs`;
    } else {
      $('headerTitle').textContent = 'Plant Analytics';
      $('headerSubtitle').textContent = 'Combined Audit & Comparison';
      $('resultCount').textContent = `${state.machines.length}M | ${state.rooms.length}R`;
    }
  }

  // --- 1. Render Machines ---
  function renderMachines() {
    const q = $('mcSearch').value.trim().toLowerCase();
    const loc = $('mcLocFilter').value;

    state.filteredMc = state.machines.filter(m => {
      const key = getMcKey(m);
      if (state.mcDept === 'FAV' && !state.favMc.has(key)) return false;
      if (state.mcDept !== 'ALL' && state.mcDept !== 'FAV' && m.department !== state.mcDept) return false;
      if (loc !== 'ALL' && m.location !== loc) return false;
      if (q) {
        const hay = `${m.name} ${m.id} ${m.model} ${m.brand} ${m.location} ${m.namePlate}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    if (state.activeView === 'machines') updateHeader();
    const container = $('mcList');
    const status = $('mcStatus');

    if (!state.filteredMc.length) {
      container.innerHTML = '';
      status.classList.remove('hidden');
      status.textContent = state.machines.length ? 'No matching machines found.' : 'Failed to load MACHINE MASTER REGISTER EXCEL.xlsx';
      return;
    }
    status.classList.add('hidden');

    container.innerHTML = state.filteredMc.map((m, idx) => {
      const key = getMcKey(m);
      const isFav = state.favMc.has(key);
      const isCmp = state.compareMcList.some(x => getMcKey(x) === key);
      const instCnt = (state.instByMachineKey[key] || []).length;
      const roomCnt = m.id && state.roomsByAhuId[m.id.toUpperCase()] ? state.roomsByAhuId[m.id.toUpperCase()].length : 0;
      const note = state.noteMc[key];

      return `
        <article class="item-card" data-mc-idx="${idx}">
          <div class="card-top">
            <div class="card-title">${isFav ? '★ ' : ''}${esc(m.name || 'Unnamed')}</div>
            <span class="badge">${esc(m.department)}</span>
          </div>
          <div class="card-id-row">
            <span class="mono-id ${m.id ? '' : 'warn'}">${esc(m.id || 'NO ID')}</span>
            <div style="display:flex;gap:5px;align-items:center;flex-wrap:wrap;">
              ${instCnt ? `<span class="pill-tag">🎛️ ${instCnt} Inst.</span>` : ''}
              ${roomCnt ? `<span class="pill-tag">🏢 ${roomCnt} Rooms</span>` : ''}
              <button class="cmp-chip ${isCmp ? 'selected' : ''}" data-cmp-idx="${idx}">${isCmp ? '✓ Added' : '+ Compare'}</button>
            </div>
          </div>
          <div class="card-meta">
            <span><strong>Brand:</strong> ${esc(m.brand || '—')}</span>
            <span><strong>Model:</strong> ${esc(m.model || '—')}</span>
            <span><strong>Loc:</strong> ${esc(m.location || '—')}</span>
          </div>
          ${note ? `<div class="pill-tag note">📝 ${esc(note)}</div>` : ''}
        </article>`;
    }).join('');

    container.querySelectorAll('[data-cmp-idx]').forEach(btn => {
      btn.addEventListener('click', e => {
        e.stopPropagation();
        toggleMcCompare(state.filteredMc[Number(btn.dataset.cmpIdx)]);
      });
    });
    container.querySelectorAll('[data-mc-idx]').forEach(card => {
      card.addEventListener('click', () => openMachineModal(state.filteredMc[Number(card.dataset.mcIdx)]));
    });
  }

  // --- 2. Render Instruments ---
  function renderInstruments() {
    const q = $('instSearch').value.trim().toLowerCase();
    const parent = $('instParentFilter').value;
    const code = $('instCodeFilter').value;

    state.filteredInst = state.instruments.filter(i => {
      const key = getInstKey(i);
      if (state.instDept === 'FAV' && !state.favInst.has(key)) return false;
      if (state.instDept === 'PENDING' && i.id) return false;
      if (!['ALL', 'FAV', 'PENDING'].includes(state.instDept) && i.deptCode !== state.instDept) return false;
      if (parent !== 'ALL' && i.parentMc !== parent) return false;
      if (code !== 'ALL' && i.instCode !== code) return false;
      if (q) {
        const hay = `${i.description} ${i.id} ${i.parentMc} ${i.location} ${i.range} ${i.unit} ${i.remarks}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    if (state.activeView === 'instruments') updateHeader();
    const container = $('instList');
    const status = $('instStatus');

    if (!state.filteredInst.length) {
      container.innerHTML = '';
      status.classList.remove('hidden');
      status.textContent = 'No matching instruments found.';
      return;
    }
    status.classList.add('hidden');

    container.innerHTML = state.filteredInst.map((i, idx) => {
      const key = getInstKey(i);
      const isFav = state.favInst.has(key);
      const rangeStr = (i.range || i.unit) ? `${i.range} ${i.unit}`.trim() : '';
      const note = state.noteInst[key];

      return `
        <article class="item-card" data-inst-idx="${idx}">
          <div class="card-top">
            <div class="card-title">${isFav ? '★ ' : ''}${esc(i.description || 'Unnamed')}</div>
            <span class="badge">${esc(i.instCode || i.deptCode || 'Pending')}</span>
          </div>
          <div class="card-id-row">
            <span class="mono-id ${i.id ? '' : 'warn'}">${esc(i.id || 'ID NOT ASSIGNED')}</span>
            ${rangeStr ? `<span class="pill-tag">${esc(rangeStr)}</span>` : ''}
          </div>
          <div class="card-meta">
            <span><strong>Parent:</strong> ${esc(i.parentMc || '—')}</span>
            <span><strong>Loc:</strong> ${esc(i.location || '—')}</span>
          </div>
          ${i.linkedMachine ? `<div class="pill-tag">🔗 ${esc(i.linkedMachine.id || i.linkedMachine.name)} (${esc(i.linkedMachine.name)})</div>` : ''}
          ${note ? `<div class="pill-tag note">📝 ${esc(note)}</div>` : ''}
        </article>`;
    }).join('');

    container.querySelectorAll('[data-inst-idx]').forEach(card => {
      card.addEventListener('click', () => openInstModal(state.filteredInst[Number(card.dataset.instIdx)]));
    });
  }

  // --- 3. Render RDS Rooms ---
  function renderRdsRooms() {
    const q = $('rdsSearch').value.trim().toLowerCase();
    const ahu = $('rdsAhuFilter').value;
    const sort = $('rdsSort').value;

    let list = state.rooms.filter(r => {
      if (state.rdsLevel !== 'ALL' && r.level !== state.rdsLevel) return false;
      if (state.rdsClass !== 'ALL' && r.roomClass !== state.rdsClass) return false;
      if (ahu !== 'ALL' && r.ahuId !== ahu) return false;
      if (state.rdsMissingOnly && !isRdsMissing(r)) return false;
      if (q) {
        const hay = `${r.roomNo} ${r.roomName} ${r.ahuId} ${r.ahuNo} ${r.level} ${r.roomClass}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    if (sort === 'roomNo') list.sort((a, b) => (a.roomNo || 'ZZZ').localeCompare(b.roomNo || 'ZZZ'));
    if (sort === 'supplyDesc') list.sort((a, b) => b.supplyAir - a.supplyAir);
    if (sort === 'areaDesc') list.sort((a, b) => b.area - a.area);
    if (sort === 'acphDesc') list.sort((a, b) => b.acph - a.acph);

    state.filteredRds = list;
    if (state.activeView === 'rooms') updateHeader();
    const container = $('rdsList');
    const status = $('rdsStatus');

    if (!list.length) {
      container.innerHTML = '';
      status.classList.remove('hidden');
      status.textContent = 'No matching RDS rooms found.';
      return;
    }
    status.classList.add('hidden');

    container.innerHTML = list.map((r, idx) => {
      const isFav = state.favRds.has(r.id);
      return `
        <article class="item-card" data-rds-idx="${idx}">
          <div class="card-top">
            <div>
              <div class="mono-id ${r.roomNo ? '' : 'warn'}" style="display:inline-block;margin-bottom:4px;">
                ${isFav ? '★ ' : ''}${esc(r.roomNo || '⚠ NO ROOM NO.')}
              </div>
              <div class="card-title">${esc(r.roomName)}</div>
            </div>
            <span class="badge class-${esc(r.roomClass)}">Class ${esc(r.roomClass)}</span>
          </div>
          <div class="card-meta">
            <span>${esc(r.level)}</span>
            <span>• ${esc(r.ahuId)}</span>
            <span>• ${fmtNum(r.area, 1)} m²</span>
          </div>
          <div class="specs-mini-grid">
            <div><span>Supply</span><strong>${fmtNum(r.supplyAir, 0)}</strong></div>
            <div><span>Return</span><strong>${fmtNum(r.returnAir, 0)}</strong></div>
            <div><span>ACPH</span><strong>${r.acph}</strong></div>
            <div><span>ΔP (Pa)</span><strong>${esc(r.pressure || '—')}</strong></div>
          </div>
        </article>`;
    }).join('');

    container.querySelectorAll('[data-rds-idx]').forEach(card => {
      card.addEventListener('click', () => openRdsModal(state.filteredRds[Number(card.dataset.rdsIdx)]));
    });
  }

  // --- 4. Render AHU Explorer ---
  function renderAhuList() {
    const q = $('ahuSearch').value.trim().toLowerCase();
    let entries = Object.entries(state.roomsByAhuId)
      .map(([ahuId, rooms]) => ({
        ahuId,
        ahuNo: rooms[0]?.ahuNo || '',
        rooms,
        totalSupply: rooms.reduce((s, r) => s + r.supplyAir, 0),
        totalReturn: rooms.reduce((s, r) => s + r.returnAir, 0),
        machine: state.mcByExactId[ahuId] || null
      }))
      .sort((a, b) => a.ahuId.localeCompare(b.ahuId));

    if (q) {
      entries = entries.filter(a => a.ahuId.toLowerCase().includes(q) || a.ahuNo.toLowerCase().includes(q));
    }

    $('ahuList').innerHTML = entries.map(a => `
      <article class="item-card" data-select-ahu="${esc(a.ahuId)}">
        <div class="card-top">
          <div class="card-title">${esc(a.ahuId)}</div>
          <span class="badge">${a.rooms.length} Rooms</span>
        </div>
        <div class="card-meta">
          <span>${esc(a.ahuNo)}</span>
          <span>• Supply: ${fmtNum(a.totalSupply, 0)} CMH</span>
          <span>• ${esc(a.rooms[0]?.level || '')}</span>
        </div>
        ${a.machine ? `<div class="pill-tag">⚙️ Linked Machine: ${esc(a.machine.name)}</div>` : ''}
      </article>`).join('');

    $('ahuList').querySelectorAll('[data-select-ahu]').forEach(el => {
      el.addEventListener('click', () => {
        renderAhuDetail(el.dataset.selectAhu);
        window.scrollTo({ top: 0, behavior: 'smooth' });
      });
    });
  }

  function renderAhuDetail(ahuId) {
    const rooms = state.roomsByAhuId[ahuId];
    if (!rooms) return;
    const mc = state.mcByExactId[ahuId];
    const sup = rooms.reduce((s, r) => s + r.supplyAir, 0);
    const ret = rooms.reduce((s, r) => s + r.returnAir, 0);

    const card = $('ahuDetailCard');
    card.classList.remove('hidden');
    card.innerHTML = `
      <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px;margin-bottom:8px;">
        <div>
          <h3>${esc(ahuId)} (${esc(rooms[0].ahuNo)})</h3>
          <p class="panel-desc" style="margin-bottom:0;">Serving ${rooms.length} Rooms • Supply: ${fmtNum(sup, 1)} CMH • Return: ${fmtNum(ret, 1)} CMH</p>
        </div>
        <button class="mini-primary-btn" id="btnCloseAhuCard">Close</button>
      </div>
      ${mc ? `<div class="linked-row" id="btnOpenAhuMc">
        <div><strong>⚙️ ${esc(mc.name)}</strong><div class="card-meta">${esc(mc.brand)} • ${esc(mc.capacity)} • ${esc(mc.location)}</div></div>
        <span>→</span>
      </div>` : ''}
      <table class="clean-table" style="margin-top:8px;">
        <thead><tr><th>Room</th><th>Class</th><th>ΔP</th><th>Supply CMH</th></tr></thead>
        <tbody>
          ${rooms.map((r, i) => `
            <tr data-ahu-room-idx="${i}" style="cursor:pointer;">
              <td><strong>${esc(r.roomNo || '—')}</strong><br><small>${esc(r.roomName)}</small></td>
              <td>Class ${esc(r.roomClass)}</td>
              <td>${esc(r.pressure)} Pa</td>
              <td>${fmtNum(r.supplyAir, 0)}</td>
            </tr>`).join('')}
        </tbody>
      </table>`;

    $('btnCloseAhuCard').addEventListener('click', () => card.classList.add('hidden'));
    if (mc) {
      $('btnOpenAhuMc').addEventListener('click', () => openMachineModal(mc));
    }
    card.querySelectorAll('[data-ahu-room-idx]').forEach(tr => {
      tr.addEventListener('click', () => openRdsModal(rooms[Number(tr.dataset.ahuRoomIdx)]));
    });
  }

  // --- 5. Modals (Machine, Instrument, RDS Room) ---
  function openMachineModal(m) {
    const key = getMcKey(m);
    state.modalCtx = { type: 'mc', item: m, key };

    $('modalBadge').textContent = m.department;
    $('modalTitle').textContent = m.name || 'Unnamed Equipment';
    $('modalSub').textContent = `ID: ${m.id || 'N/A'} | Sl. #${m.sl}`;
    $('modalPinBtn').textContent = state.favMc.has(key) ? '★' : '☆';
    $('modalPinBtn').classList.toggle('active', state.favMc.has(key));
    $('modalNoteBox').classList.remove('hidden');
    $('modalNoteInput').value = state.noteMc[key] || '';
    $('modalPrintBtn').classList.add('hidden');

    const rows = [
      ['Model', m.model], ['Brand', m.brand], ['Capacity', m.capacity],
      ['Origin', m.origin], ['Location & Room', m.location],
      ['NamePlate Name', m.namePlate], ['Receiving Date', m.receivingDate],
      ['Log Maintained By', m.logBy]
    ];

    let html = rows.map(([k, v]) => `
      <div class="spec-row"><span class="spec-label">${k}</span><span class="spec-value">${esc(v || '—')}</span></div>
    `).join('');

    // Equipped / Installed Instruments Section (Always shown clearly)
    const linkedInst = state.instByMachineKey[key] || [];
    html += `<div class="linked-box">
      <h4>🎛️ Equipped / Installed Instruments (${linkedInst.length})</h4>`;

    if (linkedInst.length > 0) {
      html += linkedInst.map((inst, i) => {
        const rangeText = (inst.range || inst.unit) ? `${inst.range} ${inst.unit}`.trim() : 'Range N/A';
        return `
          <div class="linked-row" data-jump-inst="${i}">
            <div style="min-width:0;">
              <div style="font-weight:700;font-size:0.86rem;">${esc(inst.description || 'Unnamed Instrument')}</div>
              <div class="card-meta" style="margin-top:2px;">
                <span class="mono-id ${inst.id ? '' : 'warn'}" style="font-size:0.7rem;padding:1px 5px;">${esc(inst.id || 'Pending ID')}</span>
                <span>• ${esc(rangeText)}</span>
                ${inst.location ? `<span>• ${esc(inst.location)}</span>` : ''}
              </div>
            </div>
            <span style="font-weight:700;color:var(--accent);flex-shrink:0;">→</span>
          </div>`;
      }).join('');
    } else {
      html += `<p class="panel-desc" style="margin-bottom:0;">No instruments mapped to this machine in MASTER INSTRUMENT LIST.xlsx.</p>`;
    }
    html += `</div>`;

    // Linked RDS Rooms (If this machine is an AHU)
    const linkedRooms = m.id ? (state.roomsByAhuId[m.id.toUpperCase()] || []) : [];
    if (linkedRooms.length) {
      html += `<div class="linked-box"><h4>🏢 Served Cleanrooms / RDS (${linkedRooms.length} Rooms)</h4>` +
        linkedRooms.map((rm, i) => `
          <div class="linked-row" data-jump-room="${i}">
            <div><strong>${esc(rm.roomNo || 'No Room No.')} — ${esc(rm.roomName)}</strong><div class="card-meta">Class ${esc(rm.roomClass)} • Supply: ${fmtNum(rm.supplyAir, 0)} CMH</div></div>
            <span style="font-weight:700;color:var(--accent);">→</span>
          </div>`).join('') + `</div>`;
    }

    $('modalBody').innerHTML = html;
    $('modalBody').querySelectorAll('[data-jump-inst]').forEach(el => {
      el.addEventListener('click', () => openInstModal(linkedInst[Number(el.dataset.jumpInst)]));
    });
    $('modalBody').querySelectorAll('[data-jump-room]').forEach(el => {
      el.addEventListener('click', () => openRdsModal(linkedRooms[Number(el.dataset.jumpRoom)]));
    });

    $('detailModal').classList.remove('hidden');
  }

  function openInstModal(inst) {
    const key = getInstKey(inst);
    state.modalCtx = { type: 'inst', item: inst, key };

    $('modalBadge').textContent = inst.instCode ? `${inst.deptCode} • ${inst.instCode}` : (inst.deptCode || 'Instrument');
    $('modalTitle').textContent = inst.description || 'Unnamed Instrument';
    $('modalSub').textContent = `ID: ${inst.id || 'NOT ASSIGNED'} | Sl. #${inst.sl}`;
    $('modalPinBtn').textContent = state.favInst.has(key) ? '★' : '☆';
    $('modalPinBtn').classList.toggle('active', state.favInst.has(key));
    $('modalNoteBox').classList.remove('hidden');
    $('modalNoteInput').value = state.noteInst[key] || '';
    $('modalPrintBtn').classList.add('hidden');

    const rows = [
      ['Parent M/C (Excel)', inst.parentMc],
      ['Mounting Location', inst.location],
      ['Operating Range', inst.range],
      ['Measuring Unit', inst.unit],
      ['Remarks', inst.remarks]
    ];

    let html = rows.map(([k, v]) => `
      <div class="spec-row"><span class="spec-label">${k}</span><span class="spec-value">${esc(v || '—')}</span></div>
    `).join('');

    if (inst.linkedMachine) {
      const lm = inst.linkedMachine;
      html += `<div class="linked-box"><h4>⚙️ Linked Parent Machine</h4>
        <div class="linked-row" id="jumpParentMc">
          <div><strong>${esc(lm.name)}</strong><div class="card-meta">${esc(lm.id || 'No ID')} • ${esc(lm.location)}</div></div>
          <span style="font-weight:700;color:var(--accent);">→</span>
        </div></div>`;
    }

    $('modalBody').innerHTML = html;
    if (inst.linkedMachine) {
      $('jumpParentMc').addEventListener('click', () => openMachineModal(inst.linkedMachine));
    }
    $('detailModal').classList.remove('hidden');
  }

  function openRdsModal(r) {
    state.modalCtx = { type: 'rds', item: r, key: r.id };

    $('modalBadge').textContent = `Class ${r.roomClass}`;
    $('modalTitle').textContent = r.roomName;
    $('modalSub').textContent = `${r.roomNo || 'No Room No.'} • ${r.level}`;
    $('modalPinBtn').textContent = state.favRds.has(r.id) ? '★' : '☆';
    $('modalPinBtn').classList.toggle('active', state.favRds.has(r.id));
    $('modalNoteBox').classList.add('hidden');
    $('modalPrintBtn').classList.remove('hidden');

    const netAir = r.supplyAir - r.returnAir;
    const maxDim = Math.max(r.length, r.width, 1);
    const rectW = Math.max(48, Math.round((r.length / maxDim) * 120));
    const rectH = Math.max(36, Math.round((r.width / maxDim) * 85));

    const rows = [
      ['Level / Floor', r.level],
      ['Room Number', r.roomNo || 'Missing'],
      ['Dimensions (L×W×H)', `${r.length}m × ${r.width}m × ${r.height}m`],
      ['Floor Area / Volume', `${fmtNum(r.area, 2)} m² / ${fmtNum(r.volume, 2)} m³`],
      ['AHU ID / No.', `${r.ahuId} (${r.ahuNo})`],
      ['Design ACPH', `${r.acph} changes/hr`],
      ['Temperature (°C)', r.temp || '—'],
      ['Relative Humidity (RH)', r.rh || 'Blank'],
      ['Diff. Pressure (ΔP)', `${r.pressure || '—'} Pa`],
      ['Supply / Return Air', `${fmtNum(r.supplyAir, 1)} / ${fmtNum(r.returnAir, 1)} CMH`],
      ['Net Air Offset', `${netAir >= 0 ? '+' : ''}${fmtNum(netAir, 1)} CMH`]
    ];

    let html = rows.map(([k, v]) => `
      <div class="spec-row"><span class="spec-label">${k}</span><span class="spec-value">${esc(v)}</span></div>
    `).join('');

    html += `
      <div class="geo-box">
        <div class="geo-rect" style="width:${rectW}px;height:${rectH}px;">${r.length}m × ${r.width}m</div>
        <div style="font-size:0.78rem;"><strong>Ceiling Height:</strong> ${r.height}m<br><strong>Volume:</strong> ${fmtNum(r.volume, 1)} m³</div>
      </div>`;

    // Cross-link to AHU Machine & Machines inside this room
    const ahuMachine = r.ahuId ? state.mcByExactId[r.ahuId.toUpperCase()] : null;
    const roomNumClean = r.roomNo.replace(/[^a-zA-Z0-9]/g, '').toLowerCase();
    const machinesInRoom = roomNumClean
      ? state.machines.filter(m => m.location.replace(/[^a-zA-Z0-9]/g, '').toLowerCase().includes(roomNumClean))
      : [];

    if (ahuMachine || machinesInRoom.length) {
      html += `<div class="linked-box"><h4>Linked Equipment</h4>`;
      if (ahuMachine) {
        html += `<div class="linked-row" id="jumpRdsAhuMc">
          <div><strong>❄️ AHU Unit: ${esc(ahuMachine.name)}</strong><div class="card-meta">${esc(ahuMachine.id)} • ${esc(ahuMachine.capacity)}</div></div>
          <span style="font-weight:700;color:var(--accent);">→</span>
        </div>`;
      }
      machinesInRoom.forEach((m, i) => {
        html += `<div class="linked-row" data-jump-room-mc="${i}">
          <div><strong>⚙️ ${esc(m.name)}</strong><div class="card-meta">${esc(m.id)} • ${esc(m.location)}</div></div>
          <span style="font-weight:700;color:var(--accent);">→</span>
        </div>`;
      });
      html += `</div>`;
    }

    $('modalBody').innerHTML = html;
    if (ahuMachine) {
      $('jumpRdsAhuMc').addEventListener('click', () => openMachineModal(ahuMachine));
    }
    $('modalBody').querySelectorAll('[data-jump-room-mc]').forEach(el => {
      el.addEventListener('click', () => openMachineModal(machinesInRoom[Number(el.dataset.jumpRoomMc)]));
    });

    $('detailModal').classList.remove('hidden');
  }

  // --- Modal Actions (Pin, Note, Copy, WhatsApp, Print) ---
  function handleModalPin() {
    const ctx = state.modalCtx;
    if (!ctx) return;
    if (ctx.type === 'mc') {
      state.favMc.has(ctx.key) ? state.favMc.delete(ctx.key) : state.favMc.add(ctx.key);
      localStorage.setItem(STORAGE.FAV_MC, JSON.stringify([...state.favMc]));
      $('modalPinBtn').textContent = state.favMc.has(ctx.key) ? '★' : '☆';
      renderMachines();
    } else if (ctx.type === 'inst') {
      state.favInst.has(ctx.key) ? state.favInst.delete(ctx.key) : state.favInst.add(ctx.key);
      localStorage.setItem(STORAGE.FAV_INST, JSON.stringify([...state.favInst]));
      $('modalPinBtn').textContent = state.favInst.has(ctx.key) ? '★' : '☆';
      renderInstruments();
    } else if (ctx.type === 'rds') {
      state.favRds.has(ctx.key) ? state.favRds.delete(ctx.key) : state.favRds.add(ctx.key);
      localStorage.setItem(STORAGE.FAV_RDS, JSON.stringify([...state.favRds]));
      $('modalPinBtn').textContent = state.favRds.has(ctx.key) ? '★' : '☆';
      renderRdsRooms();
    }
    showToast('Bookmark updated!');
  }

  function handleSaveNote() {
    const ctx = state.modalCtx;
    if (!ctx) return;
    const val = $('modalNoteInput').value.trim();
    if (ctx.type === 'mc') {
      val ? (state.noteMc[ctx.key] = val) : delete state.noteMc[ctx.key];
      localStorage.setItem(STORAGE.NOTE_MC, JSON.stringify(state.noteMc));
      renderMachines();
    } else if (ctx.type === 'inst') {
      val ? (state.noteInst[ctx.key] = val) : delete state.noteInst[ctx.key];
      localStorage.setItem(STORAGE.NOTE_INST, JSON.stringify(state.noteInst));
      renderInstruments();
    }
    showToast('Note saved on device!');
  }

  function getShareSummary() {
    const ctx = state.modalCtx;
    if (!ctx) return '';
    const x = ctx.item;
    if (ctx.type === 'mc') {
      const insts = state.instByMachineKey[ctx.key] || [];
      const instSummary = insts.length
        ? `\nInstalled Instruments (${insts.length}): ` + insts.map(i => `${i.description} [${i.id || 'No ID'}]`).join(', ')
        : '';
      return `Machine: ${x.name}\nID: ${x.id || 'N/A'}\nDept: ${x.department}\nBrand/Model: ${x.brand} / ${x.model}\nLocation: ${x.location}${instSummary}`;
    }
    if (ctx.type === 'inst') {
      return `Instrument: ${x.description}\nID: ${x.id || 'Pending'}\nParent M/C: ${x.parentMc}\nRange: ${x.range} ${x.unit}\nLocation: ${x.location}`;
    }
    return `RDS Room: ${x.roomNo || 'N/A'} - ${x.roomName}\nLevel: ${x.level} | Class: ${x.roomClass}\nAHU: ${x.ahuId} | ACPH: ${x.acph}\nTemp: ${x.temp}, RH: ${x.rh || 'N/A'}, ΔP: ${x.pressure} Pa\nSupply/Return: ${x.supplyAir}/${x.returnAir} CMH`;
  }

  // --- Machine Compare ---
  function toggleMcCompare(m) {
    const key = getMcKey(m);
    const idx = state.compareMcList.findIndex(x => getMcKey(x) === key);
    if (idx >= 0) state.compareMcList.splice(idx, 1);
    else {
      if (state.compareMcList.length >= 3) return showToast('Max 3 machines can be compared!');
      state.compareMcList.push(m);
    }
    updateMcCompareBar();
    renderMachines();
  }

  function updateMcCompareBar() {
    const show = state.compareMcList.length > 0 && state.activeView === 'machines';
    $('mcCompareBar').classList.toggle('hidden', !show);
    $('mcCompareCount').textContent = `${state.compareMcList.length} machine(s) selected`;
  }

  // --- 6. Analytics & Comparison Panels ---
  function renderAnalytics() {
    const p = state.activeAnaPanel;
    const out = $('anaContent');

    if (p === 'overview') {
      const totalSupply = state.rooms.reduce((s, r) => s + r.supplyAir, 0);
      out.innerHTML = `
        <div class="kpi-grid">
          <div class="kpi-card"><div class="kpi-val">${state.machines.length}</div><div class="kpi-lbl">Total Machines</div></div>
          <div class="kpi-card"><div class="kpi-val">${state.instruments.length}</div><div class="kpi-lbl">Total Instruments</div></div>
          <div class="kpi-card"><div class="kpi-val">${state.rooms.length}</div><div class="kpi-lbl">RDS Rooms</div></div>
          <div class="kpi-card"><div class="kpi-val">${fmtNum(totalSupply, 0)}</div><div class="kpi-lbl">Total Supply CMH</div></div>
        </div>
        <div class="panel-card">
          <h3>Machines by Department</h3>
          ${renderBars(groupCount(state.machines, m => m.department), state.machines.length, 'success')}
        </div>
        <div class="panel-card">
          <h3>Cleanrooms by Class</h3>
          ${renderBars(groupCount(state.rooms, r => `Class ${r.roomClass}`), state.rooms.length, '')}
        </div>`;
    } else if (p === 'rds-ana') {
      const levels = [...new Set(state.rooms.map(r => r.level))].sort();
      out.innerHTML = `
        <div class="panel-card">
          <h3>Level-wise Airflow Balance (CMH)</h3>
          <table class="clean-table">
            <thead><tr><th>Level</th><th>Rooms</th><th>Supply</th><th>Return</th></tr></thead>
            <tbody>
              ${levels.map(l => {
                const sub = state.rooms.filter(r => r.level === l);
                return `<tr>
                  <td><strong>${esc(l)}</strong></td>
                  <td>${sub.length}</td>
                  <td>${fmtNum(sub.reduce((a, b) => a + b.supplyAir, 0), 0)}</td>
                  <td>${fmtNum(sub.reduce((a, b) => a + b.returnAir, 0), 0)}</td>
                </tr>`;
              }).join('')}
            </tbody>
          </table>
        </div>`;
    } else if (p === 'inst-ana') {
      const assigned = state.instruments.filter(i => i.id).length;
      const linked = state.instruments.filter(i => i.linkedMachine).length;
      out.innerHTML = `
        <div class="kpi-grid">
          <div class="kpi-card"><div class="kpi-val">${assigned}</div><div class="kpi-lbl">ID Assigned</div></div>
          <div class="kpi-card"><div class="kpi-val" style="color:var(--warning)">${state.instruments.length - assigned}</div><div class="kpi-lbl">Pending ID</div></div>
          <div class="kpi-card"><div class="kpi-val" style="color:var(--success)">${linked}</div><div class="kpi-lbl">Linked to Machine</div></div>
          <div class="kpi-card"><div class="kpi-val">${state.instruments.length - linked}</div><div class="kpi-lbl">Unlinked</div></div>
        </div>
        <div class="panel-card">
          <h3>Instruments by Type Code</h3>
          ${renderBars(groupCount(state.instruments, i => i.instCode || 'NO ID').slice(0, 10), state.instruments.length, 'warn')}
        </div>`;
    } else if (p === 'audit') {
      const checks = [
        ['Machines Missing ID', state.machines.filter(m => !m.id).length],
        ['Machines Missing Location', state.machines.filter(m => !m.location).length],
        ['Instruments Pending ID', state.instruments.filter(i => !i.id).length],
        ['RDS Rooms Missing Room No.', state.rooms.filter(r => !r.roomNo).length],
        ['RDS Rooms Missing RH (%)', state.rooms.filter(r => !r.rh).length]
      ];
      out.innerHTML = `
        <div class="panel-card">
          <h3>Combined 3-Excel Data Health Audit</h3>
          ${checks.map(([lbl, cnt]) => `
            <div class="audit-row">
              <span>${lbl}</span>
              <span class="pill-count ${cnt === 0 ? 'ok' : ''}">${cnt}</span>
            </div>`).join('')}
        </div>`;
    } else if (p === 'compare-rooms') {
      const opts = state.rooms.map(r => `<option value="${r.id}">${esc(r.roomNo || 'No No.')} — ${esc(r.roomName)}</option>`).join('');
      out.innerHTML = `
        <div class="panel-card">
          <h3>Side-by-Side Room Comparison</h3>
          <select id="cmpRoomA" class="full-select">${opts}</select>
          <select id="cmpRoomB" class="full-select">${opts}</select>
          <div id="cmpRoomTable"></div>
        </div>`;
      if (state.rooms.length > 1) $('cmpRoomB').value = String(state.rooms[1].id);
      const drawRoomCmp = () => {
        const a = state.rooms.find(r => r.id === Number($('cmpRoomA').value));
        const b = state.rooms.find(r => r.id === Number($('cmpRoomB').value));
        if (!a || !b) return;
        const rows = [
          ['Level', a.level, b.level],
          ['Class', `Class ${a.roomClass}`, `Class ${b.roomClass}`],
          ['AHU', a.ahuId, b.ahuId],
          ['Area (m²)', fmtNum(a.area, 1), fmtNum(b.area, 1)],
          ['Temp / RH', `${a.temp} / ${a.rh || '—'}`, `${b.temp} / ${b.rh || '—'}`],
          ['ΔP (Pa)', a.pressure, b.pressure],
          ['ACPH', a.acph, b.acph],
          ['Supply CMH', fmtNum(a.supplyAir, 0), fmtNum(b.supplyAir, 0)],
          ['Return CMH', fmtNum(a.returnAir, 0), fmtNum(b.returnAir, 0)]
        ];
        $('cmpRoomTable').innerHTML = `
          <table class="clean-table">
            <thead><tr><th>Spec</th><th>${esc(a.roomNo || 'Room A')}</th><th>${esc(b.roomNo || 'Room B')}</th></tr></thead>
            <tbody>${rows.map(([k, v1, v2]) => `<tr><td><strong>${k}</strong></td><td>${esc(v1)}</td><td>${esc(v2)}</td></tr>`).join('')}</tbody>
          </table>`;
      };
      $('cmpRoomA').addEventListener('change', drawRoomCmp);
      $('cmpRoomB').addEventListener('change', drawRoomCmp);
      drawRoomCmp();
    } else if (p === 'compare-mc') {
      if (state.compareMcList.length < 2) {
        out.innerHTML = `<div class="panel-card"><p class="panel-desc">Go to the <strong>Machines</strong> tab and tap <strong>+ Compare</strong> on 2 or 3 machines first.</p></div>`;
        return;
      }
      const list = state.compareMcList;
      const fields = [['ID', 'id'], ['Dept', 'department'], ['Brand', 'brand'], ['Model', 'model'], ['Capacity', 'capacity'], ['Location', 'location']];
      out.innerHTML = `
        <div class="panel-card">
          <h3>Machine Comparison (${list.length} Selected)</h3>
          <table class="clean-table">
            <thead><tr><th>Spec</th>${list.map(m => `<th>${esc(m.name)}</th>`).join('')}</tr></thead>
            <tbody>${fields.map(([lbl, prop]) => `<tr><td><strong>${lbl}</strong></td>${list.map(m => `<td>${esc(m[prop] || '—')}</td>`).join('')}</tr>`).join('')}</tbody>
          </table>
        </div>`;
    }
  }

  function groupCount(arr, fn) {
    const map = {};
    arr.forEach(x => {
      const k = fn(x) || 'Unknown';
      map[k] = (map[k] || 0) + 1;
    });
    return Object.entries(map).sort((a, b) => b[1] - a[1]);
  }

  function renderBars(entries, total, color) {
    const max = entries.length ? entries[0][1] : 1;
    return entries.map(([lbl, cnt]) => `
      <div class="bar-item">
        <div class="bar-head"><span><strong>${esc(lbl)}</strong></span><span>${cnt} (${total ? ((cnt / total) * 100).toFixed(1) : 0}%)</span></div>
        <div class="bar-track"><div class="bar-fill ${color}" style="width:${Math.round((cnt / max) * 100)}%"></div></div>
      </div>`).join('');
  }

  // --- Event Binding ---
  function bindEvents() {
    $('btnReloadExcel').addEventListener('click', () => loadAllDatabases(true));

    // Bottom Navigation
    document.querySelectorAll('.nav-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        document.querySelectorAll('.nav-btn').forEach(b => b.classList.remove('active'));
        btn.classList.add('active');
        state.activeView = btn.dataset.view;

        document.querySelectorAll('.view-section').forEach(s => s.classList.remove('active'));
        $(`view-${state.activeView}`).classList.add('active');

        document.querySelectorAll('.ctrl-panel').forEach(c => c.classList.add('hidden'));
        const activeCtrl = $(`ctrl-${state.activeView}`);
        if (activeCtrl) activeCtrl.classList.remove('hidden');

        if (state.activeView === 'analytics') renderAnalytics();
        updateMcCompareBar();
        updateHeader();
      });
    });

    // Machine Filters
    $('mcSearch').addEventListener('input', () => {
      $('mcClear').classList.toggle('hidden', !$('mcSearch').value);
      renderMachines();
    });
    $('mcClear').addEventListener('click', () => {
      $('mcSearch').value = '';
      $('mcClear').classList.add('hidden');
      renderMachines();
    });
    $('mcDeptChips').addEventListener('click', e => {
      if (!e.target.classList.contains('chip')) return;
      $('mcDeptChips').querySelectorAll('.chip').forEach(c => c.classList.remove('active'));
      e.target.classList.add('active');
      state.mcDept = e.target.dataset.dept;
      renderMachines();
    });
    $('mcLocFilter').addEventListener('change', renderMachines);
    $('mcReset').addEventListener('click', () => {
      $('mcSearch').value = '';
      $('mcClear').classList.add('hidden');
      state.mcDept = 'ALL';
      $('mcLocFilter').value = 'ALL';
      $('mcDeptChips').querySelectorAll('.chip').forEach(c => c.classList.toggle('active', c.dataset.dept === 'ALL'));
      renderMachines();
    });
    $('mcExportCsv').addEventListener('click', () => {
      const rows = [['Sl', 'Name', 'ID', 'Department', 'Brand', 'Model', 'Location'],
        ...state.filteredMc.map(m => [m.sl, m.name, m.id, m.department, m.brand, m.model, m.location])];
      const csv = rows.map(r => r.map(v => `"${String(v).replace(/"/g, '""')}"`).join(',')).join('\n');
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv' }));
      a.download = `Machines_${state.mcDept}.csv`;
      a.click();
    });

    // Instrument Filters
    $('instSearch').addEventListener('input', () => {
      $('instClear').classList.toggle('hidden', !$('instSearch').value);
      renderInstruments();
    });
    $('instClear').addEventListener('click', () => {
      $('instSearch').value = '';
      $('instClear').classList.add('hidden');
      renderInstruments();
    });
    $('instDeptChips').addEventListener('click', e => {
      if (!e.target.classList.contains('chip')) return;
      $('instDeptChips').querySelectorAll('.chip').forEach(c => c.classList.remove('active'));
      e.target.classList.add('active');
      state.instDept = e.target.dataset.idept;
      renderInstruments();
    });
    $('instParentFilter').addEventListener('change', renderInstruments);
    $('instCodeFilter').addEventListener('change', renderInstruments);
    $('instReset').addEventListener('click', () => {
      $('instSearch').value = '';
      $('instClear').classList.add('hidden');
      state.instDept = 'ALL';
      $('instParentFilter').value = 'ALL';
      $('instCodeFilter').value = 'ALL';
      $('instDeptChips').querySelectorAll('.chip').forEach(c => c.classList.toggle('active', c.dataset.idept === 'ALL'));
      renderInstruments();
    });

    // RDS Filters
    $('rdsSearch').addEventListener('input', () => {
      $('rdsClear').classList.toggle('hidden', !$('rdsSearch').value);
      renderRdsRooms();
    });
    $('rdsClear').addEventListener('click', () => {
      $('rdsSearch').value = '';
      $('rdsClear').classList.add('hidden');
      renderRdsRooms();
    });
    $('rdsLevelChips').addEventListener('click', e => {
      if (!e.target.dataset.level) return;
      $('rdsLevelChips').querySelectorAll('.chip').forEach(c => c.classList.remove('active'));
      e.target.classList.add('active');
      state.rdsLevel = e.target.dataset.level;
      renderRdsRooms();
    });
    $('rdsClassChips').addEventListener('click', e => {
      if (!e.target.dataset.rclass) return;
      $('rdsClassChips').querySelectorAll('.chip[data-rclass]').forEach(c => c.classList.remove('active'));
      e.target.classList.add('active');
      state.rdsClass = e.target.dataset.rclass;
      renderRdsRooms();
    });
    $('rdsMissingChip').addEventListener('click', e => {
      state.rdsMissingOnly = !state.rdsMissingOnly;
      e.currentTarget.classList.toggle('active', state.rdsMissingOnly);
      renderRdsRooms();
    });
    $('rdsAhuFilter').addEventListener('change', renderRdsRooms);
    $('rdsSort').addEventListener('change', renderRdsRooms);
    $('rdsReset').addEventListener('click', () => {
      $('rdsSearch').value = '';
      $('rdsClear').classList.add('hidden');
      state.rdsLevel = 'ALL';
      state.rdsClass = 'ALL';
      state.rdsMissingOnly = false;
      $('rdsAhuFilter').value = 'ALL';
      $('rdsSort').value = 'default';
      $('rdsMissingChip').classList.remove('active');
      $('rdsLevelChips').querySelectorAll('.chip').forEach(c => c.classList.toggle('active', c.dataset.level === 'ALL'));
      $('rdsClassChips').querySelectorAll('.chip[data-rclass]').forEach(c => c.classList.toggle('active', c.dataset.rclass === 'ALL'));
      renderRdsRooms();
    });

    // AHU Search
    $('ahuSearch').addEventListener('input', renderAhuList);

    // Analytics Sub-tabs
    $('anaSubTabs').addEventListener('click', e => {
      if (!e.target.dataset.panel) return;
      $('anaSubTabs').querySelectorAll('.chip').forEach(c => c.classList.remove('active'));
      e.target.classList.add('active');
      state.activeAnaPanel = e.target.dataset.panel;
      renderAnalytics();
    });

    // Compare Bar Buttons
    $('btnOpenMcCompare').addEventListener('click', () => {
      state.activeAnaPanel = 'compare-mc';
      document.querySelector('[data-view="analytics"]').click();
      $('anaSubTabs').querySelectorAll('.chip').forEach(c => c.classList.toggle('active', c.dataset.panel === 'compare-mc'));
      renderAnalytics();
    });
    $('btnClearMcCompare').addEventListener('click', () => {
      state.compareMcList = [];
      updateMcCompareBar();
      renderMachines();
    });

    // Modal Controls
    $('modalCloseBtn').addEventListener('click', () => $('detailModal').classList.add('hidden'));
    $('detailModal').addEventListener('click', e => {
      if (e.target.id === 'detailModal') $('detailModal').classList.add('hidden');
    });
    $('modalPinBtn').addEventListener('click', handleModalPin);
    $('modalSaveNoteBtn').addEventListener('click', handleSaveNote);
    $('modalCopyBtn').addEventListener('click', () => {
      navigator.clipboard.writeText(getShareSummary()).then(() => showToast('Copied to clipboard!'));
    });
    $('modalShareBtn').addEventListener('click', () => {
      window.open(`https://wa.me/?text=${encodeURIComponent(getShareSummary())}`, '_blank');
    });
    $('modalPrintBtn').addEventListener('click', () => window.print());
  }
})();