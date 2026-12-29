import {
  SQL_SCHEMA_SNIPPET,
  checkSupabaseHealth,
  fetchMonthRecords,
  upsertRecords,
  deleteDayRecord,
  clearMonthRecords,
} from './supabase.js';

import {
  EXPORT_COLUMNS_CATALOG,
  EXPORTED_EXCEL_COLUMN_NAMES,
  CATEGORY_LABELS,
  categorizeColumn,
  parseSalesExcelFile,
  exportSelectedColumnsToXlsx,
} from './excel-engine.js';

const today = new Date();
const defaultMonthKey = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}`;

function normalizePharmacyCode(raw) {
  const cleaned = String(raw || '').trim().toUpperCase().replace(/[\s_-]+/g, '');
  if (!cleaned) return '';
  const match = cleaned.match(/^P?0*(\d+)$/);
  if (match) {
    return `P${match[1].padStart(4, '0')}`;
  }
  return cleaned;
}

const state = {
  pharmacyCode: normalizePharmacyCode(localStorage.getItem('mono_pharmacy_code') || ''),
  pharmacistName: localStorage.getItem('mono_pharmacist_name') || '',
  activeTab: 'analytics',
  currentMonth: defaultMonthKey,
  activeRawExcel: null,
  activeMappedRecord: null,
  historyRows: [],
  selectedExportCols: EXPORT_COLUMNS_CATALOG.filter((c) => c.defaultSelected).map((c) => c.key),
  exportDayScope: 'all', // 'all' | 'range' | 'pick'
  exportPickedDays: new Set(),
  exportMonthRows: [],
  charts: {
    achievement: null,
    cashTier: null,
    historyTrend: null,
  },
};

const EDITABLE_METRICS = EXPORT_COLUMNS_CATALOG.filter((c) => c.key !== 'day_number');

const $ = (sel) => document.querySelector(sel);
const $$ = (sel) => Array.from(document.querySelectorAll(sel));

function formatNum(val, decimals = 0) {
  const n = Number(val ?? 0);
  if (!Number.isFinite(n)) return '0';
  return n.toLocaleString('en-US', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
}

function formatPct(val) {
  const n = Number(val ?? 0);
  return `${n.toFixed(2)}%`;
}

function getStatusColor(pct, metricKey = '') {
  if (metricKey === 'own_brand_share') {
    if (pct >= 50) {
      return { stroke: '#065F46', badge: 'badge-pass', text: 'Achieved (50%+)', cellCls: 'pct-cell-dark-green', ringCls: 'ring-status-dark-green' };
    }
    return { stroke: '#DC2626', badge: 'badge-low', text: 'Below (<50%)', cellCls: 'pct-cell-red', ringCls: 'ring-status-red' };
  }
  if (pct >= 100) {
    return { stroke: '#065F46', badge: 'badge-pass', text: 'Achieved', cellCls: 'pct-cell-dark-green', ringCls: 'ring-status-dark-green' };
  }
  if (pct >= 90) {
    return { stroke: '#22C55E', badge: 'badge-warn', text: 'On Track', cellCls: 'pct-cell-light-green', ringCls: 'ring-status-light-green' };
  }
  return { stroke: '#DC2626', badge: 'badge-low', text: 'Below (<90%)', cellCls: 'pct-cell-red', ringCls: 'ring-status-red' };
}

function showToast(message, undoCallback = null) {
  const container = $('#toast-container');
  const toast = document.createElement('div');
  toast.className = 'toast';
  const textSpan = document.createElement('span');
  textSpan.textContent = message;
  toast.appendChild(textSpan);

  if (undoCallback) {
    const undoBtn = document.createElement('button');
    undoBtn.type = 'button';
    undoBtn.className = 'toast-undo';
    undoBtn.textContent = 'Undo';
    undoBtn.addEventListener('click', () => {
      undoCallback();
      toast.remove();
    });
    toast.appendChild(undoBtn);
  }

  container.appendChild(toast);
  setTimeout(() => toast.remove(), undoCallback ? 6500 : 3800);
}

function askConfirm({ title, message, okLabel = 'Delete' }) {
  return new Promise((resolve) => {
    const modal = $('#confirm-modal');
    $('#confirm-title').textContent = title;
    $('#confirm-message').textContent = message;
    $('#confirm-ok-btn').textContent = okLabel;
    modal.classList.remove('hidden');

    const cleanup = (result) => {
      modal.classList.add('hidden');
      $('#confirm-ok-btn').removeEventListener('click', onOk);
      $('#confirm-cancel-btn').removeEventListener('click', onCancel);
      resolve(result);
    };
    const onOk = () => cleanup(true);
    const onCancel = () => cleanup(false);

    $('#confirm-ok-btn').addEventListener('click', onOk);
    $('#confirm-cancel-btn').addEventListener('click', onCancel);
  });
}

// Initialize Upload Date Controls (Default: Today)
function initUploadDateControls() {
  const daySel = $('#upload-day-select');
  const monthSel = $('#upload-month-select');
  const yearSel = $('#upload-year-select');

  daySel.innerHTML = Array.from({ length: 31 }, (_, i) => i + 1)
    .map((d) => `<option value="${d}">${String(d).padStart(2, '0')}</option>`)
    .join('');

  const monthNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  monthSel.innerHTML = monthNames
    .map((name, idx) => `<option value="${String(idx + 1).padStart(2, '0')}">${String(idx + 1).padStart(2, '0')} - ${name}</option>`)
    .join('');

  const curY = today.getFullYear();
  yearSel.innerHTML = [curY - 1, curY, curY + 1]
    .map((y) => `<option value="${y}">${y}</option>`)
    .join('');

  daySel.value = String(today.getDate());
  monthSel.value = String(today.getMonth() + 1).padStart(2, '0');
  yearSel.value = String(curY);
}

// Preloader & Kinetic Logo
function runPreloader() {
  const preloader = $('#preloader');
  const prefersReduced = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  if (prefersReduced || !window.gsap) {
    preloader.classList.add('hidden');
    return;
  }

  const counter = { val: 0 };
  const tl = window.gsap.timeline({
    onComplete: () => {
      preloader.classList.add('hidden');
      animateHeaderLogo();
    },
  });

  tl.to('#preloader-ring', { strokeDashoffset: 0, duration: 0.55, ease: 'power2.out' }, 0)
    .to('#preloader-pulse', { strokeDashoffset: 0, duration: 0.45, ease: 'power2.inOut' }, 0.1)
    .to(
      counter,
      {
        val: 100,
        duration: 0.55,
        ease: 'power2.out',
        onUpdate: () => {
          $('#preloader-pct').textContent = `${Math.round(counter.val)}%`;
        },
      },
      0
    )
    .to('.preloader-core', { opacity: 0, scale: 0.92, duration: 0.18 }, 0.62)
    .to('.preloader-curtain-top', { yPercent: -100, duration: 0.4, ease: 'power4.inOut' }, 0.68)
    .to('.preloader-curtain-bottom', { yPercent: 100, duration: 0.4, ease: 'power4.inOut' }, 0.68);
}

function animateHeaderLogo() {
  if (!window.gsap) return;
  window.gsap.from('.logo-bar-1, .logo-bar-2, .logo-bar-3', {
    scaleY: 0,
    transformOrigin: 'center bottom',
    stagger: 0.08,
    duration: 0.5,
    ease: 'back.out(1.7)',
  });
}

function showLoginOrApp() {
  if (state.pharmacyCode) {
    $('#login-screen').classList.add('hidden');
    $('#app-shell').classList.remove('hidden');
    $('#active-pharmacy-code').textContent = state.pharmacyCode;
    initAuthenticatedApp();
  } else {
    $('#app-shell').classList.add('hidden');
    $('#login-screen').classList.remove('hidden');
  }
}

function handleLoginSubmit(e) {
  e.preventDefault();
  const codeInput = $('#pharmacy-code-input');
  const nameInput = $('#pharmacist-name-input');
  const errEl = $('#login-error');
  const code = normalizePharmacyCode(codeInput.value);

  if (!code || code.length < 2) {
    errEl.textContent = 'Please enter a valid Pharmacy Code (e.g. P0741).';
    errEl.classList.remove('hidden');
    codeInput.focus();
    return;
  }

  errEl.classList.add('hidden');
  state.pharmacyCode = code;
  state.pharmacistName = nameInput.value.trim();
  localStorage.setItem('mono_pharmacy_code', state.pharmacyCode);
  localStorage.setItem('mono_pharmacist_name', state.pharmacistName);
  showToast(`Signed in to branch ${state.pharmacyCode}`);
  showLoginOrApp();
}

async function verifySupabase() {
  const pill = $('#supabase-status-pill');
  const text = $('#supabase-status-text');

  pill.className = 'status-pill status-checking';
  text.textContent = 'Checking...';

  const health = await checkSupabaseHealth();
  if (health.ready) {
    pill.className = 'status-pill status-ok';
    text.textContent = 'Connected';
  } else {
    pill.className = 'status-pill status-warn';
    text.textContent = 'Offline';
  }
}

const POWERUPS_API_BASE = 'https://powerups.mono939522.workers.dev';

function extractFixedTargetsFromExcel(raw, mapped) {
  const num = (v) => {
    const n = Number(v);
    return Number.isFinite(n) && n > 0 ? Math.round(n) : 0;
  };
  const pick = (keys, fallback = 0) => {
    if (raw) {
      for (const k of keys) {
        if (raw[k] != null && raw[k] !== '') {
          const val = num(raw[k]);
          if (val > 0) return val;
        }
      }
    }
    return num(fallback);
  };
  return {
    ts_target: pick(['TS Target', 'ts_target'], mapped?.ts_target),
    diamond_target: pick(['Diamond Target', 'diamond_target'], 0),
    gold_target: pick(['Gold Target', 'gold_target'], 0),
    silver_target: pick(['Silver Target', 'silver_target'], 0),
    ownbrand_target: pick(['Own Brand Target', 'own_brand_target', 'ownbrand_target'], mapped?.own_brand_target),
    area: String(raw?.['Region'] || mapped?.region || '').trim(),
    supervisor: String(raw?.['Supervisor'] || '').trim(),
  };
}

function setPowerUpsBadge(status, text) {
  const pill = $('#powerups-sync-badge');
  const txt = $('#powerups-sync-text');
  if (!pill || !txt) return;
  pill.className = `status-pill ${status === 'ok' ? 'status-ok' : status === 'warn' ? 'status-warn' : 'status-checking'}`;
  txt.textContent = text;
}

function getPowerUpsUrl() {
  const m = state.currentMonth || defaultMonthKey;
  const p = encodeURIComponent(state.pharmacyCode || '');
  return `powerups.html?pharmacy=${p}&month=${encodeURIComponent(m)}&auto=1`;
}

function notifyPowerUpsFrame(forceReload = false, targetSynced = false, boosting = null) {
  const frame = $('#powerups-frame');
  const openLink = $('#open-powerups-tab-link');
  const targetUrl = getPowerUpsUrl();
  if (openLink) openLink.href = targetUrl;
  if (boosting && state.pharmacyCode && state.currentMonth) {
    try {
      localStorage.setItem(`powerups_boosting_${state.pharmacyCode}_${state.currentMonth}`, JSON.stringify(boosting));
    } catch {}
  }
  if (!frame) return;
  if (frame.src === 'about:blank' || !frame.getAttribute('src')?.startsWith('powerups.html')) {
    frame.src = targetUrl;
    return;
  }
  try {
    frame.contentWindow?.postMessage(
      {
        type: 'MONOTARGET_SYNC',
        pharmacy: state.pharmacyCode,
        month: state.currentMonth,
        forceReload,
        targetSynced,
        boosting,
      },
      '*'
    );
  } catch {
    frame.src = targetUrl;
  }
}

function extractActualSalesFromExcel(raw, mapped, monthKey, dayNum) {
  const lower = {};
  if (raw && typeof raw === 'object') {
    for (const [k, v] of Object.entries(raw)) lower[k.trim().toLowerCase()] = v;
  }
  const pick = (names) => {
    for (const nm of names) {
      const val = lower[nm.toLowerCase()];
      if (val != null && val !== '') {
        const n = Number(val);
        if (Number.isFinite(n) && n >= 0) return Math.round(n * 100) / 100;
      }
    }
    return 0;
  };
  let ts = pick([
    'Actual TS', 'TS Actual', 'MTD TS', 'TS Sales', 'Total TS', 'Total TS Sales',
    'Actual Total Sales', 'Actual Sales', 'TS', 'Total Sales Actual', 'Net Sales',
  ]);
  // Smart fallback: derive cumulative TS MTD from Expected TS or (ts_pct% * ts_target) * (dayNum / monthDays)
  if (ts <= 0 && monthKey && dayNum > 0) {
    const [y, m] = String(monthKey).split('-').map(Number);
    const monthDays = (y && m) ? new Date(y, m, 0).getDate() : 30;
    const expTs = pick(['Expected TS', 'Expected Total Sales', 'expected_ts']);
    const tsTgt = pick(['TS Target', 'ts_target']) || Number(mapped?.ts_target || 0);
    const tsPct = Number(mapped?.ts_pct || 0);
    if (expTs > 0) {
      ts = Math.round((expTs * (dayNum / monthDays)) * 100) / 100;
    } else if (tsTgt > 0 && tsPct > 0) {
      ts = Math.round(((tsTgt * (tsPct / 100)) * (dayNum / monthDays)) * 100) / 100;
    }
  }
  return {
    ts,
    diamond: pick(['Actual Diamond', 'Diamond Actual', 'MTD Diamond', 'Diamond Sales']),
    gold: pick(['Actual Gold', 'Gold Actual', 'MTD Gold', 'Gold Sales']),
    silver: pick(['Actual Silver', 'Silver Actual', 'MTD Silver', 'Silver Sales']),
    ownbrand: pick(['Actual Own Brand', 'Own Brand Actual', 'MTD Own Brand', 'Actual OB', 'OB Actual']),
  };
}

function extractBoostingFromRecord(raw, mapped) {
  const num = (v) => {
    const n = Number(v);
    return Number.isFinite(n) ? Math.round(n * 100) / 100 : 0;
  };
  const pct = (v) => {
    const n = Number(v);
    if (!Number.isFinite(n)) return 0;
    return Math.round((Math.abs(n) <= 5 && n !== 0 ? n * 100 : n) * 100) / 100;
  };
  return {
    diamond: num(mapped?.boosting_diamond_pct) || pct(raw?.['Boosting Diamond%'] ?? raw?.['Boosting Diamond %']),
    gold: num(mapped?.boosting_gold_pct) || pct(raw?.['Boosting Gold%'] ?? raw?.['Boosting Gold %']),
    silver: num(mapped?.boosting_silver_pct) || pct(raw?.['Boosting Silver%'] ?? raw?.['Boosting Silver %']),
    ob_ach: num(mapped?.own_brand_ach_pct) || pct(raw?.['Own Brand%'] ?? raw?.['Own Brand Ach%']),
    ob_share: num(mapped?.own_brand_share) || pct(raw?.['Cash C-PL%'] ?? raw?.['Own Brand Share']),
    ob_target: num(mapped?.own_brand_target) || num(raw?.['Own Brand Target']),
    day: Number(mapped?.day_number || 0),
  };
}

async function syncTargetToPowerUps({ pharmacyCode, monthKey, rawExcel, mappedRecord, silent = false } = {}) {
  const pid = pharmacyCode || state.pharmacyCode;
  const month = monthKey || state.currentMonth;
  let raw = rawExcel || state.activeRawExcel;
  let mapped = mappedRecord || state.activeMappedRecord;
  if (!pid || !month) return;

  // Fallback to latest saved day in historyRows if none passed explicitly
  if ((!raw || !mapped) && state.historyRows?.length > 0) {
    const latest = [...state.historyRows].sort((a, b) => a.day_number - b.day_number).pop();
    if (latest) {
      mapped = mapped || latest;
      raw = raw || latest.raw_excel_data || {};
    }
  }

  const incoming = extractFixedTargetsFromExcel(raw, mapped);
  const dayNum = Math.max(1, Math.min(31, Number(mapped?.day_number || 0)));
  const actuals = extractActualSalesFromExcel(raw, mapped, month, dayNum);
  const boosting = extractBoostingFromRecord(raw, mapped);
  const hasActuals = actuals.ts > 0 || actuals.diamond > 0 || actuals.gold > 0 || actuals.silver > 0 || actuals.ownbrand > 0;
  try {
    localStorage.setItem(`powerups_boosting_${pid}_${month}`, JSON.stringify(boosting));
  } catch {}

  if (incoming.ts_target <= 0 && incoming.diamond_target <= 0 && incoming.gold_target <= 0 && incoming.silver_target <= 0 && !hasActuals) {
    if (!silent) showToast('No fixed targets or actual sales found in Excel to sync.');
    return;
  }

  setPowerUpsBadge('checking', 'Syncing PowerUps...');
  try {
    const apiBase = localStorage.getItem('api_base') || POWERUPS_API_BASE;
    const altId = pid.startsWith('P') ? pid.slice(1) : `P${pid}`;
    let res = await fetch(`${apiBase}/api/month?pharmacy=${encodeURIComponent(pid)}&month=${encodeURIComponent(month)}`);
    let data = res.ok ? await res.json() : {};
    if (!data?.target) {
      const fb = await fetch(`${apiBase}/api/month?pharmacy=${encodeURIComponent(altId)}&month=${encodeURIComponent(month)}`);
      if (fb.ok) {
        const fbData = await fb.json();
        if (fbData?.target) data = fbData;
        if (fbData?.achievements?.length > (data?.achievements?.length || 0)) {
          data.achievements = fbData.achievements;
        }
      }
    }

    const ex = data?.target || null;
    const diff = (a, b) => Math.abs(Number(a || 0) - Number(b || 0)) > 0.5;
    let targetChanged = false;
    let achChanged = false;

    const needsTargetSave =
      (incoming.ts_target > 0 || incoming.diamond_target > 0 || incoming.gold_target > 0 || incoming.silver_target > 0) &&
      (!ex ||
        (incoming.ts_target > 0 && diff(ex.ts_target, incoming.ts_target)) ||
        (incoming.diamond_target > 0 && diff(ex.diamond_target, incoming.diamond_target)) ||
        (incoming.gold_target > 0 && diff(ex.gold_target, incoming.gold_target)) ||
        (incoming.silver_target > 0 && diff(ex.silver_target, incoming.silver_target)) ||
        (incoming.ownbrand_target > 0 && diff(ex.ownbrand_target, incoming.ownbrand_target)));

    if (needsTargetSave) {
      const payload = {
        pharmacy_id: pid,
        month,
        ts_target: incoming.ts_target || Number(ex?.ts_target || 0),
        diamond_target: incoming.diamond_target || Number(ex?.diamond_target || 0),
        gold_target: incoming.gold_target || Number(ex?.gold_target || 0),
        silver_target: incoming.silver_target || Number(ex?.silver_target || 0),
        ownbrand_target: incoming.ownbrand_target || Number(ex?.ownbrand_target || 0),
        area: incoming.area || ex?.area || '',
        supervisor: incoming.supervisor || ex?.supervisor || '',
      };
      const saveRes = await fetch(`${apiBase}/api/month/save-target`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload),
      });
      if (saveRes.ok) targetChanged = true;
    }

    // Auto-sync cumulative sales achievements (TS, Diamond, Gold, Silver, Own Brand) up to latest Day
    if (hasActuals && dayNum > 0) {
      const dayDate = `${month}-${String(dayNum).padStart(2, '0')}`;
      const existingAchList = Array.isArray(data?.achievements) ? data.achievements : [];
      const sumField = (k) => existingAchList.reduce((acc, row) => acc + Number(row[k] || 0), 0);
      const curTotals = {
        ts: sumField('ts'),
        diamond: sumField('diamond'),
        gold: sumField('gold'),
        silver: sumField('silver'),
        ownbrand: sumField('ownbrand'),
      };

      const achDiffers =
        diff(curTotals.ts, actuals.ts) ||
        diff(curTotals.diamond, actuals.diamond) ||
        diff(curTotals.gold, actuals.gold) ||
        diff(curTotals.silver, actuals.silver) ||
        diff(curTotals.ownbrand, actuals.ownbrand);

      if (achDiffers) {
        // Compute delta vs prior days so PowerUps total matches MonoTarget cumulative MTD exactly
        const priorRows = existingAchList.filter((r) => (r.day_date || r.date) !== dayDate);
        const priorSum = (k) => priorRows.reduce((acc, r) => acc + Number(r[k] || 0), 0);
        const achPayload = {
          pharmacy_id: pid,
          month,
          day_date: dayDate,
          ts: Math.max(0, Math.round((actuals.ts - priorSum('ts')) * 100) / 100),
          diamond: Math.max(0, Math.round((actuals.diamond - priorSum('diamond')) * 100) / 100),
          gold: Math.max(0, Math.round((actuals.gold - priorSum('gold')) * 100) / 100),
          silver: Math.max(0, Math.round((actuals.silver - priorSum('silver')) * 100) / 100),
          ownbrand: Math.max(0, Math.round((actuals.ownbrand - priorSum('ownbrand')) * 100) / 100),
        };
        const achRes = await fetch(`${apiBase}/api/month/save-achievement`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(achPayload),
        });
        if (achRes.ok) achChanged = true;
      }
    }

    const labelParts = [];
    if (targetChanged) labelParts.push('Target');
    if (achChanged) labelParts.push(`Sales Day ${dayNum}`);
    if (labelParts.length > 0) {
      setPowerUpsBadge('ok', `Synced ${labelParts.join(' + ')} (${pid} • ${month})`);
      notifyPowerUpsFrame(true, true, boosting);
      showToast(`PowerUps synced: ${labelParts.join(' + ')} (${pid} • ${month}) ✅`);
    } else {
      setPowerUpsBadge('ok', `In Sync • Day ${dayNum || '-'} (${pid})`);
      notifyPowerUpsFrame(false, false, boosting);
      if (!silent) showToast(`PowerUps already up to date (${pid} • ${month}) ✓`);
    }
  } catch (err) {
    setPowerUpsBadge('warn', 'Offline');
    if (!silent) showToast(`PowerUps sync error: ${err.message}`);
  }
}

function switchTab(tabName) {
  state.activeTab = tabName;
  $$('.nav-tab').forEach((btn) => btn.classList.toggle('active', btn.dataset.tab === tabName));
  $$('.tab-panel').forEach((sec) => sec.classList.toggle('active', sec.id === `tab-${tabName}`));

  if (tabName === 'history') {
    loadHistoryMonth(state.currentMonth);
  } else if (tabName === 'export') {
    refreshExportSummary();
  } else if (tabName === 'powerups') {
    notifyPowerUpsFrame(false, false);
    if (state.activeRawExcel || state.activeMappedRecord) {
      syncTargetToPowerUps({ silent: true });
    }
  }
}

async function handleExcelFiles(files) {
  if (!files || !files.length) return;
  const file = files[0];
  try {
    const entries = await parseSalesExcelFile(file);
    const first = entries[0];
    const autoDate = $('#auto-detect-date-cb').checked;

    const manualMonthKey = `${$('#upload-year-select').value}-${$('#upload-month-select').value}`;
    const manualDay = Number($('#upload-day-select').value);

    const mapped = first.mappedRecord;
    const finalMonthKey = autoDate && mapped.month_key ? mapped.month_key : manualMonthKey;
    const finalDayNum = autoDate && mapped.day_number ? mapped.day_number : manualDay;

    // Sync date dropdowns to reflect what was applied
    if (autoDate) {
      const [y, m] = finalMonthKey.split('-');
      $('#upload-year-select').value = y;
      $('#upload-month-select').value = m;
      $('#upload-day-select').value = String(finalDayNum);
    }

    if (mapped.pharmacy_code && mapped.pharmacy_code !== state.pharmacyCode) {
      state.pharmacyCode = mapped.pharmacy_code;
      localStorage.setItem('mono_pharmacy_code', state.pharmacyCode);
      $('#active-pharmacy-code').textContent = state.pharmacyCode;
      showToast(`Switched branch to ${state.pharmacyCode} from Excel`);
    }

    state.currentMonth = finalMonthKey;
    $('#history-month-picker').value = state.currentMonth;
    $('#export-month-input').value = state.currentMonth;

    const toSave = entries.map((e, idx) => ({
      ...e.mappedRecord,
      pharmacy_code: state.pharmacyCode,
      month_key: finalMonthKey,
      day_number: idx === 0 ? finalDayNum : e.mappedRecord.day_number,
    }));

    const saveRes = await upsertRecords(state.pharmacyCode, state.currentMonth, toSave);

    state.activeRawExcel = first.rawSnapshot;
    state.activeMappedRecord = toSave[0];
    state.historyRows = saveRes.rows;

    $('#active-file-meta').classList.remove('hidden');
    $('#meta-filename').textContent = file.name;
    $('#meta-month').textContent = state.currentMonth;
    $('#meta-day').textContent = `Day ${finalDayNum}`;
    $('#meta-region').textContent = mapped.region || '-';

    renderAnalyticsView(state.activeRawExcel, state.activeMappedRecord);
    renderFullExcelExplorer(state.activeRawExcel);
    renderHistoryTable(state.historyRows);
    await refreshExportSummary();

    // Smart auto-sync fixed monthly targets to PowerUps (only creates/updates if missing or different)
    syncTargetToPowerUps({
      pharmacyCode: state.pharmacyCode,
      monthKey: finalMonthKey,
      rawExcel: first.rawSnapshot,
      mappedRecord: toSave[0],
      silent: true,
    });

    showToast(
      saveRes.synced
        ? `Imported & synced Day ${finalDayNum} (${state.currentMonth})`
        : `Imported & saved Day ${finalDayNum} (${state.currentMonth}) locally`
    );
  } catch (err) {
    showToast(`Import error: ${err.message}`);
  }
}

// Render Tab 1: KPI Cards + Color-Coded Achievement Circles
function renderAnalyticsView(raw, mapped) {
  if (!raw || !mapped) {
    $('#analytics-empty').classList.remove('hidden');
    $('#analytics-content').classList.add('hidden');
    return;
  }

  $('#analytics-empty').classList.add('hidden');
  $('#analytics-content').classList.remove('hidden');
  $('#analytics-day-pill').textContent = `Day ${mapped.day_number}`;
  $('#analytics-currency-pill').textContent = mapped.currency || 'SAR';

  // Populate Wide Context Banner for HD Image Export
  const mKey = mapped.month_key || state.currentMonth || '';
  const [yr, mo] = mKey.split('-');
  const monthNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const moLabel = mo ? `${monthNames[Number(mo) - 1] || mo} ${yr}` : mKey;
  $('#ctx-pharmacy-code').textContent = mapped.pharmacy_code || state.pharmacyCode;
  $('#ctx-report-date').textContent = `Day ${mapped.day_number} — ${moLabel}`;
  $('#ctx-month-year').textContent = mKey;
  $('#ctx-region').textContent = mapped.region || raw['Region'] || '-';

  const kpiCards = [
    {
      label: 'Expected TS%',
      value: formatPct(mapped.ts_pct),
      sub: `Target: ${formatNum(mapped.ts_target)} | Exp: ${formatNum(raw['Expected TS'])}`,
      pct: mapped.ts_pct,
      exported: true,
    },
    {
      label: 'MC% (Core Products)',
      value: formatPct(Number(raw['MC%'] ?? 0) * 100),
      sub: `Target: ${formatNum(raw['MC Target'])} | Exp: ${formatNum(raw['Expected MC'])}`,
      pct: Number(raw['MC%'] ?? 0) * 100,
      exported: false,
    },
    {
      label: 'Own Brand Ach%',
      value: formatPct(mapped.own_brand_ach_pct),
      sub: `Target: ${formatNum(mapped.own_brand_target)} | Exp: ${formatNum(raw['Expected Own Brand'])}`,
      pct: mapped.own_brand_ach_pct,
      exported: true,
    },
    {
      label: 'Casurance%',
      value: formatPct(mapped.casurance_pct),
      sub: `Target: ${formatNum(raw['Casurance Target'])} | Exp: ${formatNum(raw['Expected Casurance'])}`,
      pct: mapped.casurance_pct,
      exported: true,
    },
  ];

  $('#kpi-bento-grid').innerHTML = kpiCards
    .map((k) => {
      const st = getStatusColor(k.pct);
      return `
        <div class="kpi-card">
          <div class="kpi-top">
            <span class="kpi-label">${k.label} ${k.exported ? '<span class="export-tag-inline">EXPORT</span>' : ''}</span>
            <span class="kpi-badge ${st.badge}">${st.text}</span>
          </div>
          <div class="kpi-value mono-num">${k.value}</div>
          <div class="kpi-sub mono-num">${k.sub}</div>
        </div>
      `;
    })
    .join('');

  // Color-Coded Achievement & Profit Tier Circles
  const rings = [
    { name: 'TS%', val: mapped.ts_pct, sub: `Target ${formatNum(mapped.ts_target)}`, exported: true },
    { name: 'Casurance%', val: mapped.casurance_pct, sub: `Exp ${formatNum(raw['Expected Casurance'])}`, exported: true },
    { name: 'Nupco %', val: mapped.nupco_pct, sub: `Target ${formatNum(raw['Nupco Target'])}`, exported: true },
    { name: 'Own Brand Ach%', val: mapped.own_brand_ach_pct, sub: `Target ${formatNum(mapped.own_brand_target)}`, exported: true },
    { name: 'Own Brand Share', key: 'own_brand_share', val: mapped.own_brand_share, sub: `Cash C-PL ${formatNum(raw['Cash C-PL'])}`, exported: true },
    { name: 'Boosting Diamond %', val: mapped.boosting_diamond_pct, sub: `Actual ${formatNum(raw['Actual Diamond'])}`, exported: true },
    { name: 'Boosting Gold%', val: mapped.boosting_gold_pct, sub: `Actual ${formatNum(raw['Actual Gold'])}`, exported: true },
    { name: 'Boosting Silver%', val: mapped.boosting_silver_pct, sub: `Actual ${formatNum(raw['Actual Silver'])}`, exported: true },
    { name: 'MC%', val: Number(raw['MC%'] ?? 0) * 100, sub: `Exp ${formatNum(raw['Expected MC'])}`, exported: false },
    {
      name: 'Diamond%',
      val: raw['Diamond%'] != null ? Number(raw['Diamond%']) * 100 : mapped.boosting_diamond_pct,
      sub: `Target ${formatNum(raw['Diamond Target'])}`,
      exported: false,
    },
    {
      name: 'Gold%',
      val: raw['Gold%'] != null ? Number(raw['Gold%']) * 100 : mapped.boosting_gold_pct,
      sub: `Target ${formatNum(raw['Gold Target'])}`,
      exported: false,
    },
    {
      name: 'Silver%',
      val: raw['Silver%'] != null ? Number(raw['Silver%']) * 100 : mapped.boosting_silver_pct,
      sub: `Target ${formatNum(raw['Silver Target'])}`,
      exported: false,
    },
  ];

  const radius = 38;
  const circumference = 2 * Math.PI * radius;

  $('#achievement-rings-grid').innerHTML = rings
    .map((r) => {
      const clamped = Math.min(100, Math.max(0, r.val));
      const offset = circumference - (clamped / 100) * circumference;
      const st = getStatusColor(r.val, r.key || '');
      return `
        <div class="ring-card ${st.ringCls} ${r.exported ? 'is-exported' : ''}">
          ${r.exported ? '<span class="export-tag">EXPORT</span>' : ''}
          <div class="ring-svg-wrap">
            <svg viewBox="0 0 92 92" width="92" height="92">
              <circle cx="46" cy="46" r="${radius}" fill="none" stroke="rgba(11,34,25,0.08)" stroke-width="8" />
              <circle cx="46" cy="46" r="${radius}" fill="none" stroke="${st.stroke}" stroke-width="8"
                stroke-linecap="round" stroke-dasharray="${circumference}" stroke-dashoffset="${offset}"
                transform="rotate(-90 46 46)" />
            </svg>
            <span class="ring-center-val mono-num" style="color:${st.stroke}">${r.val.toFixed(1)}%</span>
          </div>
          <div class="ring-title">${r.name}</div>
          <div class="ring-sub mono-num">${r.sub}</div>
        </div>
      `;
    })
    .join('');

  const incentives = [
    { label: 'Actual Profit', val: formatNum(raw['Actual Profit'], 2) },
    { label: 'Expected Profit', val: formatNum(raw['Expected Profit'], 2) },
    { label: 'Daily Avg TS', val: formatNum(raw['Daily Avg TS'], 2) },
    { label: 'Pharmacy Leap', val: formatNum(raw['Pharmacy Leap'], 0) },
    { label: 'Deserved Incentive', val: formatNum(raw['Numo-Metric Deserved Pharmacist Incentive'], 2) },
    { label: 'Ceiling Incentive', val: formatNum(raw['Numo-Metric Ceiling Pharmacist Incentive'], 0) },
    { label: 'Over Target Incentive', val: formatNum(raw['Over Target Ach. Pharmacy Incentive'], 2) },
    { label: 'TS Pharmacist Incentive', val: formatNum(raw['TS Pharmacist Incentive'], 2) },
  ];

  $('#incentives-summary').innerHTML = incentives
    .map(
      (inc) => `
      <div class="incentive-item">
        <span class="inc-label">${inc.label}</span>
        <span class="inc-val mono-num">${inc.val}</span>
      </div>
    `
    )
    .join('');

  renderAnalyticsCharts(rings.slice(0, 9), raw);
}

function renderAnalyticsCharts(gauges, raw) {
  if (!window.Chart) return;
  if (state.charts.achievement) state.charts.achievement.destroy();
  if (state.charts.cashTier) state.charts.cashTier.destroy();

  const ctxBar = $('#achievement-bar-chart').getContext('2d');
  state.charts.achievement = new window.Chart(ctxBar, {
    type: 'bar',
    data: {
      labels: gauges.map((g) => g.name),
      datasets: [
        {
          label: 'Achievement %',
          data: gauges.map((g) => Number(g.val.toFixed(2))),
          backgroundColor: gauges.map((g) => getStatusColor(g.val, g.key || '').stroke),
          borderRadius: 8,
        },
      ],
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: { legend: { display: false } },
      scales: {
        y: { beginAtZero: true, suggestedMax: 130, ticks: { callback: (v) => `${v}%` } },
      },
    },
  });

  const ctxCash = $('#cash-tier-chart').getContext('2d');
  state.charts.cashTier = new window.Chart(ctxCash, {
    type: 'doughnut',
    data: {
      labels: ['Cash C-Diamond', 'Cash C-Gold', 'Cash C-Silver', 'Cash C-PL'],
      datasets: [
        {
          data: [
            Number(raw['Cash C-Diamond'] ?? 0),
            Number(raw['Cash C-Gold'] ?? 0),
            Number(raw['Cash C-Silver'] ?? 0),
            Number(raw['Cash C-PL'] ?? 0),
          ],
          backgroundColor: ['#6366F1', '#F59E0B', '#94A3B8', '#059669'],
          borderWidth: 2,
          borderColor: '#FFFFFF',
        },
      ],
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: { legend: { position: 'bottom' } },
    },
  });
}

// Render Tab 2: Full Excel Data Explorer (Highlight Exported Columns)
function renderFullExcelExplorer(raw) {
  const emptyEl = $('#excel-full-empty');
  const gridEl = $('#excel-full-grid');
  if (!raw) {
    emptyEl.classList.remove('hidden');
    gridEl.classList.add('hidden');
    return;
  }

  const entries = Object.entries(raw);
  $('#total-cols-count').textContent = entries.length;

  const query = $('#excel-col-search').value.trim().toLowerCase();
  const catFilter = $('#excel-category-filter').value;

  const filtered = entries.filter(([key]) => {
    const isExp = EXPORTED_EXCEL_COLUMN_NAMES.has(key);
    const cat = categorizeColumn(key);
    const matchesCat =
      catFilter === 'all' || (catFilter === 'exported' ? isExp : cat === catFilter);
    const matchesSearch = !query || key.toLowerCase().includes(query);
    return matchesCat && matchesSearch;
  });

  emptyEl.classList.add('hidden');
  gridEl.classList.remove('hidden');

  gridEl.innerHTML = filtered
    .map(([key, val]) => {
      const cat = categorizeColumn(key);
      const isExp = EXPORTED_EXCEL_COLUMN_NAMES.has(key);
      let displayVal = val ?? '-';
      if (typeof val === 'number') {
        displayVal = key.includes('%') ? `${(Math.abs(val) <= 5 ? val * 100 : val).toFixed(2)}%` : formatNum(val, 2);
      }
      return `
        <div class="col-tile ${isExp ? 'is-exported' : ''}">
          <div class="col-tile-head">
            <span class="col-tile-cat">${CATEGORY_LABELS[cat]}</span>
            ${isExp ? '<span class="export-tag-inline">EXPORT</span>' : ''}
          </div>
          <span class="col-tile-name">${key}</span>
          <span class="col-tile-val mono-num">${displayVal}</span>
        </div>
      `;
    })
    .join('');
}

// Tab 3: History
async function loadHistoryMonth(monthKey) {
  state.currentMonth = monthKey;
  $('#history-loading').classList.remove('hidden');
  $('#history-table-wrap').classList.add('hidden');
  $('#history-empty').classList.add('hidden');

  const res = await fetchMonthRecords(state.pharmacyCode, monthKey);
  state.historyRows = res.rows;
  $('#history-loading').classList.add('hidden');
  renderHistoryTable(state.historyRows);
}

function renderHistoryTable(rows) {
  const tbody = $('#history-tbody');
  const wrap = $('#history-table-wrap');
  const empty = $('#history-empty');
  const chartBox = $('#history-chart-box');

  if (!rows || rows.length === 0) {
    wrap.classList.add('hidden');
    chartBox.classList.add('hidden');
    empty.classList.remove('hidden');
    tbody.innerHTML = '';
    return;
  }

  empty.classList.add('hidden');
  wrap.classList.remove('hidden');
  chartBox.classList.remove('hidden');

  const sorted = [...rows].sort((a, b) => a.day_number - b.day_number);
  const pctCell = (val, key = '') => `<td class="${getStatusColor(Number(val ?? 0), key).cellCls}">${formatPct(val)}</td>`;

  tbody.innerHTML = sorted
    .map(
      (r) => `
      <tr data-day="${r.day_number}">
        <td><strong>${r.day_number}</strong></td>
        <td>${formatNum(r.ts_target)}</td>
        ${pctCell(r.ts_pct)}
        ${pctCell(r.casurance_pct)}
        ${pctCell(r.nupco_pct)}
        <td>${formatNum(r.own_brand_target)}</td>
        ${pctCell(r.own_brand_ach_pct)}
        ${pctCell(r.own_brand_share, 'own_brand_share')}
        ${pctCell(r.boosting_diamond_pct)}
        ${pctCell(r.boosting_gold_pct)}
        ${pctCell(r.boosting_silver_pct)}
        ${pctCell(r.monthly_growth)}
        <td>
          <div class="row-actions">
            <button type="button" class="mini-btn mini-show" data-show-day="${r.day_number}">Show</button>
            <button type="button" class="mini-btn mini-edit" data-edit-day="${r.day_number}">Edit</button>
            <button type="button" class="mini-btn mini-del" data-del-day="${r.day_number}">Delete</button>
          </div>
        </td>
      </tr>
    `
    )
    .join('');

  renderHistoryTrendChart(sorted);
}

function renderHistoryTrendChart(sorted) {
  if (!window.Chart) return;
  if (state.charts.historyTrend) state.charts.historyTrend.destroy();

  const ctx = $('#history-trend-chart').getContext('2d');
  state.charts.historyTrend = new window.Chart(ctx, {
    type: 'line',
    data: {
      labels: sorted.map((r) => `Day ${r.day_number}`),
      datasets: [
        {
          label: 'TS%',
          data: sorted.map((r) => r.ts_pct),
          borderColor: '#059669',
          backgroundColor: 'rgba(5,150,105,0.10)',
          tension: 0.3,
          fill: true,
        },
        {
          label: 'Own Brand Ach%',
          data: sorted.map((r) => r.own_brand_ach_pct),
          borderColor: '#0284C7',
          tension: 0.3,
        },
        {
          label: 'Casurance%',
          data: sorted.map((r) => r.casurance_pct),
          borderColor: '#D97706',
          tension: 0.3,
        },
      ],
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      scales: { y: { ticks: { callback: (v) => `${v}%` } } },
    },
  });
}

function showDayInAnalytics(record, { switchToAnalytics = true } = {}) {
  if (!record) return;
  const raw =
    record.raw_excel_data && Object.keys(record.raw_excel_data).length > 0
      ? record.raw_excel_data
      : {
          Location: record.pharmacy_code,
          Month: record.month_key,
          Days: record.day_number,
          Region: record.region || '-',
          Currency: record.currency || 'SAR',
          'TS Target': record.ts_target,
          'Expected TS%': record.ts_pct / 100,
          'Casurance%': record.casurance_pct / 100,
          'Nupco%': record.nupco_pct / 100,
          'Own Brand Target': record.own_brand_target,
          'Own Brand%': record.own_brand_ach_pct / 100,
          'Cash C-PL%': record.own_brand_share / 100,
          'Boosting Diamond%': record.boosting_diamond_pct / 100,
          'Boosting Gold%': record.boosting_gold_pct / 100,
          'Boosting Silver%': record.boosting_silver_pct / 100,
        };

  state.activeRawExcel = raw;
  state.activeMappedRecord = record;

  $('#active-file-meta').classList.remove('hidden');
  $('#meta-filename').textContent = record.source_filename || 'Saved History Record';
  $('#meta-month').textContent = record.month_key || state.currentMonth;
  $('#meta-day').textContent = `Day ${record.day_number}`;
  $('#meta-region').textContent = record.region || raw['Region'] || '-';

  renderAnalyticsView(state.activeRawExcel, state.activeMappedRecord);
  renderFullExcelExplorer(state.activeRawExcel);

  if (switchToAnalytics) {
    switchTab('analytics');
    showToast(`Showing Day ${record.day_number} (${record.month_key || state.currentMonth})`);
  }
}

function buildMetricInputs(containerSel, values = {}) {
  const container = $(containerSel);
  container.innerHTML = EDITABLE_METRICS.map(
    (m) => `
    <div class="field-group">
      <label>${m.label}</label>
      <input type="number" step="any" data-metric-key="${m.key}" value="${values[m.key] ?? 0}" class="mono-num" />
    </div>
  `
  ).join('');
}

function openEditDayModal(dayNum) {
  const rec = state.historyRows.find((r) => Number(r.day_number) === Number(dayNum));
  if (!rec) return;
  $('#edit-day-number').value = dayNum;
  $('#edit-day-badge').textContent = `#${dayNum}`;
  buildMetricInputs('#edit-fields-grid', rec);
  $('#edit-day-modal').classList.remove('hidden');
}

function openPastDaysModal() {
  const latest = state.activeMappedRecord || state.historyRows[state.historyRows.length - 1] || {};
  buildMetricInputs('#range-fields-grid', latest);
  $('#per-day-tbody').innerHTML = '';
  addPerDayRow(1, latest);
  $('#past-days-modal').classList.remove('hidden');
}

function addPerDayRow(dayNum = '', seed = {}) {
  const tr = document.createElement('tr');
  tr.innerHTML = `
    <td><input type="number" min="1" max="31" class="pd-day" value="${dayNum}" /></td>
    ${EDITABLE_METRICS.map(
      (m) => `<td><input type="number" step="any" data-pd-key="${m.key}" value="${seed[m.key] ?? 0}" /></td>`
    ).join('')}
    <td><button type="button" class="mini-btn mini-del pd-remove">✕</button></td>
  `;
  tr.querySelector('.pd-remove').addEventListener('click', () => tr.remove());
  $('#per-day-tbody').appendChild(tr);
}

// Selective Export UI & Day Scoping
function renderExportChecklist() {
  const box = $('#export-columns-checklist');
  box.innerHTML = EXPORT_COLUMNS_CATALOG.map(
    (col) => `
    <label class="check-item">
      <input type="checkbox" value="${col.key}" ${state.selectedExportCols.includes(col.key) ? 'checked' : ''} />
      <span>${col.label}</span>
    </label>
  `
  ).join('');

  box.querySelectorAll('input[type="checkbox"]').forEach((cb) => {
    cb.addEventListener('change', () => {
      state.selectedExportCols = Array.from(box.querySelectorAll('input:checked')).map((el) => el.value);
      updateExportCounts();
    });
  });
}

function getFilteredExportRows() {
  const rows = state.exportMonthRows || [];
  if (state.exportDayScope === 'all') return rows;
  if (state.exportDayScope === 'range') {
    const from = Number($('#export-from-day').value || 1);
    const to = Number($('#export-to-day').value || 31);
    return rows.filter((r) => r.day_number >= from && r.day_number <= to);
  }
  return rows.filter((r) => state.exportPickedDays.has(Number(r.day_number)));
}

function renderExportDayPills() {
  const container = $('#export-days-pills');
  const sorted = [...state.exportMonthRows].sort((a, b) => a.day_number - b.day_number);
  if (sorted.length === 0) {
    container.innerHTML = '<span class="hint-text">No days recorded in this month yet.</span>';
    return;
  }
  container.innerHTML = sorted
    .map(
      (r) => `
      <label class="day-pick-pill mono-num">
        <input type="checkbox" value="${r.day_number}" ${state.exportPickedDays.has(r.day_number) ? 'checked' : ''} />
        <span>Day ${r.day_number}</span>
      </label>
    `
    )
    .join('');

  container.querySelectorAll('input[type="checkbox"]').forEach((cb) => {
    cb.addEventListener('change', () => {
      const d = Number(cb.value);
      if (cb.checked) state.exportPickedDays.add(d);
      else state.exportPickedDays.delete(d);
      updateExportCounts();
    });
  });
}

function updateExportCounts() {
  const filtered = getFilteredExportRows();
  $('#export-days-count').textContent = state.exportMonthRows.length;
  $('#export-selected-days-count').textContent = filtered.length;
  $('#export-cols-count').textContent = state.selectedExportCols.length;
}

async function refreshExportSummary() {
  const monthKey = $('#export-month-input').value || state.currentMonth;
  const res = await fetchMonthRecords(state.pharmacyCode, monthKey);
  state.exportMonthRows = res.rows;
  state.exportPickedDays = new Set(res.rows.map((r) => Number(r.day_number)));
  renderExportDayPills();
  updateExportCounts();
}

function bindEvents() {
  $('#login-form').addEventListener('submit', handleLoginSubmit);
  $$('[data-quick-code]').forEach((btn) => {
    btn.addEventListener('click', () => {
      $('#pharmacy-code-input').value = btn.dataset.quickCode;
      $('#login-form').dispatchEvent(new Event('submit'));
    });
  });

  $('#logout-btn').addEventListener('click', () => {
    localStorage.removeItem('mono_pharmacy_code');
    state.pharmacyCode = '';
    showLoginOrApp();
  });

  $$('.nav-tab').forEach((btn) => btn.addEventListener('click', () => switchTab(btn.dataset.tab)));
  $('#goto-history-btn').addEventListener('click', () => switchTab('history'));
  $('#trigger-upload-btn').addEventListener('click', () => $('#excel-file-input').click());

  $('#supabase-status-pill').addEventListener('click', verifySupabase);

  const dz = $('#excel-dropzone');
  const fileInput = $('#excel-file-input');
  dz.addEventListener('click', () => fileInput.click());
  dz.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      fileInput.click();
    }
  });
  dz.addEventListener('dragover', (e) => {
    e.preventDefault();
    dz.classList.add('drag-over');
  });
  dz.addEventListener('dragleave', () => dz.classList.remove('drag-over'));
  dz.addEventListener('drop', (e) => {
    e.preventDefault();
    dz.classList.remove('drag-over');
    handleExcelFiles(e.dataTransfer.files);
  });
  fileInput.addEventListener('change', (e) => {
    handleExcelFiles(e.target.files);
    fileInput.value = '';
  });

  $('#excel-col-search').addEventListener('input', () => renderFullExcelExplorer(state.activeRawExcel));
  $('#excel-category-filter').addEventListener('change', () => renderFullExcelExplorer(state.activeRawExcel));

  $('#history-month-picker').addEventListener('change', (e) => {
    if (e.target.value) loadHistoryMonth(e.target.value);
  });

  $('#history-tbody').addEventListener('click', async (e) => {
    const showBtn = e.target.closest('[data-show-day]');
    if (showBtn) {
      const dayNum = Number(showBtn.dataset.showDay);
      const rec = state.historyRows.find((r) => Number(r.day_number) === dayNum);
      if (rec) showDayInAnalytics(rec, { switchToAnalytics: true });
      return;
    }
    const editBtn = e.target.closest('[data-edit-day]');
    if (editBtn) {
      openEditDayModal(editBtn.dataset.editDay);
      return;
    }
    const delBtn = e.target.closest('[data-del-day]');
    if (delBtn) {
      const dayNum = Number(delBtn.dataset.delDay);
      const ok = await askConfirm({
        title: `Delete Day ${dayNum}`,
        message: `Are you sure you want to delete Day ${dayNum} (${state.currentMonth})?`,
      });
      if (!ok) return;
      const res = await deleteDayRecord(state.pharmacyCode, state.currentMonth, dayNum);
      state.historyRows = res.remaining;
      renderHistoryTable(state.historyRows);
      showToast(`Deleted Day ${dayNum}`, async () => {
        if (res.removed) {
          const restored = await upsertRecords(state.pharmacyCode, state.currentMonth, [res.removed]);
          state.historyRows = restored.rows;
          renderHistoryTable(state.historyRows);
        }
      });
    }
  });

  $('#clear-month-btn').addEventListener('click', async () => {
    const ok = await askConfirm({
      title: `Clear Month ${state.currentMonth}`,
      message: `This will remove all recorded days in ${state.currentMonth} for branch ${state.pharmacyCode}.`,
      okLabel: 'Clear All Days',
    });
    if (!ok) return;
    const res = await clearMonthRecords(state.pharmacyCode, state.currentMonth);
    state.historyRows = [];
    renderHistoryTable([]);
    showToast(`Cleared ${state.currentMonth}`, async () => {
      if (res.previous?.length) {
        const restored = await upsertRecords(state.pharmacyCode, state.currentMonth, res.previous);
        state.historyRows = restored.rows;
        renderHistoryTable(state.historyRows);
      }
    });
  });

  $('#edit-day-form').addEventListener('submit', async (e) => {
    e.preventDefault();
    const btn = $('#save-edit-day-btn');
    btn.disabled = true;
    const dayNum = Number($('#edit-day-number').value);
    const existing = state.historyRows.find((r) => Number(r.day_number) === dayNum) || {};
    const updated = { ...existing, day_number: dayNum };

    $$('#edit-fields-grid [data-metric-key]').forEach((inp) => {
      updated[inp.dataset.metricKey] = Number(inp.value || 0);
    });

    const res = await upsertRecords(state.pharmacyCode, state.currentMonth, [updated]);
    state.historyRows = res.rows;
    renderHistoryTable(state.historyRows);
    $('#edit-day-modal').classList.add('hidden');
    btn.disabled = false;
    showToast(`Updated Day ${dayNum}`);
  });

  $('#open-range-modal-btn').addEventListener('click', openPastDaysModal);
  $$('[data-entry-mode]').forEach((tab) => {
    tab.addEventListener('click', () => {
      const mode = tab.dataset.entryMode;
      $$('[data-entry-mode]').forEach((t) => t.classList.toggle('active', t.dataset.entryMode === mode));
      $('#range-entry-form').classList.toggle('hidden', mode !== 'range');
      $('#per-day-entry-panel').classList.toggle('hidden', mode !== 'per-day');
    });
  });

  $('#add-day-row-btn').addEventListener('click', () => {
    const rows = $$('#per-day-tbody tr');
    addPerDayRow(Math.min(31, rows.length + 1));
  });

  $('#range-entry-form').addEventListener('submit', async (e) => {
    e.preventDefault();
    const from = Math.max(1, Math.min(31, Number($('#range-from-day').value)));
    const to = Math.max(1, Math.min(31, Number($('#range-to-day').value)));
    if (from > to) {
      showToast('"From Day" must be less than or equal to "To Day"');
      return;
    }

    const btn = $('#save-range-btn');
    btn.disabled = true;
    const template = {};
    $$('#range-fields-grid [data-metric-key]').forEach((inp) => {
      template[inp.dataset.metricKey] = Number(inp.value || 0);
    });

    const batch = [];
    for (let d = from; d <= to; d++) batch.push({ ...template, day_number: d });

    const res = await upsertRecords(state.pharmacyCode, state.currentMonth, batch);
    state.historyRows = res.rows;
    renderHistoryTable(state.historyRows);
    $('#past-days-modal').classList.add('hidden');
    btn.disabled = false;
    showToast(`Saved Day ${from} through Day ${to}`);
  });

  $('#save-per-day-btn').addEventListener('click', async () => {
    const trs = $$('#per-day-tbody tr');
    const batch = [];
    for (const tr of trs) {
      const dayVal = Number(tr.querySelector('.pd-day').value);
      if (!dayVal || dayVal < 1 || dayVal > 31) continue;
      const item = { day_number: dayVal };
      tr.querySelectorAll('[data-pd-key]').forEach((inp) => {
        item[inp.dataset.pdKey] = Number(inp.value || 0);
      });
      batch.push(item);
    }
    if (batch.length === 0) {
      showToast('Please enter at least one valid day (1–31)');
      return;
    }
    const btn = $('#save-per-day-btn');
    btn.disabled = true;
    const res = await upsertRecords(state.pharmacyCode, state.currentMonth, batch);
    state.historyRows = res.rows;
    renderHistoryTable(state.historyRows);
    $('#past-days-modal').classList.add('hidden');
    btn.disabled = false;
    showToast(`Saved ${batch.length} day(s)`);
  });

  $$('.modal-close-btn').forEach((btn) => {
    btn.addEventListener('click', () => btn.closest('.modal-backdrop').classList.add('hidden'));
  });

  // Shared Helper: Build Exact A4 Landscape Canvas (1160x820 @ scale 3 => 3480x2460, zero bottom gap)
  async function buildA4RingsCanvas() {
    const panel = $('#rings-export-panel');
    if (!window.html2canvas || !panel) {
      throw new Error('Image export library is still loading, please try again.');
    }

    const stage = document.createElement('div');
    stage.style.cssText = [
      'position:fixed',
      'left:-9999px',
      'top:0',
      'width:1160px',
      'height:820px',
      'padding:22px 26px',
      'background:#FFFFFF',
      'box-sizing:border-box',
      'display:flex',
      'flex-direction:column',
      'font-family:"Plus Jakarta Sans",system-ui,sans-serif',
      'z-index:-1',
    ].join(';');

    const clone = panel.cloneNode(true);
    clone.style.cssText = 'border:1.5px solid rgba(5,150,105,0.22);border-radius:18px;padding:20px 22px;box-shadow:none;height:100%;display:flex;flex-direction:column;gap:14px;background:#FFFFFF;';
    clone.querySelectorAll('[data-html2canvas-ignore="true"]').forEach((el) => el.remove());

    const headerInClone = clone.querySelector('.panel-header');
    if (headerInClone) headerInClone.style.marginBottom = '0';
    const bannerInClone = clone.querySelector('#rings-context-banner');
    if (bannerInClone) {
      bannerInClone.style.marginBottom = '0';
      bannerInClone.style.padding = '14px 18px';
    }

    const gridInClone = clone.querySelector('#achievement-rings-grid');
    if (gridInClone) {
      gridInClone.style.cssText = 'display:grid;grid-template-columns:repeat(4,1fr);grid-template-rows:repeat(3,1fr);gap:14px;flex:1;';
    }
    clone.querySelectorAll('.ring-card').forEach((card) => {
      card.style.cssText += ';justify-content:center;padding:12px 10px;';
    });

    stage.appendChild(clone);
    document.body.appendChild(stage);

    try {
      return await window.html2canvas(stage, {
        scale: 3,
        width: 1160,
        height: 820,
        backgroundColor: '#FFFFFF',
        useCORS: true,
        logging: false,
      });
    } finally {
      stage.remove();
    }
  }

  // Export Achievement & Profit Tier Rings as A4 Landscape PNG
  $('#export-rings-png-btn').addEventListener('click', async () => {
    const btn = $('#export-rings-png-btn');
    btn.disabled = true;
    try {
      const canvas = await buildA4RingsCanvas();
      const rec = state.activeMappedRecord;
      const mKey = rec?.month_key || state.currentMonth;
      const dayNum = rec?.day_number || 'report';
      const link = document.createElement('a');
      link.download = `MonoTarget_A4_${state.pharmacyCode}_${mKey}_Day${dayNum}.png`;
      link.href = canvas.toDataURL('image/png', 1.0);
      document.body.appendChild(link);
      link.click();
      link.remove();
      showToast('Exported A4 Landscape HD image (.png)');
    } catch (err) {
      showToast(`Image export failed: ${err.message}`);
    } finally {
      btn.disabled = false;
    }
  });

  // Print the exact A4 Landscape Rings Sheet
  $('#print-rings-a4-btn').addEventListener('click', async () => {
    const btn = $('#print-rings-a4-btn');
    btn.disabled = true;
    try {
      const canvas = await buildA4RingsCanvas();
      const dataUrl = canvas.toDataURL('image/png', 1.0);

      const printFrame = document.createElement('iframe');
      printFrame.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0;';
      document.body.appendChild(printFrame);

      const doc = printFrame.contentWindow.document;
      doc.open();
      doc.write(`<!DOCTYPE html><html><head><title>MonoTarget A4 Print</title>
        <style>
          @page { size: A4 landscape; margin: 0; }
          html, body { margin: 0; padding: 0; width: 100%; height: 100%; background: #fff; display: flex; align-items: center; justify-content: center; }
          img { width: 100%; height: 100%; object-fit: contain; display: block; }
        </style></head><body>
        <img src="${dataUrl}" />
        </body></html>`);
      doc.close();

      printFrame.contentWindow.focus();
      setTimeout(() => {
        printFrame.contentWindow.print();
        setTimeout(() => printFrame.remove(), 1500);
      }, 250);
    } catch (err) {
      showToast(`Print failed: ${err.message}`);
    } finally {
      btn.disabled = false;
    }
  });

  // Export Day Scope Controls
  $$('[data-day-scope]').forEach((btn) => {
    btn.addEventListener('click', () => {
      state.exportDayScope = btn.dataset.dayScope;
      $$('[data-day-scope]').forEach((b) => b.classList.toggle('active', b.dataset.dayScope === state.exportDayScope));
      $('#export-scope-all').classList.toggle('hidden', state.exportDayScope !== 'all');
      $('#export-scope-range').classList.toggle('hidden', state.exportDayScope !== 'range');
      $('#export-scope-pick').classList.toggle('hidden', state.exportDayScope !== 'pick');
      updateExportCounts();
    });
  });

  $('#export-from-day').addEventListener('input', updateExportCounts);
  $('#export-to-day').addEventListener('input', updateExportCounts);
  $('#export-month-input').addEventListener('change', refreshExportSummary);

  $('#preset-photo-cols-btn').addEventListener('click', () => {
    state.selectedExportCols = EXPORT_COLUMNS_CATALOG.filter((c) => c.defaultSelected).map((c) => c.key);
    renderExportChecklist();
    updateExportCounts();
  });
  $('#select-all-export-cols-btn').addEventListener('click', () => {
    state.selectedExportCols = EXPORT_COLUMNS_CATALOG.map((c) => c.key);
    renderExportChecklist();
    updateExportCounts();
  });

  $('#download-xlsx-btn').addEventListener('click', async () => {
    const monthKey = $('#export-month-input').value || state.currentMonth;
    const filteredRows = getFilteredExportRows();
    if (!filteredRows.length) {
      showToast('No matching days selected for export');
      return;
    }
    try {
      await exportSelectedColumnsToXlsx({
        pharmacyCode: state.pharmacyCode,
        monthKey,
        records: filteredRows,
        selectedKeys: state.selectedExportCols,
      });
      showToast(`Exported ${filteredRows.length} day(s) & ${state.selectedExportCols.length} column(s)`);
    } catch (err) {
      showToast(err.message);
    }
  });

  $('#sync-powerups-now-btn')?.addEventListener('click', () => {
    syncTargetToPowerUps({ silent: false });
  });

  $('#powerups-back-btn')?.addEventListener('click', () => {
    switchTab('analytics');
  });
}

async function initAuthenticatedApp() {
  initUploadDateControls();
  $('#history-month-picker').value = state.currentMonth;
  $('#export-month-input').value = state.currentMonth;
  renderExportChecklist();
  await verifySupabase();
  await loadHistoryMonth(state.currentMonth);
  await refreshExportSummary();

  // Auto-load latest saved day into Analytics if no Excel was uploaded yet in this session
  if (!state.activeMappedRecord && state.historyRows.length > 0) {
    const sorted = [...state.historyRows].sort((a, b) => a.day_number - b.day_number);
    const withRaw = [...sorted].reverse().find((r) => r.raw_excel_data && Object.keys(r.raw_excel_data).length > 0);
    showDayInAnalytics(withRaw || sorted[sorted.length - 1], { switchToAnalytics: false });
  }
}

document.addEventListener('DOMContentLoaded', () => {
  runPreloader();
  bindEvents();
  showLoginOrApp();
});
