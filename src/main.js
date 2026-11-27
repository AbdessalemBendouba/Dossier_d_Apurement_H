/**
 * Main vanilla JS application controller for Dossiers d'Apurement.
 * Zero external runtime framework dependencies; uses local global XLSX & JSZip.
 */
import {
  CATEGORIES_CREANCE,
  CLIENT_FIELDS,
  clientDone,
  clientTotal,
  escapeHtml,
  money,
  norm,
  pad2,
  sanitizeFileName,
  toIsoDate,
} from './core/format.js';
import {
  autoMapColumns,
  autoPickSheet,
  EXCEL_SCHEMAS,
  extractSheetRows,
  importContratsRows,
  importCreancesRows,
} from './core/excel.js';
import {
  arrayBufferToBase64,
  buildSampleDocxTemplate,
  DATA_FIELDS,
  extractPlaceholdersFromZip,
  fillDocxTemplate,
  generatePopulatedDocxBlob,
  suggestFieldForPlaceholder,
} from './core/docxEngine.js';
import { renderDocxPreviewHtml } from './core/docxPreview.js';
import {
  createDefaultDocTypes,
  createDocumentType,
  DEFAULT_SETTINGS,
  normalizeClientRecord,
  serializeBackup,
  serializeToolConfig,
  validateBackup,
  validateToolConfig,
} from './core/configStore.js';
import {
  evaluateGenerationReadiness,
  validateClientField,
  validateInvoiceEntry,
  validateSettings,
} from './core/validation.js';
import { buildReportData } from './core/reporting.js';
import { idbGet, idbSet, readLegacyLocalStorage } from './core/storage.js';
import { createDemoDataset } from './core/demoData.js';

const $ = (id) => document.getElementById(id);
const SETTINGS_KEYS = Object.keys(DEFAULT_SETTINGS());

const state = {
  tab: 'd',
  clients: new Map(),
  curClientCode: null,
  wbC: null,
  wbK: null,
  sort: null,
  limit: 400,
  docTypes: createDefaultDocTypes(),
  settings: DEFAULT_SETTINGS(),
  pendingBackup: null,
  modCount: 0,
  lastBackupMod: 0,
  lastBackupTime: 0,
  drawerDebounce: null,
};

function getXlsx() {
  return window.XLSX;
}

function getJSZip() {
  return window.JSZip;
}

function toast(msg, isError = false) {
  const host = $('tst');
  const el = document.createElement('div');
  el.className = `toast${isError ? ' err' : ''}`;
  el.textContent = msg;
  host.appendChild(el);
  setTimeout(() => el.remove(), isError ? 6000 : 3500);
}

/**
 * Cross-browser safe Blob download (Chrome, Firefox, Safari, Edge).
 */
function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.rel = 'noopener';
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    a.remove();
    URL.revokeObjectURL(url);
  }, 4000);
}

function downloadJson(data, filename) {
  const blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json;charset=utf-8' });
  downloadBlob(blob, filename);
}

/* ==================== PERSISTENCE ==================== */

function readSettingsFromDom() {
  const out = {};
  for (const key of SETTINGS_KEYS) {
    const el = $(key);
    out[key] = el ? el.value : state.settings[key] || '';
  }
  state.settings = out;
  return out;
}

function writeSettingsToDom(settings) {
  const merged = { ...DEFAULT_SETTINGS(), ...(settings || {}) };
  state.settings = merged;
  for (const key of SETTINGS_KEYS) {
    const el = $(key);
    if (el) el.value = merged[key] ?? '';
  }
}

async function persistAll({ bumpDirty = true } = {}) {
  readSettingsFromDom();
  if (bumpDirty) {
    state.modCount += 1;
  }
  const payload = {
    settings: state.settings,
    docTypes: state.docTypes,
    clients: [...state.clients.values()],
    modCount: state.modCount,
    lastBackupMod: state.lastBackupMod,
    lastBackupTime: state.lastBackupTime,
  };
  const res = await idbSet('workspace_v2', payload);
  if (!res.ok) {
    toast(`Attention stockage : ${res.error}`, true);
  }
  updateBackupStatusUi();
}

async function loadWorkspace() {
  const saved = await idbGet('workspace_v2');
  if (saved && typeof saved === 'object') {
    writeSettingsToDom(saved.settings);
    if (Array.isArray(saved.docTypes) && saved.docTypes.length) {
      state.docTypes = saved.docTypes.map((d) => createDocumentType(d));
    }
    if (Array.isArray(saved.clients)) {
      state.clients = new Map(saved.clients.map((c) => {
        const normC = normalizeClientRecord(c);
        return [normC.code, normC];
      }));
    }
    state.modCount = Number(saved.modCount) || 0;
    state.lastBackupMod = Number(saved.lastBackupMod) || 0;
    state.lastBackupTime = Number(saved.lastBackupTime) || 0;
    return;
  }

  // Migrate legacy v1 localStorage if present
  const legacy = readLegacyLocalStorage();
  if (legacy.settings) {
    writeSettingsToDom(legacy.settings);
  } else {
    writeSettingsToDom(DEFAULT_SETTINGS());
  }
  if (Array.isArray(legacy.clients) && legacy.clients.length) {
    state.clients = new Map(
      legacy.clients.map((c) => {
        const normC = normalizeClientRecord(c);
        return [normC.code, normC];
      })
    );
  }
}

/* ==================== TABS & HEADER ==================== */

function setTab(t) {
  state.tab = t;
  document.querySelectorAll('main > section').forEach((sec) => {
    sec.style.display = sec.dataset.t === t ? '' : 'none';
  });
  document.querySelectorAll('.tabs button').forEach((btn) => {
    btn.classList.toggle('on', btn.dataset.tab === t);
  });
  if (t !== 'c') closeDrawer();
  updateStatusBars();
  if (t === 'g') renderGenerationSection();
  if (t === 'm') renderDocTypesList();
  if (t === 'r') renderReport();
}

function updateBackupStatusUi() {
  const hasClients = state.clients.size > 0 || state.docTypes.some((d) => d.templateBase64);
  const dirty = hasClients && state.modCount > state.lastBackupMod;
  $('bkd').textContent = dirty ? ' ●' : '';

  const fmtDate = (ts) =>
    new Date(ts).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' });

  if (!hasClients) {
    $('bkI').textContent = 'Aucune donnée ni modèle chargé pour le moment.';
  } else if (!state.lastBackupTime) {
    $('bkI').innerHTML = '<span class="status-wr">Aucune sauvegarde complète exportée.</span>';
  } else if (dirty) {
    $('bkI').innerHTML = `<span class="status-wr">Modifications non sauvegardées depuis le ${escapeHtml(
      fmtDate(state.lastBackupTime)
    )}.</span>`;
  } else {
    $('bkI').innerHTML = `<span class="status-ok">Sauvegarde à jour (${escapeHtml(
      fmtDate(state.lastBackupTime)
    )}).</span>`;
  }
}

function updateStatusBars() {
  updateBackupStatusUi();
  const all = [...state.clients.values()];
  const selected = all.filter((c) => c.sel);
  const activeModels = state.docTypes.filter((d) => d.enabled && d.templateBase64).length;

  $('nbc').textContent = all.length ? `(${all.length})` : '';
  $('nbm').textContent = state.docTypes.length ? `(${activeModels}/${state.docTypes.length})` : '';
  $('nbg').textContent = selected.length ? `(${selected.length})` : '';

  $('sbn').textContent = `${selected.length} client${selected.length > 1 ? 's' : ''} sélectionné${
    selected.length > 1 ? 's' : ''
  }`;
  const previewOpen = $('pvb').style.display === 'flex';
  $('sb').style.display =
    !previewOpen && selected.length && (state.tab === 'c' || state.tab === 'g') ? 'flex' : 'none';
  $('emp').style.display = all.length ? 'none' : 'flex';
}

/* ==================== EXCEL IMPORT (STRICT SCHEMA COMPATIBILITY) ==================== */

function renderColumnMapping(schemaKey, mapId, btnId) {
  const sheetId = schemaKey === 'wbC' ? 'sc' : 'sk';
  const sheetName = $(sheetId).value;
  const rows = extractSheetRows(state[schemaKey], sheetName, getXlsx());
  const headers = (rows[0] || []).map((h) => String(h == null ? '' : h));
  const autoMap = autoMapColumns(headers, schemaKey);
  const schema = EXCEL_SCHEMAS[schemaKey];

  $(mapId).innerHTML = schema
    .map(([fieldKey, label]) => {
      const selectedIdx = autoMap[fieldKey];
      const optionsHtml = headers
        .map(
          (h, idx) =>
            `<option value="${idx}"${idx === selectedIdx ? ' selected' : ''}>${escapeHtml(
              h || `Colonne ${idx + 1}`
            )}</option>`
        )
        .join('');
      return `<label class="field"><span>${escapeHtml(label)}</span><select data-k="${escapeHtml(
        fieldKey
      )}"><option value="-1">—</option>${optionsHtml}</select></label>`;
    })
    .join('');

  $(btnId).disabled = false;
  const details = $(mapId).closest('details');
  if (details) {
    const requiredMissing = [...$(mapId).querySelectorAll('select')].some(
      (sel) => ['code', 'mt', 'key'].includes(sel.dataset.k) && sel.value === '-1'
    );
    details.open = requiredMissing;
  }
}

function getColumnMapping(mapId) {
  const entries = [...$(mapId).querySelectorAll('select')].map((sel) => [
    sel.dataset.k,
    Number(sel.value),
  ]);
  return Object.fromEntries(entries);
}

function handleExcelFile(file, sheetSelId, schemaKey, mapId, btnId) {
  const xlsx = getXlsx();
  if (!xlsx) {
    toast('Bibliothèque Excel non disponible.', true);
    return;
  }
  const reader = new FileReader();
  reader.onload = (ev) => {
    try {
      const wb = xlsx.read(ev.target.result, {
        type: 'array',
        cellDates: true,
        cellNF: false,
        cellText: false,
      });
      state[schemaKey] = wb;
      const names = wb.SheetNames || [];
      if (!names.length) {
        toast('Aucun onglet trouvé dans ce classeur.', true);
        return;
      }
      const best = autoPickSheet(wb, xlsx);
      $(sheetSelId).innerHTML = names
        .map((n) => `<option value="${escapeHtml(n)}"${n === best ? ' selected' : ''}>${escapeHtml(n)}</option>`)
        .join('');

      renderColumnMapping(schemaKey, mapId, btnId);
      const map = getColumnMapping(mapId);

      if (schemaKey === 'wbC') {
        if (map.code >= 0 && map.mt >= 0) {
          $('bc').click();
        } else {
          toast('Colonnes obligatoires non détectées automatiquement. Vérifiez la correspondance.', true);
        }
      } else if (schemaKey === 'wbK') {
        if (map.key >= 0 && state.clients.size > 0) {
          $('bk').click();
        } else if (map.key < 0) {
          toast('Colonne clé non détectée. Vérifiez la correspondance.', true);
        }
      }
    } catch (err) {
      toast(`Fichier illisible : ${err.message}`, true);
    }
  };
  reader.onerror = () => toast('Impossible de lire le fichier sélectionné.', true);
  reader.readAsArrayBuffer(file);
}

function bindExcelDropzone(zoneId, inputId, sheetSelId, schemaKey, mapId, btnId) {
  const zone = $(zoneId);
  const input = $(inputId);

  input.addEventListener('change', (e) => {
    const file = e.target.files?.[0];
    if (file) handleExcelFile(file, sheetSelId, schemaKey, mapId, btnId);
    try {
      e.target.value = '';
    } catch (_) {}
  });

  $(sheetSelId).addEventListener('change', () => {
    if (state[schemaKey]) renderColumnMapping(schemaKey, mapId, btnId);
  });

  zone.addEventListener('dragover', (e) => {
    e.preventDefault();
    zone.classList.add('dz');
  });
  zone.addEventListener('dragleave', () => zone.classList.remove('dz'));
  zone.addEventListener('drop', (e) => {
    e.preventDefault();
    zone.classList.remove('dz');
    const file = e.dataTransfer?.files?.[0];
    if (file) handleExcelFile(file, sheetSelId, schemaKey, mapId, btnId);
  });
}

$('bc').addEventListener('click', () => {
  if (!state.wbC) return;
  const mapping = getColumnMapping('mc');
  const rows = extractSheetRows(state.wbC, $('sc').value, getXlsx()).slice(1);
  const res = importCreancesRows(rows, mapping, state.clients);
  if (!res.ok) {
    $('stc').innerHTML = `<span class="status-err">${escapeHtml(res.error)}</span>`;
    toast(res.error, true);
    return;
  }

  state.clients = res.clients;
  const st = res.stats;
  const notes = [];
  if (st.skippedEmptyCode) notes.push(`${st.skippedEmptyCode} ligne(s) sans code ignorée(s)`);
  if (st.invalidAmounts.length) notes.push(`${st.invalidAmounts.length} montant(s) invalide(s) mis à 0`);
  if (st.invalidDates.length) notes.push(`${st.invalidDates.length} date(s) à vérifier`);

  $('stc').innerHTML =
    `<span class="status-ok">${st.invoices} facture(s) chargées pour ${st.clients} client(s).</span>` +
    (notes.length ? ` <span class="status-wr">(${escapeHtml(notes.join(' · '))})</span>` : '');

  persistAll();
  renderClientsTable();
  toast(`${st.clients} client(s) · ${st.invoices} facture(s)`);
  setTab('c');
});

$('bk').addEventListener('click', () => {
  if (!state.wbK) return;
  const mapping = getColumnMapping('mk');
  const rows = extractSheetRows(state.wbK, $('sk').value, getXlsx()).slice(1);
  const res = importContratsRows(rows, mapping, state.clients);
  if (!res.ok) {
    $('stk').innerHTML = `<span class="status-err">${escapeHtml(res.error)}</span>`;
    toast(res.error, true);
    return;
  }

  const st = res.stats;
  const notes = [];
  if (st.ambiguousCount) notes.push(`${st.ambiguousCount} correspondance(s) de nom ambiguë(s)`);
  if (st.unmatchedCount) notes.push(`${st.unmatchedCount} ligne(s) non rapprochée(s)`);

  $('stk').innerHTML =
    `<span class="status-ok">${st.updatedClients} client(s) renseigné(s) sur ${st.totalClients}.</span>` +
    (notes.length ? ` <span class="status-wr">(${escapeHtml(notes.join(' · '))})</span>` : '');

  persistAll();
  renderClientsTable();
  toast(`${st.updatedClients} client(s) mis à jour`);
});

/* ==================== CLIENTS TABLE & DRAWER ==================== */

const SORT_ACCESSORS = {
  sel: (o) => (o.sel ? 1 : 0),
  code: (o) => o.code,
  nom: (o) => o.nom,
  nf: (o) => o.fa.length,
  mt: (o) => clientTotal(o),
  adr: (o) => o.adr || '',
  elec: (o) => o.elec || '',
  gaz: (o) => o.gaz || '',
  st: (o) => (o.app ? 3 : o.dep ? 2 : o.gen ? 1 : 0),
};

function getFilteredClients() {
  const q = norm($('q').value);
  const fl = $('fl').value;
  const mm = Math.max(0, Number($('mm').value) || 0);

  const list = [...state.clients.values()].filter((o) => {
    if (clientTotal(o) < mm) return false;
    if (q && !norm(`${o.nom} ${o.code} ${o.ref} ${o.adr}`).includes(q)) return false;
    if (fl === 'inc' && clientDone(o)) return false;
    if (fl === 'cpl' && !clientDone(o)) return false;
    if (fl === 'sel' && !o.sel) return false;
    return true;
  });

  if (!state.sort) return list;
  const acc = SORT_ACCESSORS[state.sort.k];
  const dir = state.sort.d;
  return list.sort((x, y) => {
    const a = acc(x);
    const b = acc(y);
    if (a === '' && b !== '') return 1;
    if (b === '' && a !== '') return -1;
    if (typeof a === 'number' && typeof b === 'number') return dir * (a - b);
    return dir * String(a).localeCompare(String(b), 'fr', { numeric: true, sensitivity: 'base' });
  });
}

function formatStatusCell(o) {
  if (o.app) return '<span class="st-text st-app">• Apuré</span>';
  if (o.dep) return '<span class="st-text st-dep">• Déposé</span>';
  if (o.gen) return '<span class="st-text st-gen">• Généré</span>';
  return '<span class="st-text st-none">—</span>';
}

function renderClientsTable() {
  const all = [...state.clients.values()];
  const viewList = getFilteredClients();
  const totalAmount = all.reduce((s, o) => s + clientTotal(o), 0);
  const totalInvoices = all.reduce((s, o) => s + o.fa.length, 0);

  $('kpi').innerHTML = `
    <div class="kpi-cell"><div class="kpi-label">Clients</div><div class="kpi-value">${all.length}</div></div>
    <div class="kpi-cell"><div class="kpi-label">Factures</div><div class="kpi-value">${totalInvoices}</div></div>
    <div class="kpi-cell"><div class="kpi-label">Créance totale (DA)</div><div class="kpi-value">${escapeHtml(money(totalAmount))}</div></div>
    <div class="kpi-cell"><div class="kpi-label">Sélectionnés</div><div class="kpi-value">${all.filter((o) => o.sel).length}</div></div>
    <div class="kpi-cell"><div class="kpi-label">Fiches complètes</div><div class="kpi-value">${all.filter(clientDone).length}</div></div>
  `;

  document.querySelectorAll('th[data-s]').forEach((th) => {
    th.classList.toggle('asc', Boolean(state.sort && state.sort.k === th.dataset.s && state.sort.d > 0));
    th.classList.toggle('desc', Boolean(state.sort && state.sort.k === th.dataset.s && state.sort.d < 0));
  });

  $('tb').innerHTML = viewList
    .slice(0, state.limit)
    .map((o) => {
      const total = clientTotal(o);
      const isCur = o.code === state.curClientCode;
      return `<tr data-c="${escapeHtml(o.code)}" class="${isCur ? 'sel' : ''}">
        <td><input type="checkbox" aria-label="Sélectionner ${escapeHtml(o.nom || o.code)}" ${o.sel ? 'checked' : ''}></td>
        <td>${escapeHtml(o.code)}</td>
        <td title="${escapeHtml(o.nom)}">${escapeHtml(o.nom)}</td>
        <td class="num">${o.fa.length}</td>
        <td class="num">${escapeHtml(money(total))}</td>
        <td class="${o.adr ? '' : 'status-wr'}" title="${escapeHtml(o.adr)}">${escapeHtml(o.adr || 'À saisir')}</td>
        <td>${escapeHtml(o.elec || '')}</td>
        <td>${escapeHtml(o.gaz || '')}</td>
        <td>${formatStatusCell(o)}</td>
      </tr>`;
    })
    .join('');

  if (viewList.length > state.limit) {
    $('lim').innerHTML = `Affichage des ${state.limit} premiers clients sur ${viewList.length}. <button type="button" class="btn btn-secondary btn-sm" id="moreRowsBtn">Afficher 200 de plus</button>`;
    $('moreRowsBtn')?.addEventListener('click', () => {
      state.limit += 200;
      renderClientsTable();
    });
  } else {
    $('lim').textContent = `${viewList.length} client(s) affiché(s).`;
  }

  updateStatusBars();
  if (state.tab === 'g') renderGenerationSection();
  if (state.tab === 'r') renderReport();
}

$('tb').addEventListener('click', (e) => {
  const tr = e.target.closest('tr');
  if (!tr) return;
  const code = tr.dataset.c;
  const client = state.clients.get(code);
  if (!client) return;

  if (e.target.type === 'checkbox') {
    client.sel = e.target.checked;
    persistAll();
    renderClientsTable();
    return;
  }

  state.curClientCode = code;
  openDrawer(client);
  renderClientsTable();
});

function closeDrawer() {
  $('dr').classList.remove('open');
  $('dr').setAttribute('aria-hidden', 'true');
}

function openDrawer(client) {
  if (!client) return;
  $('edt').textContent = `${client.nom || 'Client'} — ${client.code}`;
  $('dr').classList.add('open');
  $('dr').setAttribute('aria-hidden', 'false');

  const groupTitles = {
    nom: 'Identité',
    elec: 'Compteurs',
    brtE: 'Pièces à déposer',
    aff: 'Procédure judiciaire',
    gen: 'Suivi du dossier',
  };

  const fieldsHtml = CLIENT_FIELDS.map(([key, label, type]) => {
    const isWide = key === 'nom' || key === 'adr';
    const inputType = type === 'date' ? 'date' : type === 'number' ? 'number' : 'text';
    const stepAttr = type === 'number' ? ' step="0.01" min="0"' : '';
    const sectionHeading = groupTitles[key] ? `<h4 class="drawer-section">${groupTitles[key]}</h4>` : '';
    return `${sectionHeading}<label class="field${isWide ? ' drawer-wide' : ''}" data-field-wrap="${escapeHtml(key)}">
      <span>${escapeHtml(label)}</span>
      <input type="${inputType}"${stepAttr} data-f="${escapeHtml(key)}" value="${escapeHtml(client[key] || '')}">
      <span class="field-error" data-err="${escapeHtml(key)}"></span>
    </label>`;
  }).join('');

  const invoicesHtml = client.fa
    .map(
      (f, idx) => `<div class="inv-row" data-inv-idx="${idx}">
        <input type="text" data-inv-k="n" value="${escapeHtml(f.n)}" aria-label="N° facture ${idx + 1}" placeholder="N° facture">
        <input type="text" data-inv-k="d" value="${escapeHtml(f.d)}" aria-label="Date facture ${idx + 1}" placeholder="jj/mm/aaaa">
        <input type="number" step="0.01" data-inv-k="m" value="${escapeHtml(String(f.m))}" aria-label="Montant facture ${idx + 1}" placeholder="Montant">
        <button type="button" class="btn btn-danger btn-sm" data-inv-del="${idx}" title="Supprimer cette facture" aria-label="Supprimer facture ${idx + 1}">✕</button>
      </div>`
    )
    .join('');

  $('ed').innerHTML = `
    <div class="drawer-summary">Réf. ${escapeHtml(client.ref || '—')} · ${client.fa.length} facture(s) · <strong>${escapeHtml(
      money(clientTotal(client))
    )} DA</strong></div>
    ${fieldsHtml}
    <h4 class="drawer-section">Factures (${client.fa.length})</h4>
    <div class="invoices-editor" id="invEditor">
      ${invoicesHtml || '<p class="muted">Aucune facture enregistrée.</p>'}
      <div class="field-error" id="invErr"></div>
      <div class="actions-row-tight">
        <button type="button" class="btn btn-secondary btn-sm" id="addInvBtn">+ Ajouter une facture</button>
      </div>
    </div>
  `;

  $('ed').oninput = (e) => {
    const fKey = e.target.dataset?.f;
    if (fKey) {
      const val = e.target.value;
      const errMsg = validateClientField(fKey, val);
      const wrap = $('ed').querySelector(`[data-field-wrap="${fKey}"]`);
      const errEl = $('ed').querySelector(`[data-err="${fKey}"]`);
      if (wrap) wrap.classList.toggle('invalid', Boolean(errMsg));
      if (errEl) errEl.textContent = errMsg;
      if (!errMsg) {
        client[fKey] = val;
        persistAll();
        clearTimeout(state.drawerDebounce);
        state.drawerDebounce = setTimeout(renderClientsTable, 300);
      }
      return;
    }

    const invRow = e.target.closest('.inv-row');
    if (invRow) {
      const idx = Number(invRow.dataset.invIdx);
      const nVal = invRow.querySelector('[data-inv-k="n"]').value;
      const dVal = invRow.querySelector('[data-inv-k="d"]').value;
      const mVal = invRow.querySelector('[data-inv-k="m"]').value;
      const check = validateInvoiceEntry({ n: nVal, d: dVal, m: mVal });
      if (!check.valid) {
        $('invErr').textContent = Object.values(check.errors).join(' · ');
        return;
      }
      $('invErr').textContent = '';
      client.fa[idx] = { n: nVal.trim(), d: dVal.trim(), m: check.normalizedAmount };
      const sumEl = $('ed').querySelector('.drawer-summary');
      if (sumEl) {
        sumEl.innerHTML = `Réf. ${escapeHtml(client.ref || '—')} · ${client.fa.length} facture(s) · <strong>${escapeHtml(
          money(clientTotal(client))
        )} DA</strong>`;
      }
      persistAll();
      clearTimeout(state.drawerDebounce);
      state.drawerDebounce = setTimeout(renderClientsTable, 300);
    }
  };

  $('ed').onclick = (e) => {
    const delBtn = e.target.closest('[data-inv-del]');
    if (delBtn) {
      const idx = Number(delBtn.dataset.invDel);
      client.fa.splice(idx, 1);
      persistAll();
      openDrawer(client);
      renderClientsTable();
      return;
    }
    if (e.target.id === 'addInvBtn') {
      client.fa.push({ n: `FAC-${client.fa.length + 1}`, d: '', m: 0 });
      persistAll();
      openDrawer(client);
      renderClientsTable();
    }
  };
}

$('dcl').addEventListener('click', closeDrawer);
const moveDrawer = (delta) => {
  const list = getFilteredClients();
  const idx = list.findIndex((c) => c.code === state.curClientCode);
  const target = list[idx + delta];
  if (target) {
    state.curClientCode = target.code;
    openDrawer(target);
    renderClientsTable();
  } else {
    toast(delta < 0 ? 'Début de la liste.' : 'Fin de la liste.');
  }
};
$('dpv').addEventListener('click', () => moveDrawer(-1));
$('dnx').addEventListener('click', () => moveDrawer(1));

/* Client Toolbar Events */
$('q').addEventListener('input', () => {
  state.limit = 400;
  renderClientsTable();
});
$('fl').addEventListener('change', () => {
  state.limit = 400;
  renderClientsTable();
});
$('mm').addEventListener('input', () => {
  state.limit = 400;
  renderClientsTable();
});
document.querySelectorAll('th[data-s]').forEach((th) => {
  th.addEventListener('click', () => {
    const k = th.dataset.s;
    state.sort =
      state.sort && state.sort.k === k
        ? { k, d: -state.sort.d }
        : { k, d: ['mt', 'nf', 'sel', 'st'].includes(k) ? -1 : 1 };
    renderClientsTable();
  });
});
$('top').addEventListener('click', () => {
  const n = parseInt($('tn').value, 10);
  if (!Number.isInteger(n) || n < 1) {
    toast('Saisissez un Top N valide (≥ 1).', true);
    return;
  }
  state.clients.forEach((c) => {
    c.sel = false;
  });
  getFilteredClients()
    .sort((a, b) => clientTotal(b) - clientTotal(a))
    .slice(0, n)
    .forEach((c) => {
      c.sel = true;
    });
  persistAll();
  renderClientsTable();
});
$('all').addEventListener('click', () => {
  getFilteredClients().forEach((c) => {
    c.sel = true;
  });
  persistAll();
  renderClientsTable();
});
$('none').addEventListener('click', () => {
  state.clients.forEach((c) => {
    c.sel = false;
  });
  persistAll();
  renderClientsTable();
});
$('xp').addEventListener('click', () => {
  const xlsx = getXlsx();
  if (!xlsx) return;
  const rows = [...state.clients.values()].map((o) => ({
    'code client': o.code,
    client: o.nom,
    référence: o.ref,
    'nb factures': o.fa.length,
    'montant total (DA)': clientTotal(o),
    résiliation: o.dr,
    adresse: o.adr,
    'compteur élec': o.elec,
    'compteur gaz': o.gaz,
    'BRT élec': o.brtE,
    'BRT gaz': o.brtG,
    CTR: o.ctr,
    "n° affaire": o.aff,
    audience: o.aud,
    dommages: o.dom,
    génération: o.gen,
    dépôt: o.dep,
    apurement: o.app,
    recouvré: o.rec,
  }));
  const wb = xlsx.utils.book_new();
  xlsx.utils.book_append_sheet(wb, xlsx.utils.json_to_sheet(rows), 'clients');
  xlsx.writeFile(wb, 'donnees_appurement.xlsx');
});

/* ==================== DOCUMENT TYPES & FILE-BASED .DOCX TEMPLATES ==================== */

function buildDataFieldOptionsHtml(selectedValue) {
  const groups = new Map();
  for (const f of DATA_FIELDS) {
    if (!groups.has(f.group)) groups.set(f.group, []);
    groups.get(f.group).push(f);
  }
  const isStatic = typeof selectedValue === 'string' && selectedValue.startsWith('static:');

  let html = `<option value="">— Non associé —</option>`;
  for (const [groupName, items] of groups.entries()) {
    html += `<optgroup label="${escapeHtml(groupName)}">`;
    for (const item of items) {
      html += `<option value="${escapeHtml(item.key)}"${
        selectedValue === item.key ? ' selected' : ''
      }>${escapeHtml(item.label)}</option>`;
    }
    html += '</optgroup>';
  }
  html += `<option value="__static__"${isStatic ? ' selected' : ''}>Texte fixe personnalisé…</option>`;
  return html;
}

async function loadDocxTemplateIntoType(docType, file) {
  const JSZipLib = getJSZip();
  if (!JSZipLib) {
    toast('Bibliothèque JSZip indisponible.', true);
    return;
  }
  if (!/\.docx$/i.test(file.name)) {
    toast('Veuillez sélectionner un fichier Word au format .docx.', true);
    return;
  }
  try {
    const buffer = await file.arrayBuffer();
    const zip = await JSZipLib.loadAsync(buffer);
    if (!zip.file('word/document.xml')) {
      toast("Ce fichier n'est pas un document Word (.docx) valide.", true);
      return;
    }

    const discovery = await extractPlaceholdersFromZip(zip);
    const prevMappings = docType.mappings || {};
    const nextMappings = {};
    for (const p of discovery.placeholders) {
      if (prevMappings[p.token]) {
        nextMappings[p.token] = prevMappings[p.token];
      } else if (p.suggestedField) {
        nextMappings[p.token] = p.suggestedField;
      }
    }

    docType.templateName = file.name;
    docType.templateBase64 = arrayBufferToBase64(buffer);
    docType.placeholders = discovery.placeholders;
    docType.mappings = nextMappings;
    docType.updatedAt = new Date().toISOString();

    await persistAll();
    renderDocTypesList();
    updateStatusBars();
    toast(
      `Modèle « ${file.name} » chargé : ${discovery.placeholders.length} balise(s) détectée(s).`
    );
  } catch (err) {
    toast(`Impossible de lire le modèle Word : ${err.message}`, true);
  }
}

function renderDocTypesList() {
  const container = $('docTypesList');
  if (!state.docTypes.length) {
    container.innerHTML =
      '<div class="callout callout-warn">Aucun type de document défini. Ajoutez-en un ci-dessus.</div>';
    return;
  }

  container.innerHTML = state.docTypes
    .map((dt) => {
      const mappedCount = dt.placeholders.filter((p) => Boolean(dt.mappings?.[p.token])).length;
      const tplSummary = dt.templateBase64
        ? `<div class="status-ok">Modèle chargé : <strong>${escapeHtml(dt.templateName || 'modele.docx')}</strong></div>
           <div>${dt.placeholders.length} balise(s) détectée(s) · ${mappedCount} associée(s)</div>`
        : `<div class="status-wr">Aucun fichier .docx importé pour ce document.</div>`;

      const mappingRows = dt.placeholders.length
        ? dt.placeholders
            .map((p) => {
              const curVal = dt.mappings?.[p.token] || '';
              const isStatic = curVal.startsWith('static:');
              const staticVal = isStatic ? curVal.slice(7) : '';
              return `<tr>
                <td><code>${escapeHtml(p.sampleRaw || `{{${p.token}}}`)}</code></td>
                <td>${escapeHtml(p.location)}${p.inTable ? ' · Tableau' : ''}</td>
                <td>
                  <select data-map-doc="${escapeHtml(dt.id)}" data-map-tok="${escapeHtml(p.token)}" aria-label="Champ pour ${escapeHtml(p.token)}">
                    ${buildDataFieldOptionsHtml(curVal)}
                  </select>
                  ${
                    isStatic
                      ? `<input type="text" class="static-input" data-static-doc="${escapeHtml(
                          dt.id
                        )}" data-static-tok="${escapeHtml(p.token)}" value="${escapeHtml(
                          staticVal
                        )}" placeholder="Valeur fixe…">`
                      : ''
                  }
                </td>
                <td class="${curVal ? 'status-ok' : 'status-wr'}">${curVal ? 'Associé' : 'À associer'}</td>
              </tr>`;
            })
            .join('')
        : `<tr><td colspan="4" class="muted">${
            dt.templateBase64
              ? 'Aucune balise {{...}} détectée dans ce fichier Word.'
              : 'Importez un fichier Word (.docx) pour détecter automatiquement ses balises.'
          }</td></tr>`;

      return `<article class="doctype-card" data-doc-id="${escapeHtml(dt.id)}">
        <div class="doctype-head">
          <div class="doctype-identity">
            <label class="toggle-inline">
              <input type="checkbox" data-doc-act="${escapeHtml(dt.id)}" ${dt.enabled ? 'checked' : ''}>
              <span>Actif</span>
            </label>
            <label class="field grow">
              <span>Libellé du type de document</span>
              <input type="text" data-doc-label="${escapeHtml(dt.id)}" value="${escapeHtml(dt.label)}">
            </label>
            <label class="field">
              <span>Préfixe fichier</span>
              <input type="text" data-doc-prefix="${escapeHtml(dt.id)}" value="${escapeHtml(dt.filePrefix)}" style="width: 170px">
            </label>
            <label class="field">
              <span>Si vide</span>
              <input type="text" data-doc-fb="${escapeHtml(dt.id)}" value="${escapeHtml(dt.missingFallback)}" style="width: 110px" title="Texte utilisé si le champ client est vide">
            </label>
          </div>
          <div class="actions-row-tight">
            ${
              dt.templateBase64
                ? `<button type="button" class="btn btn-secondary btn-sm" data-doc-dl="${escapeHtml(dt.id)}">Télécharger .docx</button>`
                : ''
            }
            <button type="button" class="btn btn-danger btn-sm" data-doc-del="${escapeHtml(dt.id)}">Supprimer « ${escapeHtml(dt.label)} »</button>
          </div>
        </div>

        <div class="doctype-body">
          <div class="tpl-upload-box" data-doc-dz="${escapeHtml(dt.id)}">
            <strong>Modèle Microsoft Word (.docx)</strong>
            <span class="muted">Glissez-déposez un fichier .docx ici ou sélectionnez-le :</span>
            <input type="file" accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document" data-doc-file="${escapeHtml(dt.id)}" aria-label="Importer modèle Word pour ${escapeHtml(dt.label)}">
            <div class="tpl-meta">${tplSummary}</div>
          </div>

          <div>
            <div class="map-panel-head">
              <h4>Correspondance des balises</h4>
              <button type="button" class="btn btn-secondary btn-sm" data-doc-automap="${escapeHtml(
                dt.id
              )}" ${dt.placeholders.length ? '' : 'disabled'}>Auto-associer</button>
            </div>
            <div class="placeholder-table-wrap">
              <table class="placeholder-table">
                <thead>
                  <tr><th>Balise Word</th><th>Zone</th><th>Donnée source</th><th>État</th></tr>
                </thead>
                <tbody>${mappingRows}</tbody>
              </table>
            </div>
          </div>
        </div>
      </article>`;
    })
    .join('');

  // Bind drag-and-drop cleanly for each document type upload zone
  container.querySelectorAll('[data-doc-dz]').forEach((zone) => {
    const docId = zone.dataset.docDz;
    zone.addEventListener('dragover', (e) => {
      e.preventDefault();
      zone.classList.add('dz');
    });
    zone.addEventListener('dragleave', () => zone.classList.remove('dz'));
    zone.addEventListener('drop', (e) => {
      e.preventDefault();
      zone.classList.remove('dz');
      const file = e.dataTransfer?.files?.[0];
      const dt = state.docTypes.find((d) => d.id === docId);
      if (file && dt) loadDocxTemplateIntoType(dt, file);
    });
  });
}

$('addDocTypeForm').addEventListener('submit', (e) => {
  e.preventDefault();
  const label = $('newDocLabel').value.trim();
  const prefix = $('newDocPrefix').value.trim();
  if (!label) {
    $('addDocErr').textContent = 'Veuillez saisir un libellé pour le nouveau type de document.';
    $('newDocLabel').focus();
    return;
  }
  $('addDocErr').textContent = '';
  const dt = createDocumentType({ label, filePrefix: prefix || label, enabled: true });
  state.docTypes.push(dt);
  $('newDocLabel').value = '';
  $('newDocPrefix').value = '';
  persistAll();
  renderDocTypesList();
  updateStatusBars();
  toast(`Type de document « ${dt.label} » ajouté.`);
});

$('docTypesList').addEventListener('change', (e) => {
  const t = e.target;
  if (t.dataset.docFile) {
    const file = t.files?.[0];
    const dt = state.docTypes.find((d) => d.id === t.dataset.docFile);
    if (file && dt) loadDocxTemplateIntoType(dt, file);
    try {
      t.value = '';
    } catch (_) {}
    return;
  }

  if (t.dataset.docAct) {
    const dt = state.docTypes.find((d) => d.id === t.dataset.docAct);
    if (dt) {
      dt.enabled = t.checked;
      persistAll();
      updateStatusBars();
    }
    return;
  }

  if (t.dataset.mapDoc) {
    const dt = state.docTypes.find((d) => d.id === t.dataset.mapDoc);
    const tok = t.dataset.mapTok;
    if (!dt || !tok) return;
    if (t.value === '__static__') {
      dt.mappings[tok] = 'static:';
    } else if (t.value) {
      dt.mappings[tok] = t.value;
    } else {
      delete dt.mappings[tok];
    }
    persistAll();
    renderDocTypesList();
  }
});

$('docTypesList').addEventListener('input', (e) => {
  const t = e.target;
  if (t.dataset.docLabel) {
    const dt = state.docTypes.find((d) => d.id === t.dataset.docLabel);
    if (dt) {
      dt.label = t.value;
      persistAll();
    }
  } else if (t.dataset.docPrefix) {
    const dt = state.docTypes.find((d) => d.id === t.dataset.docPrefix);
    if (dt) {
      dt.filePrefix = sanitizeFileName(t.value, 'document');
      persistAll();
    }
  } else if (t.dataset.docFb) {
    const dt = state.docTypes.find((d) => d.id === t.dataset.docFb);
    if (dt) {
      dt.missingFallback = t.value;
      persistAll();
    }
  } else if (t.dataset.staticDoc) {
    const dt = state.docTypes.find((d) => d.id === t.dataset.staticDoc);
    if (dt) {
      dt.mappings[t.dataset.staticTok] = `static:${t.value}`;
      persistAll();
    }
  }
});

$('docTypesList').addEventListener('click', (e) => {
  const delBtn = e.target.closest('[data-doc-del]');
  if (delBtn) {
    const id = delBtn.dataset.docDel;
    const removed = state.docTypes.find((d) => d.id === id);
    state.docTypes = state.docTypes.filter((d) => d.id !== id);
    persistAll();
    renderDocTypesList();
    updateStatusBars();
    if (removed) toast(`Type « ${removed.label} » supprimé.`);
    return;
  }

  const autoBtn = e.target.closest('[data-doc-automap]');
  if (autoBtn) {
    const dt = state.docTypes.find((d) => d.id === autoBtn.dataset.docAutomap);
    if (!dt) return;
    let count = 0;
    dt.placeholders.forEach((p) => {
      const sug = suggestFieldForPlaceholder(p.token);
      if (sug) {
        dt.mappings[p.token] = sug;
        count++;
      }
    });
    persistAll();
    renderDocTypesList();
    toast(`${count} balise(s) associée(s) automatiquement.`);
    return;
  }

  const dlBtn = e.target.closest('[data-doc-dl]');
  if (dlBtn) {
    const dt = state.docTypes.find((d) => d.id === dlBtn.dataset.docDl);
    if (!dt || !dt.templateBase64) return;
    const bin = atob(dt.templateBase64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    downloadBlob(
      new Blob([bytes], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      }),
      dt.templateName || `${dt.filePrefix}.docx`
    );
  }
});

$('cfgExport').addEventListener('click', () => {
  readSettingsFromDom();
  const payload = serializeToolConfig({ docTypes: state.docTypes, settings: state.settings });
  const stamp = toIsoDate(new Date());
  downloadJson(payload, `config_appurement_${stamp}.json`);
  toast(`Configuration exportée (${payload.docTypes.length} type(s) de document).`);
});

$('cfgImportBtn').addEventListener('click', () => $('cfgImportFile').click());
$('cfgImportFile').addEventListener('change', (e) => {
  const file = e.target.files?.[0];
  try {
    e.target.value = '';
  } catch (_) {}
  if (!file) return;
  const reader = new FileReader();
  reader.onload = async () => {
    try {
      const json = JSON.parse(String(reader.result || ''));
      const check = validateToolConfig(json);
      if (!check.ok) {
        toast(check.error, true);
        return;
      }
      state.docTypes = check.config.docTypes;
      writeSettingsToDom(check.config.settings);
      await persistAll();
      renderDocTypesList();
      if (state.tab === 'g') renderGenerationSection();
      updateStatusBars();
      toast(`Configuration importée : ${state.docTypes.length} type(s) de document.`);
    } catch (_) {
      toast('Fichier de configuration JSON illisible ou invalide.', true);
    }
  };
  reader.readAsText(file);
});

async function downloadSampleTemplate(presetKey, filename) {
  try {
    const { bytes } = await buildSampleDocxTemplate(presetKey, getJSZip());
    downloadBlob(
      new Blob([bytes], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      }),
      filename
    );
    toast(`Modèle exemple « ${filename} » téléchargé.`);
  } catch (err) {
    toast(`Erreur modèle exemple : ${err.message}`, true);
  }
}

$('dlSampleMed').addEventListener('click', () =>
  downloadSampleTemplate('mise_en_demeure', 'modele_mise_en_demeure.docx')
);
$('dlSampleTab').addEventListener('click', () =>
  downloadSampleTemplate('tableau_dettes', 'modele_tableau_dettes.docx')
);

/* ==================== DOSSIERS & GENERATION ==================== */

function renderGenerationSection() {
  readSettingsFromDom();
  const sv = validateSettings(state.settings);
  $('paramsErr').textContent = sv.errors.map((e) => e.message).join(' · ');

  // Document type toggles
  const selGrid = $('docSelectorList');
  if (!state.docTypes.length) {
    selGrid.innerHTML = '<div class="muted">Aucun type de document configuré.</div>';
  } else {
    selGrid.innerHTML = state.docTypes
      .map((dt) => {
        const sub = dt.templateBase64
          ? `${dt.templateName || 'Modèle prêt'} · ${dt.placeholders.length} balise(s)`
          : 'Modèle Word (.docx) manquant';
        return `<label class="doc-selector-item">
          <input type="checkbox" data-gen-doc="${escapeHtml(dt.id)}" ${dt.enabled ? 'checked' : ''}>
          <span>
            <strong>${escapeHtml(dt.label)}</strong>
            <small class="${dt.templateBase64 ? '' : 'status-wr'}">${escapeHtml(sub)}</small>
          </span>
        </label>`;
      })
      .join('');
  }

  const selectedClients = [...state.clients.values()].filter((c) => c.sel);
  const readiness = evaluateGenerationReadiness({
    selectedClients,
    docTypes: state.docTypes,
    settings: state.settings,
  });

  const rows = [];
  if (!readiness.selectedCount) {
    rows.push(
      `<div class="chk-row chk-wr"><span>Aucun client sélectionné. Cochez des clients dans l'onglet Clients ou utilisez « Top N ».</span><button type="button" class="btn btn-secondary btn-sm" id="chkGoClients">Aller à Clients</button></div>`
    );
  } else {
    rows.push(
      `<div class="chk-row chk-ok"><span>${readiness.selectedCount} client(s) × ${readiness.activeCount} document(s) actif(s) = <strong>${
        readiness.selectedCount * readiness.activeCount
      } fichier(s) Word</strong></span></div>`
    );
  }

  if (!readiness.activeCount) {
    rows.push(
      `<div class="chk-row chk-err"><span>Aucun type de document actif. Activez au moins un document ci-dessus.</span></div>`
    );
  } else if (readiness.missingTemplates.length) {
    const names = readiness.missingTemplates.map((d) => d.label).join(', ');
    rows.push(
      `<div class="chk-row chk-err"><span>Modèle .docx manquant pour : <strong>${escapeHtml(
        names
      )}</strong></span><button type="button" class="btn btn-secondary btn-sm" id="chkGoModels">Importer les modèles</button></div>`
    );
  } else {
    rows.push(`<div class="chk-row chk-ok"><span>Tous les types de documents actifs ont un modèle .docx prêt.</span></div>`);
  }

  if (readiness.unmappedPlaceholders.length) {
    const detail = readiness.unmappedPlaceholders
      .map((u) => `${u.label} (${u.tokens.join(', ')})`)
      .join(' · ');
    rows.push(
      `<div class="chk-row chk-wr"><span>Balises non associées (resteront inchangées) : ${escapeHtml(
        detail
      )}</span><button type="button" class="btn btn-secondary btn-sm" id="chkGoModelsMap">Compléter les correspondances</button></div>`
    );
  }

  if (readiness.selectedCount) {
    rows.push(
      readiness.missingAddressCount
        ? `<div class="chk-row chk-wr"><span>${readiness.missingAddressCount} client(s) sélectionné(s) sans adresse.</span><button type="button" class="btn btn-secondary btn-sm" id="chkShowInc">Voir les incomplets</button></div>`
        : `<div class="chk-row chk-ok"><span>Toutes les adresses des clients sélectionnés sont renseignées.</span></div>`
    );
    rows.push(
      readiness.missingMeterCount
        ? `<div class="chk-row chk-wr"><span>${readiness.missingMeterCount} client(s) sélectionné(s) sans n° de compteur.</span></div>`
        : `<div class="chk-row chk-ok"><span>Tous les compteurs des clients sélectionnés sont renseignés.</span></div>`
    );
  }

  $('chk').innerHTML = rows.join('');
  $('chkGoClients')?.addEventListener('click', () => setTab('c'));
  $('chkGoModels')?.addEventListener('click', () => setTab('m'));
  $('chkGoModelsMap')?.addEventListener('click', () => setTab('m'));
  $('chkShowInc')?.addEventListener('click', () => {
    state.limit = 400;
    $('fl').value = 'inc';
    setTab('c');
    renderClientsTable();
  });

  ['gw', 'gp', 'gpr'].forEach((id) => {
    $(id).disabled = !readiness.canGenerate;
  });
}

$('goModelsBtn').addEventListener('click', () => setTab('m'));

$('docSelectorList').addEventListener('change', (e) => {
  const docId = e.target.dataset?.genDoc;
  if (!docId) return;
  const dt = state.docTypes.find((d) => d.id === docId);
  if (dt) {
    dt.enabled = e.target.checked;
    persistAll();
    updateStatusBars();
    renderGenerationSection();
  }
});

SETTINGS_KEYS.forEach((key) => {
  $(key)?.addEventListener('change', () => {
    persistAll();
    if (state.tab === 'g') renderGenerationSection();
  });
});

function stampGeneratedDate() {
  const today = toIsoDate(new Date());
  state.clients.forEach((c) => {
    if (c.sel && !c.gen) c.gen = today;
  });
  persistAll();
  renderClientsTable();
}

async function buildPreviewPages() {
  const JSZipLib = getJSZip();
  const settings = readSettingsFromDom();
  const selected = [...state.clients.values()].filter((c) => c.sel);
  const activeDocs = state.docTypes.filter((d) => d.enabled && d.templateBase64);
  if (!selected.length || !activeDocs.length) return { html: '', clients: 0, pages: 0 };

  const chunks = [];
  for (let i = 0; i < selected.length; i++) {
    const client = selected[i];
    for (const dt of activeDocs) {
      const filledZip = await fillDocxTemplate({
        templateBase64: dt.templateBase64,
        JSZipLib,
        mappings: dt.mappings,
        client,
        settings,
        clientIndex: i,
        missingFallback: dt.missingFallback,
      });
      chunks.push(
        await renderDocxPreviewHtml(filledZip, `${dt.label} — ${client.nom || client.code}`)
      );
    }
  }
  return {
    html: chunks.join(''),
    clients: selected.length,
    pages: chunks.length,
  };
}

function hidePreview() {
  $('prev').style.display = 'none';
  $('pvb').style.display = 'none';
  $('prev').innerHTML = '';
  updateStatusBars();
}

async function showPreview() {
  try {
    $('stg').textContent = 'Préparation de l’aperçu…';
    const res = await buildPreviewPages();
    $('prev').innerHTML = res.html;
    $('prev').style.display = 'block';
    $('pvn').textContent = `${res.clients} dossier${res.clients > 1 ? 's' : ''} · ${res.pages} document${
      res.pages > 1 ? 's' : ''
    }`;
    $('pvb').style.display = 'flex';
    updateStatusBars();
    $('stg').textContent = `${res.pages} document(s) prêt(s) pour l’aperçu.`;
    $('pvb').scrollIntoView({ behavior: 'smooth' });
  } catch (err) {
    toast(`Erreur d'aperçu : ${err.message}`, true);
    $('stg').textContent = `Erreur : ${err.message}`;
  }
}

$('gp').addEventListener('click', showPreview);
$('pvx').addEventListener('click', () => {
  hidePreview();
  window.scrollTo?.(0, 0);
});
$('pvp').addEventListener('click', () => {
  stampGeneratedDate();
  window.print();
});
$('gpr').addEventListener('click', async () => {
  stampGeneratedDate();
  await showPreview();
  setTimeout(() => window.print(), 160);
});

$('gw').addEventListener('click', async () => {
  const JSZipLib = getJSZip();
  if (!JSZipLib) {
    toast('Bibliothèque JSZip indisponible.', true);
    return;
  }
  const selected = [...state.clients.values()].filter((c) => c.sel);
  const activeDocs = state.docTypes.filter((d) => d.enabled && d.templateBase64);
  const settings = readSettingsFromDom();
  const sv = validateSettings(settings);
  if (!sv.valid) {
    toast(sv.errors[0].message, true);
    return;
  }
  if (!selected.length || !activeDocs.length) return;

  const outZip = new JSZipLib();
  $('gw').disabled = true;
  $('pgf').style.width = '0%';
  let done = 0;

  try {
    for (let i = 0; i < selected.length; i++) {
      const client = selected[i];
      const folderName = sanitizeFileName(`${client.code}_${client.nom}`, client.code).slice(0, 60);
      const folder = outZip.folder(folderName);

      for (const dt of activeDocs) {
        const docBlob = await generatePopulatedDocxBlob({
          templateBase64: dt.templateBase64,
          JSZipLib,
          mappings: dt.mappings,
          client,
          settings,
          clientIndex: i,
          missingFallback: dt.missingFallback,
        });
        const fileName = `${sanitizeFileName(dt.filePrefix, 'doc')}_${sanitizeFileName(
          client.code,
          'client'
        )}.docx`;
        folder.file(fileName, docBlob);
      }

      done++;
      $('stg').textContent = `Génération en cours… ${done}/${selected.length}`;
      $('pgf').style.width = `${Math.round((100 * done) / selected.length)}%`;
      if (done % 10 === 0) await new Promise((r) => setTimeout(r, 0));
    }

    const zipBlob = await outZip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
    stampGeneratedDate();
    downloadBlob(zipBlob, `dossiers_appurement_${toIsoDate(new Date())}.zip`);
    $('stg').textContent = `${done} dossier(s) exporté(s) dans l'archive ZIP.`;
    toast(`ZIP généré : ${done} dossier(s)`);
  } catch (err) {
    $('stg').textContent = `Erreur : ${err.message}`;
    toast(`Erreur de génération : ${err.message}`, true);
  } finally {
    renderGenerationSection();
  }
});

/* ==================== REPORTING ==================== */

function renderReport() {
  const mode = $('rm').value;
  const startIso = $('r1').value;
  const endIso = $('r2').value;

  const res = buildReportData({
    clients: state.clients,
    mode,
    startIso,
    endIso,
  });

  if (!res.ok) {
    $('repErr').textContent = res.error;
    $('rh').innerHTML = '';
    $('rb').innerHTML = '';
    return;
  }

  $('repErr').textContent = '';
  $('rh').innerHTML =
    '<tr><th>Période</th><th class="num">Dossiers générés</th><th class="num">Créance concernée (DA)</th><th class="num">Déposés</th><th class="num">Apurés</th><th class="num">Recouvré (DA)</th></tr>';

  const rowHtml = (r, forceSummary = false) =>
    `<tr class="${r.isSummary || forceSummary ? 'row-summary' : ''}">
      <td>${escapeHtml(r.label)}</td>
      <td class="num">${r.g}</td>
      <td class="num">${escapeHtml(money(r.mt))}</td>
      <td class="num">${r.dp}</td>
      <td class="num">${r.ap}</td>
      <td class="num">${escapeHtml(money(r.rc))}</td>
    </tr>`;

  const bodyRows = res.rows.map((r) => rowHtml(r)).join('');
  const totalRow = rowHtml({ label: 'TOTAL', ...res.totals }, true);
  $('rb').innerHTML = bodyRows + totalRow;
}

function setDefaultReportDates() {
  const now = new Date();
  const y = now.getFullYear();
  const m = now.getMonth();
  if ($('rm').value === 'm') {
    $('r1').value = `${y}-01-01`;
    $('r2').value = `${y}-12-31`;
  } else {
    $('r1').value = toIsoDate(new Date(y, m, 1));
    $('r2').value = toIsoDate(new Date(y, m + 1, 0));
  }
  renderReport();
}

$('rm').addEventListener('change', setDefaultReportDates);
$('r1').addEventListener('change', renderReport);
$('r2').addEventListener('change', renderReport);
$('rx').addEventListener('click', () => {
  const xlsx = getXlsx();
  if (!xlsx || !$('rb').children.length) {
    toast('Aucune ligne de reporting à exporter.', true);
    return;
  }
  const wb = xlsx.utils.table_to_book($('rt'), { raw: true });
  xlsx.writeFile(wb, 'reporting_appurement.xlsx');
});

$('bb').addEventListener('click', () => {
  const field = $('bt').value;
  const dateVal = $('bd').value || toIsoDate(new Date());
  let updated = 0;
  state.clients.forEach((c) => {
    if (c.sel) {
      c[field] = dateVal;
      updated++;
    }
  });
  if (!updated) {
    toast('Aucun client sélectionné pour cette action groupée.', true);
    return;
  }
  persistAll();
  renderClientsTable();
  renderReport();
  toast(`${updated} dossier(s) mis à jour.`);
});

/* ==================== FULL BACKUP & RESTORE ==================== */

function doBackup() {
  if (!state.clients.size && !state.docTypes.some((d) => d.templateBase64)) {
    toast('Rien à sauvegarder : aucune donnée ni modèle chargé.', true);
    return;
  }
  readSettingsFromDom();
  const backup = serializeBackup({
    clients: state.clients,
    settings: state.settings,
    docTypes: state.docTypes,
  });
  const n = new Date();
  const stamp = `${n.getFullYear()}-${pad2(n.getMonth() + 1)}-${pad2(n.getDate())}_${pad2(
    n.getHours()
  )}${pad2(n.getMinutes())}`;
  downloadJson(backup, `sauvegarde_appurement_${stamp}.json`);
  state.lastBackupMod = state.modCount;
  state.lastBackupTime = Date.now();
  persistAll({ bumpDirty: false });
  toast(`Sauvegarde enregistrée : ${backup.meta.clients} clients, ${backup.meta.factures} factures`);
}

function openBackupModal(file) {
  const reader = new FileReader();
  reader.onload = () => {
    let parsed;
    try {
      parsed = JSON.parse(String(reader.result || ''));
    } catch (_) {
      toast('Fichier illisible : JSON incorrect ou tronqué.', true);
      return;
    }
    const check = validateBackup(parsed);
    if (!check.ok) {
      toast(check.error, true);
      return;
    }

    state.pendingBackup = parsed;
    const L = check.clients;
    const cnt = (k) => L.filter((o) => Boolean(o[k])).length;
    const fmt = new Date(parsed.date).toLocaleString('fr-FR', {
      dateStyle: 'short',
      timeStyle: 'short',
    });

    $('mdi').innerHTML = `
      <div>Sauvegarde du <strong>${escapeHtml(fmt)}</strong> (v${escapeHtml(String(parsed.v))}) :</div>
      <ul>
        <li><strong>${check.meta.clients}</strong> clients, <strong>${check.meta.factures}</strong> factures, <strong>${escapeHtml(
          money(check.meta.montant)
        )}</strong> DA</li>
        <li>${cnt('gen')} générés · ${cnt('dep')} déposés · ${cnt('app')} apurés</li>
        <li>${cnt('adr')} adresses et ${L.filter((o) => o.elec || o.gaz).length} compteurs renseignés</li>
        ${
          check.hasConfig
            ? `<li><strong>${parsed.docTypes.length}</strong> type(s) de documents &amp; modèles Word inclus</li>`
            : ''
        }
      </ul>
      <p class="muted">Actuellement chargés : <strong>${state.clients.size}</strong> client(s).</p>
    `;
    $('mdl').style.display = 'flex';
  };
  reader.onerror = () => toast('Lecture de la sauvegarde impossible.', true);
  reader.readAsText(file);
}

function closeBackupModal() {
  $('mdl').style.display = 'none';
  state.pendingBackup = null;
}

function applyBackup(mode) {
  const d = state.pendingBackup;
  if (!d) return;
  const list = d.clients.map(normalizeClientRecord);
  let msg = '';

  if (mode === 'r') {
    state.clients = new Map(list.map((c) => [c.code, c]));
    writeSettingsToDom(d.settings);
    if (d.v === 2 && Array.isArray(d.docTypes)) {
      state.docTypes = d.docTypes.map((dt) => createDocumentType(dt));
    }
    msg = `${list.length} client(s) restitué(s).`;
  } else {
    let updated = 0;
    let added = 0;
    list.forEach((b) => {
      const existing = state.clients.get(b.code);
      if (existing) {
        CLIENT_FIELDS.forEach(([k]) => {
          if (b[k] !== '') existing[k] = b[k];
        });
        updated++;
      } else {
        state.clients.set(b.code, b);
        added++;
      }
    });
    state.clients = new Map([...state.clients].sort((x, y) => clientTotal(y[1]) - clientTotal(x[1])));
    msg = `${updated} client(s) mis à jour, ${added} ajouté(s).`;
  }

  state.curClientCode = null;
  state.limit = 400;
  closeDrawer();
  closeBackupModal();
  persistAll();
  renderClientsTable();
  renderDocTypesList();
  setDefaultReportDates();
  setTab('c');
  toast(msg);
}

/* ==================== SELECTION BAR & DEMO LOADER ==================== */

async function loadDemo() {
  try {
    const { clients, docTypes } = await createDemoDataset({
      XLSXLib: getXlsx(),
      JSZipLib: getJSZip(),
    });
    state.clients = clients;
    if (docTypes.length) {
      state.docTypes = docTypes;
    }
    await persistAll();
    renderClientsTable();
    renderDocTypesList();
    setDefaultReportDates();
    toast(`${clients.size} clients et ${docTypes.length} modèles exemple chargés.`);
    setTab('c');
  } catch (err) {
    toast(`Impossible de charger le jeu d'essai : ${err.message}`, true);
  }
}

/* ==================== INITIALIZATION ==================== */

async function init() {
  bindExcelDropzone('dzC', 'fc', 'sc', 'wbC', 'mc', 'bc');
  bindExcelDropzone('dzK', 'fk', 'sk', 'wbK', 'mk', 'bk');

  $('btnDemo').addEventListener('click', loadDemo);
  $('empLoadDemo').addEventListener('click', loadDemo);
  $('empGoData').addEventListener('click', () => setTab('d'));

  ['bkS', 'bkS2'].forEach((id) => $(id).addEventListener('click', doBackup));
  ['bkR', 'bkR2'].forEach((id) => $(id).addEventListener('click', () => $('bkF').click()));
  $('bkF').addEventListener('change', (e) => {
    const file = e.target.files?.[0];
    try {
      e.target.value = '';
    } catch (_) {}
    if (file) openBackupModal(file);
  });
  $('mdR').addEventListener('click', () => applyBackup('r'));
  $('mdM').addEventListener('click', () => applyBackup('m'));
  $('mdC').addEventListener('click', closeBackupModal);

  $('sbg').addEventListener('click', () => $('gw').click());
  $('sbp').addEventListener('click', () => $('gp').click());
  $('sbx').addEventListener('click', () => $('none').click());
  $('sbd').addEventListener('click', () => {
    $('bt').value = 'dep';
    $('bd').value = '';
    $('bb').click();
  });
  $('sba').addEventListener('click', () => {
    $('bt').value = 'app';
    $('bd').value = '';
    $('bb').click();
  });

  document.querySelectorAll('.tabs button').forEach((btn) => {
    btn.addEventListener('click', () => setTab(btn.dataset.tab));
  });

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      if ($('mdl').style.display === 'flex') closeBackupModal();
      else if ($('dr').classList.contains('open')) closeDrawer();
      else if ($('pvb').style.display === 'flex') hidePreview();
    } else if (
      e.key === '/' &&
      !/INPUT|TEXTAREA|SELECT/.test(document.activeElement?.tagName || '')
    ) {
      e.preventDefault();
      setTab('c');
      $('q').focus();
    }
  });

  closeDrawer();
  await loadWorkspace();
  renderClientsTable();
  renderDocTypesList();
  setDefaultReportDates();

  const params = new URLSearchParams(window.location.search);
  const reqTab = params.get('tab');
  if (reqTab && ['d', 'c', 'm', 'g', 'r'].includes(reqTab)) {
    setTab(reqTab);
  } else {
    setTab(state.clients.size ? 'c' : 'd');
  }
}

init();
