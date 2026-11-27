/**
 * Tool configuration, custom document types, template mappings, and backup serialization/validation.
 * Zero external dependencies.
 */
import { CLIENT_FIELD_KEYS, clientTotal, sanitizeFileName, toIsoDate } from './format.js';

export const DEFAULT_SETTINGS = () => ({
  p_date: toIsoDate(new Date()),
  p_n: '1',
  p_pre: 'م ش قا',
  p_an: '26',
  p_dl: '48',
  p_aff: '',
  p_aud: '',
  p_dir: 'بن سداوي عبد الكريم',
  p_man: 'بلعربي حنيفة',
  p_agc: 'Aïn Tadlès',
  p_cat: '0',
  p_fe: '1',
  p_dom: '',
  p_hd: [
    'قطب التوزيع وهران',
    'مديرية التوزيع لمستغانم',
    'الوكالة التجارية بعين تادلس',
    'مصلحة الشؤون القانونية عين تادلس',
  ].join('\n'),
});

export function createDocumentType({
  id,
  label,
  filePrefix,
  enabled = true,
  templateName = '',
  templateBase64 = '',
  placeholders = [],
  mappings = {},
  missingFallback = '........',
} = {}) {
  const safeId =
    id ||
    `doc_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`;
  const cleanLabel = String(label || 'Nouveau document').trim();
  const cleanPrefix = sanitizeFileName(
    filePrefix || cleanLabel,
    'document'
  );
  return {
    id: safeId,
    label: cleanLabel,
    filePrefix: cleanPrefix,
    enabled: enabled !== false,
    templateName: String(templateName || ''),
    templateBase64: String(templateBase64 || ''),
    placeholders: Array.isArray(placeholders)
      ? placeholders.map((p) => ({
          token: String(p.token || ''),
          sampleRaw: String(p.sampleRaw || `{{${p.token || ''}}}`),
          location: String(p.location || 'Corps'),
          inTable: Boolean(p.inTable),
          suggestedField: String(p.suggestedField || ''),
        }))
      : [],
    mappings: mappings && typeof mappings === 'object' ? { ...mappings } : {},
    missingFallback:
      missingFallback == null ? '........' : String(missingFallback),
    updatedAt: new Date().toISOString(),
  };
}

export function createDefaultDocTypes() {
  return [
    createDocumentType({
      id: 'doc_mise_en_demeure',
      label: 'Mise en demeure (إعذار)',
      filePrefix: 'mise_en_demeure',
      enabled: true,
    }),
    createDocumentType({
      id: 'doc_tableau_dettes',
      label: 'Tableau des dettes (جدول الديون)',
      filePrefix: 'tableau_dettes',
      enabled: true,
    }),
    createDocumentType({
      id: 'doc_fiche_enquete',
      label: "Fiche d'enquête",
      filePrefix: 'fiche_enquete',
      enabled: false,
    }),
  ];
}

export function serializeToolConfig({ docTypes, settings }) {
  return {
    app: 'dossiers-appurement-config',
    v: 2,
    exportedAt: new Date().toISOString(),
    settings: { ...DEFAULT_SETTINGS(), ...(settings || {}) },
    docTypes: (docTypes || []).map((dt) => createDocumentType(dt)),
  };
}

export function validateToolConfig(raw) {
  if (!raw || typeof raw !== 'object') {
    return { ok: false, error: 'Fichier de configuration invalide (objet JSON attendu).' };
  }
  if (raw.app !== 'dossiers-appurement-config') {
    return {
      ok: false,
      error: "Ce fichier n'est pas une configuration de Dossiers d'apurement.",
    };
  }
  if (raw.v !== 2) {
    return { ok: false, error: `Version de configuration non supportée (v${raw.v}).` };
  }
  if (!Array.isArray(raw.docTypes)) {
    return { ok: false, error: 'Liste des types de documents manquante dans la configuration.' };
  }

  const seenIds = new Set();
  const docTypes = [];
  for (const item of raw.docTypes) {
    if (!item || typeof item !== 'object' || !String(item.label || '').trim()) {
      return { ok: false, error: 'Un type de document dans la configuration est invalide ou sans libellé.' };
    }
    const dt = createDocumentType(item);
    if (seenIds.has(dt.id)) {
      dt.id = `${dt.id}_${docTypes.length + 1}`;
    }
    seenIds.add(dt.id);
    docTypes.push(dt);
  }

  const baseSettings = DEFAULT_SETTINGS();
  const rawSettings = raw.settings && typeof raw.settings === 'object' ? raw.settings : {};
  const settings = { ...baseSettings };
  for (const key of Object.keys(baseSettings)) {
    if (key in rawSettings && rawSettings[key] != null) {
      settings[key] = String(rawSettings[key]);
    }
  }

  return {
    ok: true,
    error: '',
    config: {
      settings,
      docTypes,
    },
  };
}

export function normalizeClientRecord(c) {
  const out = {
    code: String(c.code),
    nom: String(c.nom == null ? '' : c.nom),
    ref: String(c.ref == null ? '' : c.ref),
    fa: Array.isArray(c.fa)
      ? c.fa.map((f) => ({
          n: String(f?.n == null ? '' : f.n),
          d: String(f?.d == null ? '' : f.d),
          m: Number(f?.m) || 0,
        }))
      : [],
    sel: c.sel !== false,
  };
  for (const k of CLIENT_FIELD_KEYS) {
    if (k === 'nom') continue;
    out[k] = c[k] == null ? '' : String(c[k]);
  }
  return out;
}

export function computeBackupMeta(clientsList) {
  const montant = clientsList.reduce((sum, o) => sum + clientTotal(o), 0);
  return {
    clients: clientsList.length,
    factures: clientsList.reduce((sum, o) => sum + o.fa.length, 0),
    montant: Math.round(montant * 100) / 100,
  };
}

export function serializeBackup({ clients, settings, docTypes }) {
  const list = [...clients.values()].map(normalizeClientRecord);
  return {
    app: 'dossiers-appurement',
    v: 2,
    date: new Date().toISOString(),
    meta: computeBackupMeta(list),
    settings: { ...DEFAULT_SETTINGS(), ...(settings || {}) },
    docTypes: (docTypes || []).map((dt) => createDocumentType(dt)),
    clients: list,
  };
}

export function validateBackup(raw) {
  if (!raw || raw.app !== 'dossiers-appurement') {
    return { ok: false, error: 'Ce fichier n’est pas une sauvegarde de cette application.' };
  }
  if (raw.v !== 1 && raw.v !== 2) {
    return { ok: false, error: `Version de sauvegarde non prise en charge (v${raw.v}).` };
  }
  if (!Array.isArray(raw.clients) || !raw.clients.length) {
    return { ok: false, error: 'La sauvegarde ne contient aucun client.' };
  }
  for (const c of raw.clients) {
    if (!c || c.code == null || !Array.isArray(c.fa) || c.fa.some((f) => !f || Number.isNaN(Number(f.m)))) {
      return { ok: false, error: 'Sauvegarde corrompue : données client invalides.' };
    }
  }
  const normalized = raw.clients.map(normalizeClientRecord);
  const meta = computeBackupMeta(normalized);
  const declared = raw.meta || {};
  const tolerance = Math.max(0.05, Math.abs(meta.montant) * 1e-9);
  if (
    declared.clients !== meta.clients ||
    declared.factures !== meta.factures ||
    Math.abs((Number(declared.montant) || 0) - meta.montant) > tolerance
  ) {
    return {
      ok: false,
      error: 'Sauvegarde altérée : les totaux ne correspondent pas au contenu.',
    };
  }
  if (raw.v === 2 && raw.docTypes != null && !Array.isArray(raw.docTypes)) {
    return { ok: false, error: 'Sauvegarde v2 corrompue : types de documents invalides.' };
  }
  return {
    ok: true,
    error: '',
    clients: normalized,
    meta,
    hasConfig: raw.v === 2 && Array.isArray(raw.docTypes),
  };
}
