/**
 * Data validation rules for dossier settings, client edits, invoices, and document templates.
 * Zero external dependencies.
 */
import { isValidFrDate, isValidIsoDate, parseMt } from './format.js';

export function validateSettings(settings) {
  const errors = [];
  const s = settings || {};

  if (s.p_date && !isValidIsoDate(s.p_date)) {
    errors.push({ field: 'p_date', message: 'La date des courriers est invalide.' });
  }
  if (s.p_aud && !isValidIsoDate(s.p_aud)) {
    errors.push({ field: 'p_aud', message: "La date d'audience par défaut est invalide." });
  }
  const nVal = Number(s.p_n);
  if (!Number.isInteger(nVal) || nVal < 1) {
    errors.push({ field: 'p_n', message: 'Le 1er n° de courrier doit être un entier ≥ 1.' });
  }
  const feVal = Number(s.p_fe);
  if (!Number.isInteger(feVal) || feVal < 1) {
    errors.push({ field: 'p_fe', message: 'Le 1er n° de fiche doit être un entier ≥ 1.' });
  }
  const dlVal = Number(s.p_dl);
  if (!Number.isFinite(dlVal) || dlVal < 0) {
    errors.push({ field: 'p_dl', message: 'Le délai (heures) doit être ≥ 0.' });
  }
  if (String(s.p_dom || '').trim() !== '') {
    const domVal = parseMt(s.p_dom);
    if (Number.isNaN(domVal) || domVal < 0) {
      errors.push({
        field: 'p_dom',
        message: 'Les dommages-intérêts doivent être un nombre positif ou laissés vides.',
      });
    }
  }

  return {
    valid: errors.length === 0,
    errors,
  };
}

export function validateClientField(fieldKey, value) {
  const val = String(value == null ? '' : value).trim();
  if (!val) return '';

  if (fieldKey === 'dr' || fieldKey === 'aud') {
    if (!isValidFrDate(val)) {
      return 'Format attendu : jj/mm/aaaa (date calendaire valide).';
    }
  } else if (fieldKey === 'gen' || fieldKey === 'dep' || fieldKey === 'app') {
    if (!isValidIsoDate(val)) {
      return 'Date invalide.';
    }
  } else if (fieldKey === 'rec' || fieldKey === 'dom') {
    const n = parseMt(val);
    if (Number.isNaN(n) || n < 0) {
      return 'Saisissez un montant numérique ≥ 0.';
    }
  }
  return '';
}

export function validateInvoiceEntry({ n, d, m }) {
  const errors = {};
  if (!String(n || '').trim()) {
    errors.n = 'N° facture requis.';
  }
  const dStr = String(d || '').trim();
  if (dStr && !isValidFrDate(dStr)) {
    errors.d = 'Date invalide (jj/mm/aaaa).';
  }
  const parsed = parseMt(m);
  if (Number.isNaN(parsed)) {
    errors.m = 'Montant numérique invalide.';
  }
  return {
    valid: Object.keys(errors).length === 0,
    errors,
    normalizedAmount: Number.isNaN(parsed) ? 0 : parsed,
  };
}

/**
 * Evaluates readiness before previewing or generating .docx dossiers.
 */
export function evaluateGenerationReadiness({ selectedClients, docTypes, settings }) {
  const activeTypes = (docTypes || []).filter((d) => d.enabled);
  const missingTemplates = activeTypes.filter((d) => !d.templateBase64);
  const unmappedPlaceholders = [];

  for (const dt of activeTypes) {
    const missing = (dt.placeholders || [])
      .map((p) => p.token)
      .filter((tok) => !dt.mappings || !dt.mappings[tok]);
    if (missing.length) {
      unmappedPlaceholders.push({
        docTypeId: dt.id,
        label: dt.label,
        tokens: missing,
      });
    }
  }

  const settingsValidation = validateSettings(settings);
  const missingAddressCount = (selectedClients || []).filter((c) => !c.adr).length;
  const missingMeterCount = (selectedClients || []).filter((c) => !c.elec && !c.gaz).length;

  const canGenerate =
    (selectedClients || []).length > 0 &&
    activeTypes.length > 0 &&
    missingTemplates.length === 0 &&
    settingsValidation.valid;

  return {
    canGenerate,
    selectedCount: (selectedClients || []).length,
    activeCount: activeTypes.length,
    missingTemplates,
    unmappedPlaceholders,
    settingsErrors: settingsValidation.errors,
    missingAddressCount,
    missingMeterCount,
  };
}
