/**
 * Pure formatting, normalization, escaping, and date/number parsing utilities.
 * Zero external dependencies; safe for Node (node:test) and all modern browsers.
 */

export const CLIENT_FIELDS = [
  ['nom', 'Nom / Raison sociale', 'text'],
  ['adr', 'Adresse', 'text'],
  ['dr', 'Date de résiliation (jj/mm/aaaa)', 'frdate'],
  ['elec', 'Compteur élec', 'text'],
  ['gaz', 'Compteur gaz', 'text'],
  ['brtE', 'BRT élec', 'text'],
  ['brtG', 'BRT gaz', 'text'],
  ['ctr', 'CTR', 'text'],
  ['aff', "N° d'affaire", 'text'],
  ['aud', 'Audience (jj/mm/aaaa)', 'frdate'],
  ['dom', 'Dommages-intérêts demandés (DA)', 'amount'],
  ['gen', 'Date de génération', 'date'],
  ['dep', 'Date de dépôt', 'date'],
  ['app', "Date d'apurement", 'date'],
  ['rec', 'Montant recouvré (DA)', 'number'],
];

export const CLIENT_FIELD_KEYS = CLIENT_FIELDS.map(([k]) => k);

export const CATEGORIES_CREANCE = [
  { code: '0', label: 'À préciser / non défini' },
  { code: '1', label: '1 · Primes fixes BT/BP-HTA/MP' },
  { code: '2', label: '2 · Créances contentieuses' },
  { code: '3', label: '3 · Sociétés dissoutes' },
  { code: '4', label: '4 · Chèques et traites impayés' },
  { code: '5', label: '5 · Créances HTB/HP' },
  { code: '6', label: '6 · Autres' },
];

export function norm(s) {
  return String(s == null ? '' : s)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .trim();
}

export function escapeHtml(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export function escapeXml(s) {
  return String(s == null ? '' : s)
    // Strip XML 1.0 invalid control characters while keeping \t \n \r
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

export function unescapeXml(s) {
  return String(s == null ? '' : s)
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, dec) => String.fromCodePoint(Number(dec)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&amp;/g, '&');
}

export function cleanName(s) {
  const str = String(s == null ? '' : s).trim();
  const tokens = str.split(/\s+/);
  if (tokens.length > 3 && tokens.filter((x) => x.length === 1).length / tokens.length > 0.6) {
    return str.replace(/\s{3,}/g, '|').replace(/\s/g, '').replace(/\|/g, ' ');
  }
  return str;
}

export function pad2(n) {
  return String(n).padStart(2, '0');
}

export function isValidCalendarDate(day, month, year) {
  if (!Number.isInteger(day) || !Number.isInteger(month) || !Number.isInteger(year)) return false;
  if (year < 1900 || year > 2100 || month < 1 || month > 12 || day < 1 || day > 31) return false;
  const d = new Date(Date.UTC(year, month - 1, day));
  return d.getUTCFullYear() === year && d.getUTCMonth() === month - 1 && d.getUTCDate() === day;
}

export function isValidFrDate(s) {
  const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(String(s || '').trim());
  if (!m) return false;
  return isValidCalendarDate(Number(m[1]), Number(m[2]), Number(m[3]));
}

export function isValidIsoDate(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || '').trim());
  if (!m) return false;
  return isValidCalendarDate(Number(m[3]), Number(m[2]), Number(m[1]));
}

export function isoToFr(s) {
  if (!s) return '';
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s).trim());
  return m ? `${m[3]}/${m[2]}/${m[1]}` : String(s);
}

export function frToIso(s) {
  if (!s) return '';
  const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(String(s).trim());
  return m ? `${m[3]}-${m[2]}-${m[1]}` : '';
}

export function toIsoDate(d) {
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

export function parseIsoDate(s) {
  if (!isValidIsoDate(s)) return null;
  const [y, m, d] = s.split('-').map(Number);
  return new Date(y, m - 1, d);
}

/**
 * Parses Excel date serials, Date objects, ISO strings, and dd/mm/yyyy strings.
 * Preserves compatibility with original fd() while validating calendar correctness.
 */
export function fd(v) {
  if (v instanceof Date && !Number.isNaN(v.getTime())) {
    const y = v.getFullYear();
    const m = v.getMonth() + 1;
    const d = v.getDate();
    if (!isValidCalendarDate(d, m, y)) return '';
    return `${pad2(d)}/${pad2(m)}/${y}`;
  }
  if (typeof v === 'number' && Number.isFinite(v) && v > 1 && v < 100000) {
    // Excel epoch (with 1900 leap-year bug compensated via 1899-12-30)
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 864e5);
    if (!Number.isNaN(d.getTime())) {
      const dd = d.getUTCDate();
      const mm = d.getUTCMonth() + 1;
      const yyyy = d.getUTCFullYear();
      if (isValidCalendarDate(dd, mm, yyyy)) {
        return `${pad2(dd)}/${pad2(mm)}/${yyyy}`;
      }
    }
  }
  if (v == null || v === '') return '';
  const s = String(v).trim();
  if (!s || /^#?N\/?A$/i.test(s) || /^nan$/i.test(s) || /^none$/i.test(s) || /^null$/i.test(s)) return '';

  const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s].*)?$/.exec(s);
  if (iso) {
    const y = Number(iso[1]);
    const mo = Number(iso[2]);
    const da = Number(iso[3]);
    if (isValidCalendarDate(da, mo, y)) return `${pad2(da)}/${pad2(mo)}/${y}`;
    return s;
  }

  const fr = /^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/.exec(s);
  if (fr) {
    const da = Number(fr[1]);
    const mo = Number(fr[2]);
    const yrStr = fr[3].length === 2 ? `20${fr[3]}` : fr[3];
    const yr = Number(yrStr);
    if (isValidCalendarDate(da, mo, yr)) return `${pad2(da)}/${pad2(mo)}/${yr}`;
    return s;
  }
  return s;
}

/**
 * Parses numeric amounts robustly (spaces, NBSP, narrow NBSP, French comma, grouped thousands).
 * Returns NaN for malformed non-numeric text so callers can flag validation warnings.
 */
export function parseMt(v) {
  if (typeof v === 'number') return Number.isFinite(v) ? v : NaN;
  if (v == null) return NaN;
  let s = String(v).trim().replace(/[\s\u00a0\u202f]/g, '');
  if (!s) return NaN;
  // Remove currency suffixes like DA / DZD if present
  s = s.replace(/(?:da|dzd)$/i, '');
  // Handle European 1.234,56 vs US 1,234.56 vs plain 1234,56
  if (/^-?\d{1,3}(\.\d{3})+,\d+$/.test(s)) {
    s = s.replace(/\./g, '').replace(',', '.');
  } else if (/^-?\d{1,3}(,\d{3})+\.\d+$/.test(s)) {
    s = s.replace(/,/g, '');
  } else if (s.includes(',') && !s.includes('.')) {
    s = s.replace(',', '.');
  } else if ((s.match(/\./g) || []).length > 1) {
    s = s.replace(/\./g, '');
  }
  if (!/^-?(?:\d+\.?\d*|\.\d+)$/.test(s)) return NaN;
  const n = Number(s);
  return Number.isFinite(n) ? n : NaN;
}

export function money(n) {
  const num = Number(n);
  if (!Number.isFinite(num)) return '0,00';
  return num.toLocaleString('fr-FR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

export function moneyPlain(n) {
  const num = Number(n);
  if (!Number.isFinite(num)) return '0,00';
  // Replace narrow no-break spaces with normal spaces so MS Word & previews render reliably across fonts
  return money(num).replace(/[\u202f\u00a0]/g, ' ');
}

export function frDateSortKey(s) {
  const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(String(s || '').trim());
  return m ? `${m[3]}${m[2]}${m[1]}` : String(s || '');
}

export function clientTotal(o) {
  if (!o || !Array.isArray(o.fa)) return 0;
  return o.fa.reduce((sum, f) => sum + (Number(f.m) || 0), 0);
}

export function clientDone(o) {
  return Boolean(o && o.adr && (o.elec || o.gaz));
}

export function sanitizeFileName(s, fallback = 'document') {
  const cleaned = String(s == null ? '' : s)
    .replace(/[\\/:*?"<>|\x00-\x1f]/g, '_')
    .replace(/\s+/g, '_')
    .replace(/^_+|_+$/g, '');
  return (cleaned || fallback).slice(0, 64);
}
