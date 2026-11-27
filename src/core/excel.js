/**
 * Excel schema definitions and strict parsing logic.
 * Strictly preserves compatibility with original wbC (créances) and wbK (contrats / fiches de dépose) schemas.
 */
import { cleanName, CLIENT_FIELD_KEYS, clientTotal, fd, frDateSortKey, isValidFrDate, norm, parseMt } from './format.js';

export const EXCEL_SCHEMAS = {
  wbC: [
    ['nf', 'N° facture', /n.?\s*fact|num.*fact|^facture|n°\s*facture/, /date|statut|agence/],
    ['code', 'Code client', /code.*cl|cod.*cli|^code$|code client/],
    ['nom', 'Client', /^client$|^nom|intitule|intitulé/],
    ['ref', 'Référence', /^ref|refer|référence|reference/],
    ['date', 'Date facture', /date.*fact|date facturation/],
    ['mt', 'Montant', /montant|solde/],
    ['dr', 'Date résiliation', /date.*resil|date résiliation|date resiliation/],
  ],
  wbK: [
    ['key', 'Clé (code, réf. ou nom)', /^code$|code.*cl|cod.*cli|^ref|refer|référence|^nom|abonné|abonne|intitule/],
    ['adr', 'Adresse', /adr|عنوان|localit/],
    ['elec', 'Compteur élec', /(compt|cpt|meter|عداد).*(el|كهر)|cr\s*elec|elec/],
    ['gaz', 'Compteur gaz', /(compt|cpt|meter|عداد).*gaz|cr\s*gaz|gaz|gas/],
    ['cpt', 'N° compteur (unique)', /compteur|cpt|meter|عداد|designation|désignation/],
    ['en', 'Énergie (si compteur unique)', /energ|type|produit|طاقة/],
    ['dr', 'Date résiliation / dépose', /date.*(resil|dépose|depose|résil)/],
    ['nom', 'Nom (si clé ≠ nom)', /^nom|abonné|abonne|client|intitule|intitulé/],
  ],
};

export function autoPickSheet(wb, xlsxLib) {
  const names = wb?.SheetNames || [];
  if (!names.length) return '';
  let best = names[0];
  let maxRow = -1;
  for (const name of names) {
    try {
      const ref = wb.Sheets[name]?.['!ref'] || 'A1';
      const endRow = xlsxLib.utils.decode_range(ref).e.r;
      if (endRow > maxRow) {
        maxRow = endRow;
        best = name;
      }
    } catch (_) {
      // ignore invalid range
    }
  }
  return best;
}

export function extractSheetRows(wb, sheetName, xlsxLib) {
  const sh = wb?.Sheets?.[sheetName];
  if (!sh) return [];
  return xlsxLib.utils.sheet_to_json(sh, {
    header: 1,
    defval: '',
    raw: true,
    blankrows: false,
  });
}

export function autoMapColumns(headers, schemaKey) {
  const schema = EXCEL_SCHEMAS[schemaKey] || [];
  const normHeaders = headers.map((h) => norm(String(h == null ? '' : h)));
  const map = {};
  for (const [fieldKey, , includeRe, excludeRe] of schema) {
    const idx = normHeaders.findIndex(
      (h) => includeRe.test(h) && !(excludeRe && excludeRe.test(h))
    );
    map[fieldKey] = idx;
  }
  return map;
}

/**
 * Parses rows from wbC (Créances clients résiliés) preserving strict compatibility
 * with original grouping, sorting, and edit-preservation behavior while surfacing validation issues.
 */
export function importCreancesRows(dataRows, mapping, existingMap = new Map()) {
  if (!mapping || mapping.code < 0 || mapping.mt < 0) {
    return {
      ok: false,
      error: 'Indiquez au moins les colonnes Code client et Montant.',
      clients: existingMap,
      stats: null,
    };
  }
  if (!Array.isArray(dataRows) || !dataRows.length) {
    return {
      ok: false,
      error: 'Aucune ligne de données trouvée dans cet onglet.',
      clients: existingMap,
      stats: null,
    };
  }

  const next = new Map();
  let invoiceCount = 0;
  let skippedEmptyCode = 0;
  const invalidAmounts = [];
  const invalidDates = [];

  dataRows.forEach((row, idx) => {
    const excelRowNum = idx + 2;
    const rawCode = row?.[mapping.code];
    const code = String(rawCode == null ? '' : rawCode).trim();
    if (!code || code === 'undefined' || code === 'null') {
      skippedEmptyCode++;
      return;
    }

    let client = next.get(code);
    if (!client) {
      const prev = existingMap.get(code) || {};
      client = {
        code,
        nom: prev.nom || cleanName(mapping.nom >= 0 ? row[mapping.nom] : ''),
        ref: mapping.ref >= 0 ? String(row[mapping.ref] == null ? '' : row[mapping.ref]).trim() : '',
        fa: [],
        sel: prev.sel !== false,
      };
      for (const fk of CLIENT_FIELD_KEYS) {
        if (fk === 'nom') continue;
        client[fk] = prev[fk] || '';
      }
      next.set(code, client);
    }

    if (!client.dr && mapping.dr >= 0) {
      const d = fd(row[mapping.dr]);
      if (d) {
        if (!isValidFrDate(d)) {
          invalidDates.push({ row: excelRowNum, code, field: 'Date résiliation', value: String(row[mapping.dr]) });
        }
        client.dr = d;
      }
    }

    const rawInvDate = mapping.date >= 0 ? row[mapping.date] : '';
    const invDate = mapping.date >= 0 ? fd(rawInvDate) : '';
    if (invDate && !isValidFrDate(invDate)) {
      invalidDates.push({ row: excelRowNum, code, field: 'Date facture', value: String(rawInvDate) });
    }

    const rawMt = row[mapping.mt];
    const parsedMt = parseMt(rawMt);
    let finalMt = 0;
    if (Number.isNaN(parsedMt)) {
      invalidAmounts.push({ row: excelRowNum, code, value: String(rawMt == null ? '' : rawMt) });
    } else {
      finalMt = parsedMt;
    }

    client.fa.push({
      n: mapping.nf >= 0 ? String(row[mapping.nf] == null ? '' : row[mapping.nf]).trim() : '',
      d: invDate,
      m: finalMt,
    });
    invoiceCount++;
  });

  if (next.size === 0) {
    return {
      ok: false,
      error: 'Aucun code client valide trouvé dans les lignes importées.',
      clients: existingMap,
      stats: null,
    };
  }

  next.forEach((o) => {
    o.fa.sort((a, b) => frDateSortKey(a.d).localeCompare(frDateSortKey(b.d)));
  });

  const sorted = new Map([...next].sort((x, y) => clientTotal(y[1]) - clientTotal(x[1])));

  return {
    ok: true,
    error: '',
    clients: sorted,
    stats: {
      clients: sorted.size,
      invoices: invoiceCount,
      skippedEmptyCode,
      invalidAmounts,
      invalidDates,
    },
  };
}

/**
 * Merges wbK (Contrats / Fiches de dépose) data into loaded clients.
 * Preserves key matching by code, ref, or normalized nom while surfacing ambiguous name matches.
 */
export function importContratsRows(dataRows, mapping, clientsMap) {
  if (!mapping || mapping.key < 0) {
    return { ok: false, error: 'Indiquez la colonne clé.', stats: null };
  }
  if (!clientsMap || clientsMap.size === 0) {
    return { ok: false, error: 'Chargez d’abord le fichier des créances.', stats: null };
  }
  if (!Array.isArray(dataRows) || !dataRows.length) {
    return { ok: false, error: 'Aucune ligne trouvée dans cet onglet.', stats: null };
  }

  const idx = new Map();
  const idxNom = new Map();
  clientsMap.forEach((o) => {
    idx.set(o.code, o);
    if (o.ref) idx.set(o.ref, o);
    const nn = norm(o.nom);
    if (nn) {
      if (!idxNom.has(nn)) idxNom.set(nn, []);
      idxNom.get(nn).push(o);
    }
  });

  const acc = new Map();
  const hit = new Set();
  const unmatchedKeys = [];
  const ambiguousMatches = [];
  let drUpdated = 0;

  const addVal = (client, field, val) => {
    const cleaned = String(val == null ? '' : val).trim();
    if (!cleaned || /^nan$/i.test(cleaned) || /^null$/i.test(cleaned)) return false;
    const bag = acc.get(client) || {};
    if (!bag[field]) bag[field] = new Set();
    bag[field].add(cleaned);
    acc.set(client, bag);
    return true;
  };

  dataRows.forEach((row, rowIdx) => {
    const keyVal = String(row?.[mapping.key] == null ? '' : row[mapping.key]).trim();
    if (!keyVal) return;

    let client = idx.get(keyVal);
    if (!client) {
      const cands = idxNom.get(norm(keyVal)) || [];
      if (cands.length === 1) {
        client = cands[0];
      } else if (cands.length > 1) {
        client = cands[0];
        ambiguousMatches.push({ row: rowIdx + 2, key: keyVal, count: cands.length });
      }
    }

    if (!client) {
      unmatchedKeys.push(keyVal);
      return;
    }

    let touched = false;
    if (mapping.adr >= 0 && addVal(client, 'adr', row[mapping.adr])) touched = true;
    if (mapping.elec >= 0 && addVal(client, 'elec', row[mapping.elec])) touched = true;
    if (mapping.gaz >= 0 && addVal(client, 'gaz', row[mapping.gaz])) touched = true;
    if (mapping.cpt >= 0) {
      const enVal = mapping.en >= 0 ? norm(String(row[mapping.en] == null ? '' : row[mapping.en])) : '';
      const target = /gaz|gas|غاز/.test(enVal) ? 'gaz' : 'elec';
      if (addVal(client, target, row[mapping.cpt])) touched = true;
    }
    if (mapping.dr >= 0 && !client.dr) {
      const d = fd(row[mapping.dr]);
      if (d && isValidFrDate(d)) {
        client.dr = d;
        drUpdated++;
        touched = true;
      }
    }
    if (touched) hit.add(client);
  });

  acc.forEach((bag, client) => {
    Object.keys(bag).forEach((field) => {
      client[field] = [...bag[field]].join(' / ');
    });
  });

  return {
    ok: true,
    error: '',
    stats: {
      updatedClients: hit.size,
      totalClients: clientsMap.size,
      unmatchedCount: unmatchedKeys.length,
      ambiguousCount: ambiguousMatches.length,
      drUpdated,
    },
  };
}
