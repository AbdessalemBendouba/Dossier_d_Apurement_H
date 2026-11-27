/**
 * File-based MS Word (.docx) placeholder discovery, mapping, repeating table rows,
 * and document population engine. Zero external dependencies (uses global/passed JSZip + xml.js).
 */
import {
  CATEGORIES_CREANCE,
  clientTotal,
  escapeXml,
  frDateSortKey,
  isoToFr,
  moneyPlain,
  norm,
  toIsoDate,
} from './format.js';
import {
  cloneXmlNode,
  findDescendants,
  findDirectChild,
  localName,
  parseXml,
  serializeXml,
} from './xml.js';

export const DATA_FIELDS = [
  // Client
  { key: 'client.code', label: 'Client · Code client', group: 'Client' },
  { key: 'client.nom', label: 'Client · Nom / Raison sociale', group: 'Client' },
  { key: 'client.ref', label: 'Client · Référence', group: 'Client' },
  { key: 'client.adr', label: 'Client · Adresse', group: 'Client' },
  { key: 'client.dr', label: 'Client · Date de résiliation', group: 'Client' },
  { key: 'client.elec', label: 'Client · Compteur électricité', group: 'Client' },
  { key: 'client.gaz', label: 'Client · Compteur gaz', group: 'Client' },
  { key: 'client.compteurs', label: 'Client · Compteurs combinés (Élec / Gaz)', group: 'Client' },
  { key: 'client.energie', label: 'Client · Type d’énergie', group: 'Client' },
  { key: 'client.brtE', label: 'Client · BRT Électricité', group: 'Client' },
  { key: 'client.brtG', label: 'Client · BRT Gaz', group: 'Client' },
  { key: 'client.ctr', label: 'Client · N° Contrat (CTR)', group: 'Client' },
  { key: 'client.aff', label: 'Procédure · N° d’affaire (client ou défaut)', group: 'Procédure' },
  { key: 'client.aud', label: 'Procédure · Date d’audience (client ou défaut)', group: 'Procédure' },
  { key: 'client.dom', label: 'Procédure · Dommages-intérêts (DA)', group: 'Procédure' },
  { key: 'client.gen', label: 'Suivi · Date de génération', group: 'Suivi' },
  { key: 'client.dep', label: 'Suivi · Date de dépôt', group: 'Suivi' },
  { key: 'client.app', label: 'Suivi · Date d’apurement', group: 'Suivi' },
  { key: 'client.rec', label: 'Suivi · Montant recouvré (DA)', group: 'Suivi' },

  // Créance & agrégats
  { key: 'creance.nbFactures', label: 'Créance · Nombre de factures', group: 'Créance' },
  { key: 'creance.montantTotal', label: 'Créance · Montant total formaté (DA)', group: 'Créance' },
  { key: 'creance.montantTotalBrut', label: 'Créance · Montant total numérique brut', group: 'Créance' },
  { key: 'creance.periodeDebut', label: 'Créance · Date 1ère facture', group: 'Créance' },
  { key: 'creance.periodeFin', label: 'Créance · Date dernière facture', group: 'Créance' },
  { key: 'creance.listeFactures', label: 'Créance · Liste texte des factures', group: 'Créance' },

  // Ligne facture (tableau répétable)
  { key: 'facture.index', label: 'Ligne facture (tableau) · N° d’ordre', group: 'Facture (tableau)' },
  { key: 'facture.numero', label: 'Ligne facture (tableau) · N° de facture', group: 'Facture (tableau)' },
  { key: 'facture.date', label: 'Ligne facture (tableau) · Date', group: 'Facture (tableau)' },
  { key: 'facture.montant', label: 'Ligne facture (tableau) · Montant formaté (DA)', group: 'Facture (tableau)' },
  { key: 'facture.montantBrut', label: 'Ligne facture (tableau) · Montant brut', group: 'Facture (tableau)' },

  // Paramètres dossier
  { key: 'dossier.dateCourrier', label: 'Dossier · Date des courriers', group: 'Dossier' },
  { key: 'dossier.numeroCourrier', label: 'Dossier · N° courrier complet (préfixe/N/année)', group: 'Dossier' },
  { key: 'dossier.numeroSequence', label: 'Dossier · N° séquentiel du courrier', group: 'Dossier' },
  { key: 'dossier.numeroFiche', label: 'Dossier · N° séquentiel de fiche', group: 'Dossier' },
  { key: 'dossier.prefixe', label: 'Dossier · Préfixe courrier', group: 'Dossier' },
  { key: 'dossier.annee', label: 'Dossier · Année', group: 'Dossier' },
  { key: 'dossier.delai', label: 'Dossier · Délai (heures)', group: 'Dossier' },
  { key: 'dossier.directeur', label: 'Dossier · Directeur', group: 'Dossier' },
  { key: 'dossier.mandataire', label: 'Dossier · Mandataire', group: 'Dossier' },
  { key: 'dossier.agence', label: 'Dossier · Agence', group: 'Dossier' },
  { key: 'dossier.categorieCode', label: 'Dossier · Code catégorie créance', group: 'Dossier' },
  { key: 'dossier.categorieLibelle', label: 'Dossier · Libellé catégorie créance', group: 'Dossier' },
  { key: 'dossier.entete', label: 'Dossier · En-tête (multi-lignes)', group: 'Dossier' },
  { key: 'dossier.dateJour', label: 'Dossier · Date du jour', group: 'Dossier' },
];

export const DATA_FIELD_MAP = new Map(DATA_FIELDS.map((f) => [f.key, f]));

const XML_PART_RE = /^word\/(document|header\d+|footer\d+|footnotes|endnotes)\.xml$/i;
const PLACEHOLDER_TOKEN_RE = /\{\{\s*([^{}]+?)\s*\}\}|«\s*([^«»]+?)\s*»|\$\{\s*([^{}]+?)\s*\}/g;
const LOOP_START_RE = /^#\s*(factures|invoices|lignes)\s*$/i;
const LOOP_END_RE = /^\/\s*(factures|invoices|lignes)\s*$/i;

export function isLoopControlToken(rawName) {
  const name = String(rawName || '').trim();
  return LOOP_START_RE.test(name) || LOOP_END_RE.test(name);
}

export function isInvoiceFieldKey(fieldKey) {
  return typeof fieldKey === 'string' && fieldKey.startsWith('facture.');
}

/**
 * Matches a placeholder token name to the most likely built-in data field.
 */
export function suggestFieldForPlaceholder(rawName) {
  const clean = norm(String(rawName || '').replace(/[\.\-_:/]+/g, ' '));
  const raw = String(rawName || '').trim();
  if (!clean && !raw) return '';

  // Exact field key match (e.g. {{client.nom}} or {{facture.numero}})
  if (DATA_FIELD_MAP.has(raw)) return raw;
  const dotted = raw.replace(/\s+/g, '');
  if (DATA_FIELD_MAP.has(dotted)) return dotted;

  const rules = [
    // Facture row items (check before generic client/date/montant!)
    [/^(facture|inv|ligne|quittance).*(index|ordre|rang|seq|num_ligne)/, 'facture.index'],
    [/^(facture|inv|quittance).*(num|no|n\b|numero|code|ref)|^(n_facture|num_facture|numero_facture)$|رقم\s*الفاتورة/, 'facture.numero'],
    [/^(facture|inv|quittance).*(date|periode)|^(date_facture|periode_facture)$|تاريخ\s*الفاتورة/, 'facture.date'],
    [/^(facture|inv|quittance).*(montant|solde|prix).*brut/, 'facture.montantBrut'],
    [/^(facture|inv|quittance).*(montant|solde|prix)|^(montant_facture)$|مبلغ\s*الفاتورة/, 'facture.montant'],

    // Client fields
    [/^(code_client|codecl|codcli|client_code|code)$|رمز\s*الزبون/, 'client.code'],
    [/^(nom|client|nom_client|raison_sociale|abonne|client_nom|nom_prenom)$|الاسم|الزبون|السيد/, 'client.nom'],
    [/^(ref|reference|reference_client|ref_client)$|المرجع/, 'client.ref'],
    [/^(adr|adresse|adresse_client|domicile)$|العنوان|الساكن/, 'client.adr'],
    [/^(dr|date_resil|date_resiliation|resiliation|date_depose)$/, 'client.dr'],
    [/^(elec|compteur_elec|cpt_elec|n_compteur_elec|numero_compteur_elec)$|عداد\s*الكهرباء/, 'client.elec'],
    [/^(gaz|compteur_gaz|cpt_gaz|n_compteur_gaz|numero_compteur_gaz)$|عداد\s*الغاز/, 'client.gaz'],
    [/^(compteur|compteurs|cpt|n_compteur|numero_compteur)$|رقم\s*العداد/, 'client.compteurs'],
    [/^(energie|type_energie)$/, 'client.energie'],
    [/^brt.*el|brte$/, 'client.brtE'],
    [/^brt.*gaz|brtg$/, 'client.brtG'],
    [/^(ctr|contrat|n_contrat|numero_contrat)$/, 'client.ctr'],
    [/^(aff|affaire|n_affaire|num_affaire|numero_affaire)$|قضية/, 'client.aff'],
    [/^(aud|audience|date_audience)$|جلسة/, 'client.aud'],
    [/^(dom|dommages|dommages_interets)$/, 'client.dom'],
    [/^(date_gen|date_generation)$/, 'client.gen'],
    [/^(date_dep|date_depot)$/, 'client.dep'],
    [/^(date_app|date_apurement|date_appurement)$/, 'client.app'],
    [/^(rec|recouvre|montant_recouvre)$/, 'client.rec'],

    // Créance aggregates
    [/^(nb_factures|nombre_factures|nb_quittances|n_factures|total_factures)$|عدد\s*الفواتير/, 'creance.nbFactures'],
    [/^(montant_total_brut|total_brut)$/, 'creance.montantTotalBrut'],
    [/^(montant_total|total|montant|creance|montant_creance|montant_global|total_da)$|المبلغ\s*الاجمالي|المبلغ/, 'creance.montantTotal'],
    [/^(periode_debut|date_debut|premiere_facture)$/, 'creance.periodeDebut'],
    [/^(periode_fin|date_fin|derniere_facture)$/, 'creance.periodeFin'],
    [/^(factures_liste|liste_factures|detail_factures)$/, 'creance.listeFactures'],

    // Dossier parameters
    [/^(date_courrier|date_doc|date_document|date_envoi|date)$|التاريخ/, 'dossier.dateCourrier'],
    [/^(num_courrier|numero_courrier|n_courrier|num_doc|numero_dossier)$|الرقم/, 'dossier.numeroCourrier'],
    [/^(numero_seq|num_seq|seq_courrier)$/, 'dossier.numeroSequence'],
    [/^(num_fiche|numero_fiche|n_fiche)$/, 'dossier.numeroFiche'],
    [/^(prefixe|pre)$/, 'dossier.prefixe'],
    [/^(annee|an)$/, 'dossier.annee'],
    [/^(delai|dl)$/, 'dossier.delai'],
    [/^(directeur|dir)$|المدير/, 'dossier.directeur'],
    [/^(mandataire|man)$/, 'dossier.mandataire'],
    [/^(agence|agc)$|الوكالة/, 'dossier.agence'],
    [/^(categorie_code|cat_code)$/, 'dossier.categorieCode'],
    [/^(categorie|categorie_libelle|cat_libelle)$/, 'dossier.categorieLibelle'],
    [/^(entete|en_tete|header)$/, 'dossier.entete'],
    [/^(date_jour|aujourdhui|today)$/, 'dossier.dateJour'],
  ];

  for (const [re, fieldKey] of rules) {
    if (re.test(clean) || re.test(raw)) return fieldKey;
  }
  return '';
}

/**
 * Extracts text segments from all direct/inline <w:r> nodes in a <w:p> without crossing into nested <w:p> (e.g. textboxes).
 */
function collectParagraphSegments(pNode) {
  const segments = [];
  let offset = 0;

  function walkRun(runNode) {
    for (const ch of runNode.children || []) {
      if (ch.type !== 'element') continue;
      const ln = localName(ch.name);
      if (ln === 't') {
        const textNode = findOrCreateTextChild(ch);
        const val = textNode.value || '';
        segments.push({
          runNode,
          tNode: ch,
          textNode,
          text: val,
          start: offset,
          end: offset + val.length,
        });
        offset += val.length;
      } else if (ln === 'tab') {
        segments.push({ runNode, tNode: null, textNode: null, text: '\t', start: offset, end: offset + 1 });
        offset += 1;
      }
    }
  }

  function walkParagraph(node) {
    for (const ch of node.children || []) {
      if (ch.type !== 'element') continue;
      const ln = localName(ch.name);
      if (ln === 'p' || ln === 'txbxContent' || ln === 'del') {
        continue; // don't merge nested paragraphs or deleted tracked changes
      }
      if (ln === 'r') {
        walkRun(ch);
      } else {
        walkParagraph(ch);
      }
    }
  }

  walkParagraph(pNode);
  return {
    segments,
    fullText: segments.map((s) => s.text).join(''),
  };
}

function findOrCreateTextChild(tNode) {
  for (const ch of tNode.children || []) {
    if (ch.type === 'text') return ch;
  }
  const tn = { type: 'text', value: '' };
  tNode.children = [tn];
  return tn;
}

function setNodeTextValue(tNode, newVal) {
  tNode.children = [{ type: 'text', value: newVal }];
  if (/^\s|\s$/.test(newVal)) {
    tNode.attrs['xml:space'] = 'preserve';
  } else if (tNode.attrs['xml:space']) {
    delete tNode.attrs['xml:space'];
  }
}

function injectMultilineIntoTNode(runNode, tNode, newText) {
  if (!newText.includes('\n')) {
    setNodeTextValue(tNode, newText);
    return;
  }
  const lines = newText.split('\n');
  const idx = (runNode.children || []).indexOf(tNode);
  if (idx === -1) {
    setNodeTextValue(tNode, newText);
    return;
  }
  const replacementNodes = [];
  lines.forEach((line, i) => {
    if (i > 0) {
      replacementNodes.push({ type: 'element', name: 'w:br', attrs: {}, children: [] });
    }
    const cloneT = {
      type: 'element',
      name: tNode.name || 'w:t',
      attrs: {},
      children: [{ type: 'text', value: line }],
    };
    if (/^\s|\s$/.test(line)) cloneT.attrs['xml:space'] = 'preserve';
    replacementNodes.push(cloneT);
  });
  runNode.children.splice(idx, 1, ...replacementNodes);
}

/**
 * Replaces placeholder tokens inside a single <w:p> even when MS Word split them across multiple <w:r>/<w:t> runs.
 */
export function replacePlaceholdersInParagraph(pNode, resolver) {
  // We loop up to a safe cap in case single pass shifts segments (though backwards replacement keeps offsets intact!)
  const { segments, fullText } = collectParagraphSegments(pNode);
  if (!segments.length || !fullText) return 0;

  PLACEHOLDER_TOKEN_RE.lastIndex = 0;
  const matches = [];
  let m;
  while ((m = PLACEHOLDER_TOKEN_RE.exec(fullText)) !== null) {
    const tokenName = (m[1] ?? m[2] ?? m[3] ?? '').trim();
    if (!tokenName) continue;
    matches.push({
      start: m.index,
      end: m.index + m[0].length,
      raw: m[0],
      tokenName,
    });
  }
  if (!matches.length) return 0;

  // Replace from right to left so earlier segment offsets remain valid
  let replaced = 0;
  for (let mi = matches.length - 1; mi >= 0; mi--) {
    const match = matches[mi];
    const value = resolver(match.tokenName, match.raw);
    if (value == null) continue; // leave untouched when resolver returns null/undefined

    const firstIdx = segments.findIndex((s) => s.end > match.start && s.start <= match.start);
    const lastIdx = segments.findIndex((s) => s.end >= match.end && s.start < match.end);
    if (firstIdx === -1 || lastIdx === -1) continue;

    const firstSeg = segments[firstIdx];
    const lastSeg = segments[lastIdx];
    const prefix = firstSeg.text.slice(0, match.start - firstSeg.start);
    const suffix = lastSeg.text.slice(match.end - lastSeg.start);
    const replacementStr = String(value);

    // Update segment text records in memory first for any earlier overlapping reads
    for (let k = firstIdx + 1; k < lastIdx; k++) {
      segments[k].text = '';
      if (segments[k].tNode) setNodeTextValue(segments[k].tNode, '');
    }

    if (firstIdx === lastIdx) {
      const combined = prefix + replacementStr + suffix;
      firstSeg.text = combined;
      if (firstSeg.tNode) injectMultilineIntoTNode(firstSeg.runNode, firstSeg.tNode, combined);
    } else {
      const firstCombined = prefix + replacementStr;
      firstSeg.text = firstCombined;
      if (firstSeg.tNode) injectMultilineIntoTNode(firstSeg.runNode, firstSeg.tNode, firstCombined);

      lastSeg.text = suffix;
      if (lastSeg.tNode) setNodeTextValue(lastSeg.tNode, suffix);
    }
    replaced++;
  }

  return replaced;
}

/**
 * Discovers all placeholders across body, headers, footers, footnotes, and endnotes in a .docx JSZip.
 */
export async function extractPlaceholdersFromZip(zip) {
  const partNames = Object.keys(zip.files)
    .filter((name) => XML_PART_RE.test(name))
    .sort((a, b) => {
      if (a === 'word/document.xml') return -1;
      if (b === 'word/document.xml') return 1;
      return a.localeCompare(b);
    });

  const seen = new Map();
  let hasLoopMarker = false;

  for (const partName of partNames) {
    const xmlStr = await zip.file(partName).async('string');
    const doc = parseXml(xmlStr);

    // Identify paragraphs inside table rows so we can tag them
    const trNodes = findDescendants(doc, 'tr');
    const tableParaSet = new Set();
    for (const tr of trNodes) {
      for (const p of findDescendants(tr, 'p')) {
        tableParaSet.add(p);
      }
    }

    const paragraphs = findDescendants(doc, 'p');
    const location = partName.includes('header')
      ? 'En-tête'
      : partName.includes('footer')
      ? 'Pied de page'
      : 'Corps';

    for (const p of paragraphs) {
      const { fullText } = collectParagraphSegments(p);
      if (!fullText) continue;
      PLACEHOLDER_TOKEN_RE.lastIndex = 0;
      let m;
      while ((m = PLACEHOLDER_TOKEN_RE.exec(fullText)) !== null) {
        const token = (m[1] ?? m[2] ?? m[3] ?? '').trim();
        if (!token) continue;
        if (isLoopControlToken(token)) {
          hasLoopMarker = true;
          continue;
        }
        if (!seen.has(token)) {
          seen.set(token, {
            token,
            sampleRaw: m[0],
            location,
            inTable: tableParaSet.has(p),
            suggestedField: suggestFieldForPlaceholder(token),
          });
        }
      }
    }
  }

  return {
    placeholders: [...seen.values()],
    hasLoopMarker,
    partCount: partNames.length,
  };
}

/**
 * Evaluates a mapped field key against a client, dossier settings, index, and optional invoice row.
 */
export function resolveFieldValue(fieldKey, ctx) {
  const { client, settings, clientIndex = 0, invoice = null, invoiceIndex = 0, missingFallback = '' } = ctx;
  const o = client || {};
  const fa = Array.isArray(o.fa) ? o.fa : [];
  const total = clientTotal(o);
  const s = settings || {};

  const fallbackIfEmpty = (val) => {
    const str = val == null ? '' : String(val);
    return str === '' ? missingFallback : str;
  };

  if (typeof fieldKey === 'string' && fieldKey.startsWith('static:')) {
    return fieldKey.slice(7);
  }

  switch (fieldKey) {
    // Client
    case 'client.code':
      return fallbackIfEmpty(o.code || '');
    case 'client.nom':
      return fallbackIfEmpty(o.nom || '');
    case 'client.ref':
      return fallbackIfEmpty(o.ref || '');
    case 'client.adr':
      return fallbackIfEmpty(o.adr || '');
    case 'client.dr':
      return fallbackIfEmpty(o.dr || '');
    case 'client.elec':
      return fallbackIfEmpty(o.elec || '');
    case 'client.gaz':
      return fallbackIfEmpty(o.gaz || '');
    case 'client.compteurs': {
      const parts = [];
      if (o.elec) parts.push(`Élec: ${o.elec}`);
      if (o.gaz) parts.push(`Gaz: ${o.gaz}`);
      return fallbackIfEmpty(parts.join(' / '));
    }
    case 'client.energie': {
      if (o.elec && o.gaz) return 'Électricité & Gaz';
      if (o.elec) return 'Électricité';
      if (o.gaz) return 'Gaz';
      return fallbackIfEmpty('');
    }
    case 'client.brtE':
      return fallbackIfEmpty(o.brtE || '');
    case 'client.brtG':
      return fallbackIfEmpty(o.brtG || '');
    case 'client.ctr':
      return fallbackIfEmpty(o.ctr || '');
    case 'client.aff':
      return fallbackIfEmpty(o.aff || s.p_aff || '');
    case 'client.aud': {
      const audVal = o.aud || (s.p_aud ? isoToFr(s.p_aud) : '');
      return fallbackIfEmpty(audVal);
    }
    case 'client.dom': {
      const rawDom = String(o.dom || s.p_dom || '').trim();
      if (!rawDom) return missingFallback;
      const num = Number(rawDom.replace(/[\s\u00a0\u202f]/g, '').replace(',', '.'));
      return Number.isFinite(num) ? moneyPlain(num) : rawDom;
    }
    case 'client.gen':
      return fallbackIfEmpty(o.gen ? isoToFr(o.gen) : '');
    case 'client.dep':
      return fallbackIfEmpty(o.dep ? isoToFr(o.dep) : '');
    case 'client.app':
      return fallbackIfEmpty(o.app ? isoToFr(o.app) : '');
    case 'client.rec': {
      const val = o.rec !== undefined && o.rec !== '' ? moneyPlain(Number(o.rec) || 0) : '';
      return fallbackIfEmpty(val);
    }

    // Créance
    case 'creance.nbFactures':
      return String(fa.length);
    case 'creance.montantTotal':
      return moneyPlain(total);
    case 'creance.montantTotalBrut':
      return total.toFixed(2);
    case 'creance.periodeDebut': {
      if (!fa.length) return missingFallback;
      const sorted = [...fa].sort((a, b) => frDateSortKey(a.d).localeCompare(frDateSortKey(b.d)));
      return fallbackIfEmpty(sorted[0]?.d || '');
    }
    case 'creance.periodeFin': {
      if (!fa.length) return missingFallback;
      const sorted = [...fa].sort((a, b) => frDateSortKey(a.d).localeCompare(frDateSortKey(b.d)));
      return fallbackIfEmpty(sorted[sorted.length - 1]?.d || '');
    }
    case 'creance.listeFactures': {
      if (!fa.length) return missingFallback;
      return fa
        .map((f, idx) => `${idx + 1}. ${f.n || '—'} | ${f.d || '—'} | ${moneyPlain(f.m)} DA`)
        .join('\n');
    }

    // Invoice row
    case 'facture.index':
      return invoice ? String(invoiceIndex) : '';
    case 'facture.numero':
      return invoice ? String(invoice.n || '') : '';
    case 'facture.date':
      return invoice ? String(invoice.d || '') : '';
    case 'facture.montant':
      return invoice ? moneyPlain(invoice.m) : '';
    case 'facture.montantBrut':
      return invoice ? (Number(invoice.m) || 0).toFixed(2) : '';

    // Dossier parameters
    case 'dossier.dateCourrier':
      return fallbackIfEmpty(s.p_date ? isoToFr(s.p_date) : '');
    case 'dossier.numeroSequence': {
      const startN = parseInt(s.p_n, 10) || 1;
      return String(startN + clientIndex);
    }
    case 'dossier.numeroCourrier': {
      const startN = parseInt(s.p_n, 10) || 1;
      const seq = startN + clientIndex;
      const pre = String(s.p_pre || '').trim();
      const an = String(s.p_an || '').trim();
      return `${pre} /${seq}/ ${an}`.replace(/\s+/g, ' ').trim();
    }
    case 'dossier.numeroFiche': {
      const startFe = parseInt(s.p_fe, 10) || 1;
      return String(startFe + clientIndex);
    }
    case 'dossier.prefixe':
      return fallbackIfEmpty(s.p_pre || '');
    case 'dossier.annee':
      return fallbackIfEmpty(s.p_an || '');
    case 'dossier.delai':
      return fallbackIfEmpty(s.p_dl || '');
    case 'dossier.directeur':
      return fallbackIfEmpty(s.p_dir || '');
    case 'dossier.mandataire':
      return fallbackIfEmpty(s.p_man || '');
    case 'dossier.agence':
      return fallbackIfEmpty(s.p_agc || '');
    case 'dossier.categorieCode':
      return fallbackIfEmpty(s.p_cat || '0');
    case 'dossier.categorieLibelle': {
      const cat = CATEGORIES_CREANCE.find((c) => c.code === String(s.p_cat || '0'));
      return cat ? cat.label : '';
    }
    case 'dossier.entete':
      return fallbackIfEmpty(s.p_hd || '');
    case 'dossier.dateJour':
      return isoToFr(toIsoDate(new Date()));
    default:
      return null;
  }
}

function rowContainsInvoiceTemplate(trNode, mappings) {
  const paras = findDescendants(trNode, 'p');
  for (const p of paras) {
    const { fullText } = collectParagraphSegments(p);
    if (!fullText) continue;
    PLACEHOLDER_TOKEN_RE.lastIndex = 0;
    let m;
    while ((m = PLACEHOLDER_TOKEN_RE.exec(fullText)) !== null) {
      const token = (m[1] ?? m[2] ?? m[3] ?? '').trim();
      if (LOOP_START_RE.test(token)) return true;
      const mapped = mappings?.[token];
      if (isInvoiceFieldKey(mapped)) return true;
    }
  }
  return false;
}

function processTablesRecursively(node, mappings, ctxBase) {
  if (!node || !node.children) return;

  for (let idx = 0; idx < node.children.length; idx++) {
    const ch = node.children[idx];
    if (ch.type !== 'element') continue;

    if (localName(ch.name) === 'tbl') {
      const newChildren = [];
      for (const tblChild of ch.children || []) {
        if (tblChild.type === 'element' && localName(tblChild.name) === 'tr') {
          if (rowContainsInvoiceTemplate(tblChild, mappings)) {
            const invoices = Array.isArray(ctxBase.client?.fa) ? ctxBase.client.fa : [];
            const rowList = invoices.length ? invoices : [null];
            rowList.forEach((inv, invIdx) => {
              const rowClone = cloneXmlNode(tblChild);
              // Process any nested tables inside this cloned row first
              processTablesRecursively(rowClone, mappings, ctxBase);
              const rowCtx = { ...ctxBase, invoice: inv, invoiceIndex: invIdx + 1 };
              for (const p of findDescendants(rowClone, 'p')) {
                replacePlaceholdersInParagraph(p, (token) => {
                  if (isLoopControlToken(token)) return '';
                  const mapped = mappings?.[token];
                  if (!mapped) return null;
                  return resolveFieldValue(mapped, rowCtx);
                });
              }
              newChildren.push(rowClone);
            });
          } else {
            processTablesRecursively(tblChild, mappings, ctxBase);
            newChildren.push(tblChild);
          }
        } else {
          newChildren.push(tblChild);
        }
      }
      ch.children = newChildren;
    } else {
      processTablesRecursively(ch, mappings, ctxBase);
    }
  }
}

/**
 * Populates a .docx template (Uint8Array / ArrayBuffer / base64) for one client and returns a new JSZip instance.
 */
export async function fillDocxTemplate({
  templateBase64,
  JSZipLib,
  mappings = {},
  client,
  settings,
  clientIndex = 0,
  missingFallback = '',
}) {
  if (!templateBase64) throw new Error('Modèle Word (.docx) manquant.');
  if (!JSZipLib) throw new Error('Bibliothèque JSZip indisponible.');

  const zip = await JSZipLib.loadAsync(templateBase64, { base64: true });
  const partNames = Object.keys(zip.files).filter((name) => XML_PART_RE.test(name));
  if (!partNames.includes('word/document.xml')) {
    throw new Error('Archive .docx invalide : word/document.xml introuvable.');
  }

  const ctxBase = { client, settings, clientIndex, missingFallback };

  for (const partName of partNames) {
    const xmlStr = await zip.file(partName).async('string');
    const doc = parseXml(xmlStr);

    // 1. Expand repeating invoice rows in tables
    processTablesRecursively(doc, mappings, ctxBase);

    // 2. Replace remaining placeholders across all paragraphs (body, headers, footers, textboxes)
    const paragraphs = findDescendants(doc, 'p');
    for (const p of paragraphs) {
      replacePlaceholdersInParagraph(p, (token) => {
        if (isLoopControlToken(token)) return '';
        const mapped = mappings?.[token];
        if (!mapped) return null;
        return resolveFieldValue(mapped, ctxBase);
      });
    }

    zip.file(partName, serializeXml(doc));
  }

  return zip;
}

export async function generatePopulatedDocxBytes(options) {
  const zip = await fillDocxTemplate(options);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

export async function generatePopulatedDocxBlob(options) {
  const zip = await fillDocxTemplate(options);
  return zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
}

/**
 * Generates a valid, ready-to-edit starter .docx template (base64 + Uint8Array)
 * so users can inspect/customize a working template immediately or test drag-and-drop.
 */
export async function buildSampleDocxTemplate(presetKey, JSZipLib) {
  if (!JSZipLib) throw new Error('JSZip indisponible.');
  const zip = new JSZipLib();

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`
  );

  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
  );

  zip.file(
    'word/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Arial"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
</w:styles>`
  );

  const p = (text, opts = {}) => {
    const jc = opts.align ? `<w:jc w:val="${opts.align}"/>` : '';
    const bidi = opts.rtl ? '<w:bidi/>' : '';
    const b = opts.bold ? '<w:b/><w:bCs/>' : '';
    const sz = opts.size ? `<w:sz w:val="${opts.size}"/><w:szCs w:val="${opts.size}"/>` : '';
    const rtlRun = opts.rtl ? '<w:rtl/>' : '';
    const sp = opts.spaceAfter != null ? `<w:spacing w:after="${opts.spaceAfter}"/>` : '';
    return `<w:p><w:pPr>${bidi}${jc}${sp}</w:pPr><w:r><w:rPr>${b}${sz}${rtlRun}</w:rPr><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
  };

  const cell = (text, bold = false, width = 3000) =>
    `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="6" w:color="334155"/><w:left w:val="single" w:sz="6" w:color="334155"/><w:bottom w:val="single" w:sz="6" w:color="334155"/><w:right w:val="single" w:sz="6" w:color="334155"/></w:tcBorders></w:tcPr>${p(text, { bold, spaceAfter: 40 })}</w:tc>`;

  let bodyXml = '';
  if (presetKey === 'tableau_dettes') {
    bodyXml = [
      p('{{entete}}', { bold: true, spaceAfter: 120 }),
      p('TABLEAU RÉCAPITULATIF DES CRÉANCES', { align: 'center', bold: true, size: 28, spaceAfter: 180 }),
      p('N° Courrier : {{numero_courrier}}    |    Date : {{date_courrier}}', { spaceAfter: 120 }),
      p('Client : {{nom_client}} (Code : {{code_client}} · Réf : {{reference}})', { bold: true, spaceAfter: 60 }),
      p('Adresse : {{adresse}}', { spaceAfter: 60 }),
      p('Compteurs : {{compteurs}}    |    Résiliation : {{date_resiliation}}', { spaceAfter: 180 }),
      `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr>
        <w:tr>${cell('N°', true, 1200)}${cell('N° Facture', true, 2800)}${cell('Date', true, 2400)}${cell('Montant (DA)', true, 2600)}</w:tr>
        <w:tr>${cell('{{#factures}}{{facture_index}}', false, 1200)}${cell('{{facture_numero}}', false, 2800)}${cell('{{facture_date}}', false, 2400)}${cell('{{facture_montant}}{{/factures}}', false, 2600)}</w:tr>
      </w:tbl>`,
      p('Total ({{nb_factures}} facture(s)) : {{montant_total}} DA', { bold: true, size: 24, spaceAfter: 180 }),
      p('Le Directeur : {{directeur}}', { align: 'right', bold: true }),
    ].join('');
  } else {
    bodyXml = [
      p('{{entete}}', { bold: true, spaceAfter: 120 }),
      p('MISE EN DEMEURE DE PAIEMENT', { align: 'center', bold: true, size: 28, spaceAfter: 200 }),
      p('Réf. courrier : {{numero_courrier}} — Le {{date_courrier}}', { spaceAfter: 140 }),
      p('Destinataire : {{nom_client}}', { bold: true, spaceAfter: 60 }),
      p('Code client : {{code_client}} | Référence : {{reference}}', { spaceAfter: 60 }),
      p('Adresse : {{adresse}}', { spaceAfter: 60 }),
      p('Compteur(s) : {{compteurs}}', { spaceAfter: 160 }),
      p('Madame, Monsieur,', { spaceAfter: 100 }),
      p('Sauf erreur ou omission de notre part, votre compte présente à ce jour {{nb_factures}} facture(s) impayée(s) pour un montant total de {{montant_total}} DA.', { spaceAfter: 120 }),
      p('Nous vous prions de bien vouloir régulariser votre situation dans un délai maximum de {{delai}} heures à compter de la réception de la présente.', { spaceAfter: 200 }),
      p('Directeur d’Agence : {{directeur}}', { align: 'right', bold: true }),
    ].join('');
  }

  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    ${bodyXml}
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134"/></w:sectPr>
  </w:body>
</w:document>`
  );

  const base64 = await zip.generateAsync({ type: 'base64', compression: 'DEFLATE' });
  const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  return { base64, bytes };
}

export function arrayBufferToBase64(buffer) {
  const bytes = new Uint8Array(buffer);
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}
