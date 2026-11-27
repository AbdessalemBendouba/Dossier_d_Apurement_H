import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
import path from 'node:path';

import {
  cleanName,
  escapeHtml,
  escapeXml,
  fd,
  isValidFrDate,
  parseMt,
} from '../src/core/format.js';
import {
  autoMapColumns,
  importContratsRows,
  importCreancesRows,
} from '../src/core/excel.js';
import {
  buildSampleDocxTemplate,
  extractPlaceholdersFromZip,
  fillDocxTemplate,
  suggestFieldForPlaceholder,
} from '../src/core/docxEngine.js';
import { renderDocxPreviewHtml } from '../src/core/docxPreview.js';
import {
  createDocumentType,
  serializeBackup,
  serializeToolConfig,
  validateBackup,
  validateToolConfig,
} from '../src/core/configStore.js';
import {
  evaluateGenerationReadiness,
  validateClientField,
  validateInvoiceEntry,
  validateSettings,
} from '../src/core/validation.js';
import { buildReportData } from '../src/core/reporting.js';

function loadVendorLibs() {
  const ctx = {
    window: {},
    self: {},
    navigator: { userAgent: '' },
    setTimeout,
    clearTimeout,
    console,
    Uint8Array,
    ArrayBuffer,
    DataView,
    Blob: globalThis.Blob,
    TextDecoder,
    TextEncoder,
  };
  ctx.window = ctx;
  ctx.self = ctx;
  vm.runInNewContext(
    fs.readFileSync(path.resolve('public/vendor/xlsx.min.js'), 'utf8'),
    ctx
  );
  vm.runInNewContext(
    fs.readFileSync(path.resolve('public/vendor/jszip.min.js'), 'utf8'),
    ctx
  );
  return { XLSX: ctx.XLSX, JSZip: ctx.JSZip };
}

const { XLSX, JSZip } = loadVendorLibs();

test('format utilities parse dates, amounts, names, and escape HTML/XML safely', () => {
  assert.equal(cleanName('B E N   S A D I'), 'BEN SADI');
  assert.equal(cleanName('SARL ALPHA'), 'SARL ALPHA');

  // Excel serial 45658 = 2025-01-01
  assert.equal(fd(45658), '01/01/2025');
  assert.equal(fd('2026-03-14'), '14/03/2026');
  assert.equal(fd('5/2/26'), '05/02/2026');
  assert.equal(isValidFrDate('29/02/2024'), true);
  assert.equal(isValidFrDate('31/02/2026'), false);

  assert.equal(parseMt('1\u202f234,56'), 1234.56);
  assert.equal(parseMt('1.234,56 DA'), 1234.56);
  assert.equal(parseMt('450.75'), 450.75);
  assert.ok(Number.isNaN(parseMt('N/A')));

  assert.equal(escapeHtml('<script>"x"</script>'), '&lt;script&gt;&quot;x&quot;&lt;/script&gt;');
  assert.equal(escapeXml('A & B < C'), 'A &amp; B &lt; C');
});

test('Excel wbC and wbK schemas auto-map, group, sort, and preserve edits', () => {
  const wbCHeaders = [
    'N° Facture',
    'Code Client',
    'Client',
    'Référence',
    'Date de facturation',
    'Montant',
    'Date de résiliation',
  ];
  const mapC = autoMapColumns(wbCHeaders, 'wbC');
  assert.equal(mapC.nf, 0);
  assert.equal(mapC.code, 1);
  assert.equal(mapC.nom, 2);
  assert.equal(mapC.ref, 3);
  assert.equal(mapC.date, 4);
  assert.equal(mapC.mt, 5);
  assert.equal(mapC.dr, 6);

  const prev = new Map([
    [
      'C001',
      {
        code: 'C001',
        nom: 'KADRI AHMED',
        adr: 'Rue de la Gare',
        sel: true,
      },
    ],
  ]);

  const rowsC = [
    ['F-02', 'C001', 'K A D R I   A H M E D', 'REF-100', '2025-05-10', '1 200,50', '15/06/2025'],
    ['F-01', 'C001', 'K A D R I   A H M E D', 'REF-100', '2025-02-01', 800, ''],
    ['F-03', 'C002', 'BENAISSA OMAR', 'REF-200', '10/04/2025', 'invalid', ''],
    ['F-04', '', 'IGNORED', '', '10/04/2025', 100, ''],
  ];

  const resC = importCreancesRows(rowsC, mapC, prev);
  assert.equal(resC.ok, true);
  assert.equal(resC.clients.size, 2);
  assert.equal(resC.stats.skippedEmptyCode, 1);
  assert.equal(resC.stats.invalidAmounts.length, 1);

  const c1 = resC.clients.get('C001');
  assert.equal(c1.adr, 'Rue de la Gare'); // preserved manual edit
  assert.equal(c1.fa.length, 2);
  assert.equal(c1.fa[0].n, 'F-01'); // sorted chronologically

  // Test wbK with single meter + energy column
  const wbKHeaders = ['Code Client', 'Adresse', 'N° Compteur', 'Énergie', 'Date de dépose'];
  const mapK = autoMapColumns(wbKHeaders, 'wbK');
  assert.equal(mapK.key, 0);
  assert.equal(mapK.adr, 1);
  assert.equal(mapK.cpt, 2);
  assert.equal(mapK.en, 3);

  const resK = importContratsRows(
    [
      ['REF-200', 'Cité 20 Août', 'GAZ-9988', 'GAZ', '20/05/2025'],
      ['C001', 'Rue de la Gare, Tadlès', 'EL-4455', 'ELECTRICITE', ''],
    ],
    mapK,
    resC.clients
  );
  assert.equal(resK.ok, true);
  assert.equal(resK.stats.updatedClients, 2);
  assert.equal(resC.clients.get('C002').gaz, 'GAZ-9988');
  assert.equal(resC.clients.get('C001').elec, 'EL-4455');
});

test('XLSX library reads generated workbook buffers matching wbC schema', () => {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    ['N° facture', 'Code client', 'Client', 'Référence', 'Date de facturation', 'Montant'],
    ['FAC-10', 'CL-77', 'BENALI KARIM', '123456', '01/03/2025', 3450.25],
  ]);
  XLSX.utils.book_append_sheet(wb, ws, 'Créances');
  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
  const readWb = XLSX.read(buf, { type: 'array', cellDates: true });
  const rows = XLSX.utils.sheet_to_json(readWb.Sheets['Créances'], { header: 1, defval: '' });
  assert.equal(rows.length, 2);
  assert.equal(rows[1][1], 'CL-77');
});

test('docxEngine extracts fragmented placeholders across Word runs/headers and clones invoice table rows', async () => {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>'
  );
  zip.file(
    'word/header1.xml',
    `<?xml version="1.0" encoding="UTF-8"?>
    <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:p><w:r><w:t>{{agence</w:t></w:r><w:proofErr w:type="spellStart"/><w:r><w:t>_titre}}</w:t></w:r></w:p>
    </w:hdr>`
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?>
    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:body>
        <w:p>
          <w:r><w:rPr><w:b/></w:rPr><w:t>Client: {{</w:t></w:r>
          <w:proofErr w:type="spellStart"/>
          <w:r><w:rPr><w:b/></w:rPr><w:t>nom_client</w:t></w:r>
          <w:r><w:t>}} ({{code_client}})</w:t></w:r>
        </w:p>
        <w:p><w:r><w:t>En-tête: {{entete}}</w:t></w:r></w:p>
        <w:tbl>
          <w:tr><w:tc><w:p><w:r><w:t>Facture</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Montant</w:t></w:r></w:p></w:tc></w:tr>
          <w:tr>
            <w:tc><w:p><w:r><w:t>{{#factures}}{{facture_numero}}</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>{{facture_montant}}{{/factures}}</w:t></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>
      </w:body>
    </w:document>`
  );

  const disc = await extractPlaceholdersFromZip(zip);
  const tokens = disc.placeholders.map((p) => p.token);
  assert.deepEqual(tokens, ['nom_client', 'code_client', 'entete', 'facture_numero', 'facture_montant', 'agence_titre']);
  assert.equal(disc.hasLoopMarker, true);
  assert.equal(suggestFieldForPlaceholder('nom_client'), 'client.nom');
  assert.equal(suggestFieldForPlaceholder('facture_numero'), 'facture.numero');

  const templateBase64 = await zip.generateAsync({ type: 'base64' });
  const filledZip = await fillDocxTemplate({
    templateBase64,
    JSZipLib: JSZip,
    mappings: {
      nom_client: 'client.nom',
      code_client: 'client.code',
      entete: 'dossier.entete',
      facture_numero: 'facture.numero',
      facture_montant: 'facture.montant',
      agence_titre: 'dossier.agence',
    },
    client: {
      code: 'CL-99',
      nom: 'SOCIÉTÉ BETA & FILS',
      fa: [
        { n: 'F-101', d: '01/01/2025', m: 1200 },
        { n: 'F-102', d: '01/02/2025', m: 800.5 },
      ],
    },
    settings: {
      p_agence: 'Mostaganem',
      p_agc: 'Aïn Tadlès',
      p_hd: 'Ligne 1\nLigne 2',
    },
  });

  const outDocXml = await filledZip.file('word/document.xml').async('string');
  const outHdrXml = await filledZip.file('word/header1.xml').async('string');

  assert.ok(outDocXml.includes('SOCIÉTÉ BETA &amp; FILS'));
  assert.ok(outDocXml.includes('CL-99'));
  assert.ok(outDocXml.includes('<w:br/>')); // multiline entete
  assert.ok(outDocXml.includes('F-101'));
  assert.ok(outDocXml.includes('F-102'));
  assert.equal((outDocXml.match(/<w:tr>/g) || []).length, 3); // 1 header + 2 cloned invoice rows
  assert.ok(!outDocXml.includes('{{#factures}}'));
  assert.ok(!outDocXml.includes('{{/factures}}'));
  assert.ok(outHdrXml.includes('Aïn Tadlès'));

  // Preview renderer turns populated .docx into clean HTML without crashing
  const previewHtml = await renderDocxPreviewHtml(filledZip, 'Test Doc');
  assert.ok(previewHtml.includes('SOCIÉTÉ BETA &amp; FILS'));
  assert.ok(previewHtml.includes('F-102'));
});

test('buildSampleDocxTemplate creates valid round-trip .docx templates', async () => {
  const { base64 } = await buildSampleDocxTemplate('tableau_dettes', JSZip);
  const zip = await JSZip.loadAsync(base64, { base64: true });
  const disc = await extractPlaceholdersFromZip(zip);
  assert.ok(disc.placeholders.some((p) => p.token === 'facture_numero'));
  assert.ok(disc.placeholders.some((p) => p.token === 'montant_total'));
});

test('configStore validates custom document types, configs, and backups (v1 & v2)', () => {
  const dt = createDocumentType({
    label: 'Sommation de payer',
    filePrefix: 'sommation',
    placeholders: [{ token: 'nom_client', suggestedField: 'client.nom' }],
    mappings: { nom_client: 'client.nom' },
  });
  const cfg = serializeToolConfig({ docTypes: [dt], settings: { p_dl: '72' } });
  const check = validateToolConfig(cfg);
  assert.equal(check.ok, true);
  assert.equal(check.config.docTypes[0].label, 'Sommation de payer');
  assert.equal(check.config.settings.p_dl, '72');

  assert.equal(validateToolConfig({ app: 'other' }).ok, false);

  const clients = new Map([
    ['C1', { code: 'C1', nom: 'Test', ref: 'R1', fa: [{ n: '1', d: '01/01/2025', m: 500 }], sel: true }],
  ]);
  const backup = serializeBackup({ clients, settings: { p_agc: 'Oran' }, docTypes: [dt] });
  const bkRes = validateBackup(backup);
  assert.equal(bkRes.ok, true);
  assert.equal(bkRes.hasConfig, true);
});

test('validation and reporting modules enforce data rules and aggregate periods', () => {
  assert.equal(validateSettings({ p_n: '0', p_dl: '-5', p_fe: '1', p_dom: 'abc' }).valid, false);
  assert.equal(validateSettings({ p_n: '1', p_dl: '48', p_fe: '1', p_dom: '1500,50' }).valid, true);
  assert.notEqual(validateClientField('dr', '31/02/2025'), '');
  assert.equal(validateClientField('dr', '28/02/2025'), '');
  assert.equal(validateInvoiceEntry({ n: '', d: '99/99/2025', m: 'xyz' }).valid, false);

  const readiness = evaluateGenerationReadiness({
    selectedClients: [{ code: 'C1', adr: '', elec: '', gaz: '' }],
    docTypes: [createDocumentType({ label: 'Doc 1', enabled: true })],
    settings: { p_n: '1', p_dl: '48', p_fe: '1' },
  });
  assert.equal(readiness.canGenerate, false);
  assert.equal(readiness.missingTemplates.length, 1);

  const clients = new Map([
    [
      'C1',
      {
        code: 'C1',
        fa: [{ n: '1', d: '01/01/2025', m: 2000 }],
        gen: '2026-04-10',
        dep: '2026-04-12',
        app: '2026-04-15',
        rec: '1500',
      },
    ],
  ]);
  assert.equal(
    buildReportData({ clients, mode: 'j', startIso: '2026-04-20', endIso: '2026-04-10' }).ok,
    false
  );
  const rep = buildReportData({ clients, mode: 'm', startIso: '2026-04-01', endIso: '2026-04-30' });
  assert.equal(rep.ok, true);
  assert.equal(rep.totals.g, 1);
  assert.equal(rep.totals.mt, 2000);
  assert.equal(rep.totals.rc, 1500);
});
