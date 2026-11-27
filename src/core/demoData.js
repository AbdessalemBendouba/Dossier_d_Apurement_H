/**
 * Deterministic demo dataset (wbC + wbK + starter .docx templates)
 * for quick exploration and testing without external files.
 */
import { buildSampleDocxTemplate, extractPlaceholdersFromZip } from './docxEngine.js';
import { autoMapColumns, importContratsRows, importCreancesRows } from './excel.js';
import { createDocumentType } from './configStore.js';

export async function createDemoDataset({ XLSXLib, JSZipLib }) {
  const wbCHeaders = [
    'N° facture',
    'Code client',
    'Client',
    'Référence',
    'Date de facturation',
    'Montant',
    'Date de résiliation',
  ];
  const wbCRows = [
    ['FAC-2024-011', 'CL-1042', 'B E N S A D I   K A R I M', '102938475601', '12/02/2024', 8450.5, '18/11/2024'],
    ['FAC-2024-089', 'CL-1042', 'BENSADI KARIM', '102938475601', '14/05/2024', 12300.0, '18/11/2024'],
    ['FAC-2024-142', 'CL-1042', 'BENSADI KARIM', '102938475601', '19/08/2024', 6940.25, '18/11/2024'],
    ['FAC-2024-034', 'CL-2085', 'SARL EL AMEL CONSTRUCTION', '204857192834', '03/03/2024', 42800.0, '05/12/2024'],
    ['FAC-2024-118', 'CL-2085', 'SARL EL AMEL CONSTRUCTION', '204857192834', '10/07/2024', 31650.75, '05/12/2024'],
    ['FAC-2024-051', 'CL-3110', 'KADDOUR FATIMA', '309182736455', '22/04/2024', 5420.0, ''],
  ];

  const mapC = autoMapColumns(wbCHeaders, 'wbC');
  const resC = importCreancesRows(wbCRows, mapC, new Map());
  const clients = resC.clients;

  const wbKHeaders = ['Code client', 'Adresse', 'Compteur élec', 'Compteur gaz', 'Date résiliation'];
  const wbKRows = [
    ['CL-1042', 'Cité 1er Novembre, Lot 14, Aïn Tadlès', 'EL-884210', 'GZ-331904', '18/11/2024'],
    ['CL-2085', 'Zone Industrielle Sud, Mostaganem', 'EL-992145', '', '05/12/2024'],
  ];
  const mapK = autoMapColumns(wbKHeaders, 'wbK');
  importContratsRows(wbKRows, mapK, clients);

  // Build starter .docx templates if JSZip is loaded
  const docTypes = [];
  if (JSZipLib) {
    const sample1 = await buildSampleDocxTemplate('mise_en_demeure', JSZipLib);
    const zip1 = await JSZipLib.loadAsync(sample1.base64, { base64: true });
    const disc1 = await extractPlaceholdersFromZip(zip1);
    const map1 = {};
    disc1.placeholders.forEach((p) => {
      if (p.suggestedField) map1[p.token] = p.suggestedField;
    });
    docTypes.push(
      createDocumentType({
        id: 'doc_mise_en_demeure',
        label: 'Mise en demeure (إعذار)',
        filePrefix: 'mise_en_demeure',
        enabled: true,
        templateName: 'modele_mise_en_demeure.docx',
        templateBase64: sample1.base64,
        placeholders: disc1.placeholders,
        mappings: map1,
      })
    );

    const sample2 = await buildSampleDocxTemplate('tableau_dettes', JSZipLib);
    const zip2 = await JSZipLib.loadAsync(sample2.base64, { base64: true });
    const disc2 = await extractPlaceholdersFromZip(zip2);
    const map2 = {};
    disc2.placeholders.forEach((p) => {
      if (p.suggestedField) map2[p.token] = p.suggestedField;
    });
    docTypes.push(
      createDocumentType({
        id: 'doc_tableau_dettes',
        label: 'Tableau des dettes (جدول الديون)',
        filePrefix: 'tableau_dettes',
        enabled: true,
        templateName: 'modele_tableau_dettes.docx',
        templateBase64: sample2.base64,
        placeholders: disc2.placeholders,
        mappings: map2,
      })
    );
  }

  return { clients, docTypes };
}
