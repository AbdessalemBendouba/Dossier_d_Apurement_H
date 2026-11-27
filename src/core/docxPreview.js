/**
 * Pure JS .docx -> HTML/CSS A4 preview renderer for any user-uploaded & populated .docx file.
 * Zero external dependencies. Supports paragraphs, formatting, RTL/LTR, tables, headers/footers, and embedded images.
 */
import { escapeHtml } from './format.js';
import { findDescendants, findDirectChild, getTextContent, localName, parseXml } from './xml.js';

const ARABIC_RE = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]/;

function guessMime(path) {
  const ext = String(path || '').split('.').pop()?.toLowerCase();
  if (ext === 'png') return 'image/png';
  if (ext === 'jpg' || ext === 'jpeg') return 'image/jpeg';
  if (ext === 'gif') return 'image/gif';
  if (ext === 'webp') return 'image/webp';
  if (ext === 'svg') return 'image/svg+xml';
  return 'application/octet-stream';
}

async function loadMediaMap(zip) {
  const relsFile = zip.file('word/_rels/document.xml.rels');
  const relMap = new Map();
  if (!relsFile) return relMap;

  const relXml = await relsFile.async('string');
  const relDoc = parseXml(relXml);
  const rels = findDescendants(relDoc, 'Relationship');

  for (const rel of rels) {
    const id = rel.attrs?.Id;
    const target = rel.attrs?.Target;
    if (!id || !target) continue;
    const fullPath = target.startsWith('/') ? target.slice(1) : `word/${target.replace(/^\.\//, '')}`;
    const file = zip.file(fullPath);
    if (file && /\.(png|jpe?g|gif|webp|svg)$/i.test(fullPath)) {
      const b64 = await file.async('base64');
      relMap.set(id, `data:${guessMime(fullPath)};base64,${b64}`);
    }
  }
  return relMap;
}

function renderRunHtml(runNode, mediaMap) {
  const rPr = findDirectChild(runNode, 'rPr');
  const styles = [];
  let isBold = false;
  let isItalic = false;
  let isUnderline = false;

  if (rPr) {
    const b = findDirectChild(rPr, 'b');
    if (b && b.attrs?.['w:val'] !== '0' && b.attrs?.['w:val'] !== 'false') isBold = true;
    const i = findDirectChild(rPr, 'i');
    if (i && i.attrs?.['w:val'] !== '0' && i.attrs?.['w:val'] !== 'false') isItalic = true;
    const u = findDirectChild(rPr, 'u');
    if (u && u.attrs?.['w:val'] !== 'none') isUnderline = true;

    const color = findDirectChild(rPr, 'color');
    const colVal = color?.attrs?.['w:val'];
    if (colVal && colVal !== 'auto' && /^[0-9a-fA-F]{6}$/.test(colVal)) {
      styles.push(`color:#${colVal}`);
    }
    const sz = findDirectChild(rPr, 'sz');
    const szVal = Number(sz?.attrs?.['w:val']);
    if (Number.isFinite(szVal) && szVal > 0) {
      styles.push(`font-size:${(szVal / 2).toFixed(1)}pt`);
    }
    const hl = findDirectChild(rPr, 'highlight');
    const hlVal = hl?.attrs?.['w:val'];
    if (hlVal === 'yellow') styles.push('background:#fef08a');
  }

  let inner = '';
  for (const ch of runNode.children || []) {
    if (ch.type !== 'element') continue;
    const ln = localName(ch.name);
    if (ln === 't') {
      inner += escapeHtml(getTextContent(ch));
    } else if (ln === 'br') {
      if (ch.attrs?.['w:type'] === 'page') {
        inner += '<hr class="pv-pagebreak">';
      } else {
        inner += '<br>';
      }
    } else if (ln === 'tab') {
      inner += '&emsp;';
    } else if (ln === 'drawing' || ln === 'pict') {
      const blips = findDescendants(ch, 'blip');
      for (const blip of blips) {
        const embedId = blip.attrs?.['r:embed'];
        if (embedId && mediaMap.has(embedId)) {
          inner += `<img class="pv-img" src="${mediaMap.get(embedId)}" alt="">`;
        }
      }
    }
  }

  if (!inner) return '';
  if (isBold) inner = `<strong>${inner}</strong>`;
  if (isItalic) inner = `<em>${inner}</em>`;
  if (isUnderline) inner = `<u>${inner}</u>`;
  return styles.length ? `<span style="${styles.join(';')}">${inner}</span>` : inner;
}

function renderParagraphHtml(pNode, mediaMap) {
  const pPr = findDirectChild(pNode, 'pPr');
  const styles = [];
  let dir = '';

  if (pPr) {
    const jc = findDirectChild(pPr, 'jc');
    const align = jc?.attrs?.['w:val'];
    if (align === 'center') styles.push('text-align:center');
    else if (align === 'right' || align === 'end') styles.push('text-align:right');
    else if (align === 'both' || align === 'distribute') styles.push('text-align:justify');
    else if (align === 'left' || align === 'start') styles.push('text-align:left');

    const bidi = findDirectChild(pPr, 'bidi');
    if (bidi && bidi.attrs?.['w:val'] !== '0') dir = 'rtl';
  }

  const parts = [];
  for (const ch of pNode.children || []) {
    if (ch.type !== 'element') continue;
    const ln = localName(ch.name);
    if (ln === 'r') {
      parts.push(renderRunHtml(ch, mediaMap));
    } else if (ln === 'hyperlink' || ln === 'sdt' || ln === 'ins') {
      for (const r of findDescendants(ch, 'r')) {
        parts.push(renderRunHtml(r, mediaMap));
      }
    }
  }

  const content = parts.join('');
  if (!dir) {
    const plain = getTextContent(pNode).trim();
    const arabicCount = (plain.match(/[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]/g) || []).length;
    const latinCount = (plain.match(/[A-Za-zÀ-ÖØ-öø-ÿ]/g) || []).length;
    if (arabicCount > 0 && arabicCount >= latinCount && !/^[A-Za-zÀ-ÖØ-öø-ÿ]/.test(plain)) {
      dir = 'rtl';
    }
  }
  const dirAttr = dir ? ` dir="${dir}"` : '';
  const styleAttr = styles.length ? ` style="${styles.join(';')}"` : '';
  return `<p class="pv-p"${dirAttr}${styleAttr}>${content || '&nbsp;'}</p>`;
}

function renderTableHtml(tblNode, mediaMap) {
  const rowsHtml = [];
  for (const ch of tblNode.children || []) {
    if (ch.type !== 'element' || localName(ch.name) !== 'tr') continue;
    const cellsHtml = [];
    for (const tc of ch.children || []) {
      if (tc.type !== 'element' || localName(tc.name) !== 'tc') continue;
      const tcPr = findDirectChild(tc, 'tcPr');
      const span = Number(findDirectChild(tcPr, 'gridSpan')?.attrs?.['w:val']) || 1;
      const shdFill = findDirectChild(tcPr, 'shd')?.attrs?.['w:fill'];
      const bgStyle =
        shdFill && shdFill !== 'auto' && /^[0-9a-fA-F]{6}$/.test(shdFill)
          ? ` style="background:#${shdFill}"`
          : '';
      const spanAttr = span > 1 ? ` colspan="${span}"` : '';
      const inner = renderBlockChildren(tc.children || [], mediaMap);
      cellsHtml.push(`<td${spanAttr}${bgStyle}>${inner || '&nbsp;'}</td>`);
    }
    if (cellsHtml.length) rowsHtml.push(`<tr>${cellsHtml.join('')}</tr>`);
  }
  return `<table class="pv-tbl">${rowsHtml.join('')}</table>`;
}

function renderBlockChildren(children, mediaMap) {
  const out = [];
  for (const ch of children) {
    if (ch.type !== 'element') continue;
    const ln = localName(ch.name);
    if (ln === 'p') {
      out.push(renderParagraphHtml(ch, mediaMap));
    } else if (ln === 'tbl') {
      out.push(renderTableHtml(ch, mediaMap));
    } else if (ln === 'sdt' || ln === 'sdtContent') {
      out.push(renderBlockChildren(ch.children || [], mediaMap));
    }
  }
  return out.join('');
}

export async function renderDocxPreviewHtml(zip, titleLabel = '') {
  const mediaMap = await loadMediaMap(zip);

  const headerParts = Object.keys(zip.files)
    .filter((f) => /^word\/header\d+\.xml$/i.test(f))
    .sort();
  const footerParts = Object.keys(zip.files)
    .filter((f) => /^word\/footer\d+\.xml$/i.test(f))
    .sort();

  let headerHtml = '';
  for (const hp of headerParts) {
    const hDoc = parseXml(await zip.file(hp).async('string'));
    const hdr = findDescendants(hDoc, 'hdr')[0] || hDoc;
    headerHtml += renderBlockChildren(hdr.children || [], mediaMap);
  }

  let bodyHtml = '';
  const docFile = zip.file('word/document.xml');
  if (docFile) {
    const docXml = await docFile.async('string');
    const doc = parseXml(docXml);
    const body = findDescendants(doc, 'body')[0] || doc;
    bodyHtml = renderBlockChildren(body.children || [], mediaMap);
  }

  let footerHtml = '';
  for (const fp of footerParts) {
    const fDoc = parseXml(await zip.file(fp).async('string'));
    const ftr = findDescendants(fDoc, 'ftr')[0] || fDoc;
    footerHtml += renderBlockChildren(ftr.children || [], mediaMap);
  }

  const labelBanner = titleLabel
    ? `<div class="pv-doc-badge nop">${escapeHtml(titleLabel)}</div>`
    : '';

  return `<article class="pg pv-docx">
    ${labelBanner}
    ${headerHtml ? `<header class="pv-hdr">${headerHtml}</header>` : ''}
    <div class="pv-body">${bodyHtml}</div>
    ${footerHtml ? `<footer class="pv-ftr">${footerHtml}</footer>` : ''}
  </article>`;
}
