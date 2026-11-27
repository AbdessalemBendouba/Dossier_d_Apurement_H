/**
 * Lightweight, zero-dependency XML parser & serializer for OpenXML (.docx) files.
 * Works identically in Node (unit tests) and Chrome/Firefox/Safari/Edge.
 */
import { escapeXml, unescapeXml } from './format.js';

export function parseXml(xmlStr) {
  const text = String(xmlStr || '');
  const root = { type: 'document', children: [], prolog: '' };
  const stack = [root];
  let i = 0;
  const len = text.length;

  while (i < len) {
    const lt = text.indexOf('<', i);
    if (lt === -1) {
      const tail = text.slice(i);
      if (tail) {
        stack[stack.length - 1].children.push({ type: 'text', value: unescapeXml(tail) });
      }
      break;
    }

    if (lt > i) {
      const txt = text.slice(i, lt);
      stack[stack.length - 1].children.push({ type: 'text', value: unescapeXml(txt) });
    }

    // Processing instruction <?...?>
    if (text.startsWith('<?', lt)) {
      const end = text.indexOf('?>', lt + 2);
      if (end === -1) break;
      const raw = text.slice(lt, end + 2);
      if (stack.length === 1 && root.children.length === 0) {
        root.prolog += raw;
      } else {
        stack[stack.length - 1].children.push({ type: 'raw', value: raw });
      }
      i = end + 2;
      continue;
    }

    // Comment <!--...-->
    if (text.startsWith('<!--', lt)) {
      const end = text.indexOf('-->', lt + 4);
      if (end === -1) break;
      stack[stack.length - 1].children.push({ type: 'raw', value: text.slice(lt, end + 3) });
      i = end + 3;
      continue;
    }

    // CDATA <![CDATA[...]]>
    if (text.startsWith('<![CDATA[', lt)) {
      const end = text.indexOf(']]>', lt + 9);
      if (end === -1) break;
      stack[stack.length - 1].children.push({ type: 'raw', value: text.slice(lt, end + 3) });
      i = end + 3;
      continue;
    }

    // DOCTYPE <!...>
    if (text.startsWith('<!', lt)) {
      const end = text.indexOf('>', lt + 2);
      if (end === -1) break;
      stack[stack.length - 1].children.push({ type: 'raw', value: text.slice(lt, end + 1) });
      i = end + 1;
      continue;
    }

    // Find tag closing '>' outside quotes
    let j = lt + 1;
    let quote = null;
    while (j < len) {
      const ch = text[j];
      if (quote) {
        if (ch === quote) quote = null;
      } else if (ch === '"' || ch === "'") {
        quote = ch;
      } else if (ch === '>') {
        break;
      }
      j++;
    }
    if (j >= len) break;

    const inner = text.slice(lt + 1, j).trim();
    i = j + 1;

    if (!inner) continue;

    // Closing tag </name>
    if (inner[0] === '/') {
      const closeName = inner.slice(1).trim();
      for (let s = stack.length - 1; s >= 1; s--) {
        if (stack[s].name === closeName) {
          stack.length = s;
          break;
        }
      }
      continue;
    }

    const selfClosing = inner.endsWith('/');
    const body = selfClosing ? inner.slice(0, -1).trim() : inner;
    const spaceIdx = body.search(/[\s\r\n\t]/);
    const name = spaceIdx === -1 ? body : body.slice(0, spaceIdx);
    const attrStr = spaceIdx === -1 ? '' : body.slice(spaceIdx + 1);
    const attrs = parseAttributes(attrStr);

    const node = {
      type: 'element',
      name,
      attrs,
      children: [],
    };
    stack[stack.length - 1].children.push(node);
    if (!selfClosing) {
      stack.push(node);
    }
  }

  return root;
}

function parseAttributes(attrStr) {
  const attrs = {};
  if (!attrStr) return attrs;
  const re = /([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let m;
  while ((m = re.exec(attrStr)) !== null) {
    attrs[m[1]] = unescapeXml(m[2] != null ? m[2] : m[3]);
  }
  return attrs;
}

export function serializeXml(node) {
  if (!node) return '';
  if (node.type === 'document') {
    return (node.prolog || '') + node.children.map(serializeXml).join('');
  }
  if (node.type === 'text') {
    return escapeXml(node.value);
  }
  if (node.type === 'raw') {
    return node.value;
  }
  if (node.type === 'element') {
    const attrEntries = Object.entries(node.attrs || {});
    const attrText = attrEntries
      .map(([k, v]) => ` ${k}="${escapeXml(v)}"`)
      .join('');
    if (!node.children || node.children.length === 0) {
      return `<${node.name}${attrText}/>`;
    }
    return `<${node.name}${attrText}>${node.children.map(serializeXml).join('')}</${node.name}>`;
  }
  return '';
}

export function cloneXmlNode(node) {
  if (!node || typeof node !== 'object') return node;
  if (node.type === 'text' || node.type === 'raw') {
    return { ...node };
  }
  if (node.type === 'document') {
    return {
      type: 'document',
      prolog: node.prolog,
      children: node.children.map(cloneXmlNode),
    };
  }
  return {
    type: 'element',
    name: node.name,
    attrs: { ...(node.attrs || {}) },
    children: (node.children || []).map(cloneXmlNode),
  };
}

export function localName(name) {
  const str = String(name || '');
  const idx = str.indexOf(':');
  return idx === -1 ? str : str.slice(idx + 1);
}

export function findDescendants(node, targetName, acc = []) {
  if (!node || !node.children) return acc;
  for (const ch of node.children) {
    if (ch.type === 'element') {
      if (ch.name === targetName || localName(ch.name) === targetName) {
        acc.push(ch);
      }
      findDescendants(ch, targetName, acc);
    }
  }
  return acc;
}

export function findDirectChild(node, targetName) {
  if (!node || !node.children) return null;
  for (const ch of node.children) {
    if (ch.type === 'element' && (ch.name === targetName || localName(ch.name) === targetName)) {
      return ch;
    }
  }
  return null;
}

export function getTextContent(node) {
  if (!node) return '';
  if (node.type === 'text') return node.value || '';
  if (!node.children) return '';
  return node.children.map(getTextContent).join('');
}
