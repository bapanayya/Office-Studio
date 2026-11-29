/**
 * Shared OOXML parsing, XML serialization, binary/base64, and filename utilities.
 * Runs identically in Node.js (tests) and Browser/Capacitor WebView (app).
 */

const XML_ENTITY_MAP = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'"
};

export function decodeXmlEntities(str) {
  if (!str || typeof str !== 'string') return '';
  return str.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (full, entity) => {
    if (entity[0] === '#') {
      const code = entity[1] === 'x' || entity[1] === 'X'
        ? parseInt(entity.slice(2), 16)
        : parseInt(entity.slice(1), 10);
      return Number.isFinite(code) ? String.fromCodePoint(code) : full;
    }
    return XML_ENTITY_MAP[entity] ?? full;
  });
}

export function escapeXml(str) {
  if (str === null || str === undefined) return '';
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function parseAttributes(attrString) {
  const attrs = {};
  if (!attrString) return attrs;
  const re = /([a-zA-Z0-9_:\-\.]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let match;
  while ((match = re.exec(attrString)) !== null) {
    attrs[match[1]] = decodeXmlEntities(match[2] ?? match[3] ?? '');
  }
  return attrs;
}

function getLocalName(tag) {
  const idx = tag.indexOf(':');
  return idx >= 0 ? tag.slice(idx + 1) : tag;
}

/**
 * Pure-JS lightweight XML parser supporting namespaces, self-closing tags,
 * CDATA, comments, and XML declarations.
 */
export function parseXml(xmlString) {
  if (!xmlString || typeof xmlString !== 'string') return null;

  const root = { tag: '#root', localName: '#root', attrs: {}, children: [], text: '' };
  const stack = [root];
  let pos = 0;
  const len = xmlString.length;

  while (pos < len) {
    const lt = xmlString.indexOf('<', pos);
    if (lt === -1) {
      const tail = xmlString.slice(pos);
      if (tail) stack[stack.length - 1].text += decodeXmlEntities(tail);
      break;
    }

    if (lt > pos) {
      const textChunk = xmlString.slice(pos, lt);
      const current = stack[stack.length - 1];
      const decoded = decodeXmlEntities(textChunk);
      if (current.children.length === 0) {
        current.text += decoded;
      } else if (decoded.trim() !== '' || current.localName === 't' || current.localName === 'p') {
        current.children.push({ tag: '#text', localName: '#text', attrs: {}, children: [], text: decoded });
      }
    }

    if (xmlString.startsWith('<!--', lt)) {
      const end = xmlString.indexOf('-->', lt + 4);
      pos = end === -1 ? len : end + 3;
      continue;
    }

    if (xmlString.startsWith('<![CDATA[', lt)) {
      const end = xmlString.indexOf(']]>', lt + 9);
      const content = end === -1 ? xmlString.slice(lt + 9) : xmlString.slice(lt + 9, end);
      stack[stack.length - 1].text += content;
      pos = end === -1 ? len : end + 3;
      continue;
    }

    if (xmlString.startsWith('<?', lt) || xmlString.startsWith('<!', lt)) {
      const end = xmlString.indexOf('>', lt + 2);
      pos = end === -1 ? len : end + 1;
      continue;
    }

    const gt = xmlString.indexOf('>', lt + 1);
    if (gt === -1) break;

    const rawTag = xmlString.slice(lt + 1, gt).trim();
    pos = gt + 1;

    if (!rawTag) continue;

    if (rawTag[0] === '/') {
      const closeName = rawTag.slice(1).trim();
      for (let i = stack.length - 1; i > 0; i--) {
        if (stack[i].tag === closeName || stack[i].localName === getLocalName(closeName)) {
          stack.length = i;
          break;
        }
      }
      continue;
    }

    const selfClosing = rawTag.endsWith('/');
    const cleanTagBody = selfClosing ? rawTag.slice(0, -1).trim() : rawTag;
    const spaceIdx = cleanTagBody.search(/\s/);
    const tagName = spaceIdx === -1 ? cleanTagBody : cleanTagBody.slice(0, spaceIdx);
    const attrPart = spaceIdx === -1 ? '' : cleanTagBody.slice(spaceIdx + 1);

    const node = {
      tag: tagName,
      localName: getLocalName(tagName),
      attrs: parseAttributes(attrPart),
      children: [],
      text: ''
    };

    stack[stack.length - 1].children.push(node);
    if (!selfClosing) {
      stack.push(node);
    }
  }

  return root.children.find((c) => c.tag !== '#text') || null;
}

export function findChild(node, localName) {
  if (!node || !node.children) return null;
  return node.children.find((c) => c.localName === localName) || null;
}

export function findChildren(node, localName) {
  if (!node || !node.children) return [];
  return node.children.filter((c) => c.localName === localName);
}

export function findAll(node, localName, out = []) {
  if (!node || !node.children) return out;
  for (const child of node.children) {
    if (child.localName === localName) {
      out.push(child);
    }
    findAll(child, localName, out);
  }
  return out;
}

export function getAttr(node, name) {
  if (!node || !node.attrs) return undefined;
  if (name in node.attrs) return node.attrs[name];
  const targetLocal = getLocalName(name);
  for (const [key, val] of Object.entries(node.attrs)) {
    if (getLocalName(key) === targetLocal) return val;
  }
  return undefined;
}

export function getNodeText(node) {
  if (!node) return '';
  let out = node.text || '';
  for (const child of node.children || []) {
    out += getNodeText(child);
  }
  return out;
}

export function normalizeHexColor(val, fallback = null) {
  if (!val || typeof val !== 'string') return fallback;
  const clean = val.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return `#${clean.toUpperCase()}`;
  if (/^[0-9a-fA-F]{3}$/.test(clean)) {
    const exp = clean.split('').map((ch) => ch + ch).join('');
    return `#${exp.toUpperCase()}`;
  }
  return fallback;
}

/**
 * Sanitizes a user-supplied custom filename and guarantees the requested extension.
 */
export function sanitizeCustomFilename(rawName, targetExtension) {
  const ext = targetExtension.startsWith('.') ? targetExtension.toLowerCase() : `.${targetExtension.toLowerCase()}`;
  let base = String(rawName || '').trim();
  // Remove illegal filesystem characters across Windows, macOS, Linux, and Android
  base = base.replace(/[<>:"/\\|?*\x00-\x1f]/g, '_').replace(/\s+/g, ' ').trim();
  // Remove trailing dots/spaces
  base = base.replace(/[. ]+$/, '');

  // Strip known office extensions if user typed them or switched format
  base = base.replace(/\.(xlsx|xls|csv|docx|doc|pptx|ppt|html|txt)$/i, '');

  if (!base) {
    base = 'Untitled_Document';
  }
  return `${base}${ext}`;
}

export function stripExtension(filename) {
  if (!filename) return 'Untitled_Document';
  return String(filename).replace(/\.[^/.]+$/, '') || 'Untitled_Document';
}

export function detectOfficeType(filename) {
  const lower = String(filename || '').toLowerCase();
  if (lower.endsWith('.xlsx') || lower.endsWith('.xls') || lower.endsWith('.csv') || lower.endsWith('.ods')) {
    return 'spreadsheet';
  }
  if (lower.endsWith('.docx')) {
    return 'word';
  }
  if (lower.endsWith('.pptx')) {
    return 'powerpoint';
  }
  return null;
}

export function uint8ToBase64(bytes) {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary);
}

export function base64ToUint8(base64) {
  const clean = base64.includes(',') ? base64.slice(base64.indexOf(',') + 1) : base64;
  if (typeof Buffer !== 'undefined') {
    return new Uint8Array(Buffer.from(clean, 'base64'));
  }
  const binary = atob(clean);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

export function mimeTypeForExtension(ext) {
  const clean = ext.startsWith('.') ? ext.toLowerCase() : `.${ext.toLowerCase()}`;
  switch (clean) {
    case '.xlsx':
      return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    case '.xls':
      return 'application/vnd.ms-excel';
    case '.csv':
      return 'text/csv';
    case '.docx':
      return 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    case '.pptx':
      return 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
    case '.html':
      return 'text/html';
    default:
      return 'application/octet-stream';
  }
}

export function mimeFromImageFilename(filename) {
  const lower = String(filename || '').toLowerCase();
  if (lower.endsWith('.png')) return 'image/png';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  if (lower.endsWith('.gif')) return 'image/gif';
  if (lower.endsWith('.webp')) return 'image/webp';
  if (lower.endsWith('.svg')) return 'image/svg+xml';
  if (lower.endsWith('.bmp')) return 'image/bmp';
  return 'image/png';
}

export function extensionFromMime(mime) {
  const lower = String(mime || '').toLowerCase();
  if (lower.includes('png')) return 'png';
  if (lower.includes('jpeg') || lower.includes('jpg')) return 'jpg';
  if (lower.includes('gif')) return 'gif';
  if (lower.includes('webp')) return 'webp';
  if (lower.includes('svg')) return 'svg';
  return 'png';
}

export function dataUrlToBytes(dataUrl) {
  const match = /^data:([^;]+);base64,(.+)$/i.exec(dataUrl || '');
  if (!match) return null;
  return {
    mime: match[1],
    ext: extensionFromMime(match[1]),
    bytes: base64ToUint8(match[2])
  };
}
