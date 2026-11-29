/**
 * Word (.docx) OOXML Engine.
 * Parses .docx ZIP archives into structured document blocks & editable HTML,
 * and serializes edited blocks/HTML back into valid .docx OOXML packages.
 */

import {
  parseXml,
  findChild,
  findChildren,
  findAll,
  getAttr,
  getNodeText,
  escapeXml,
  normalizeHexColor,
  uint8ToBase64,
  mimeFromImageFilename,
  dataUrlToBytes,
  decodeXmlEntities
} from './ooxml-utils.js';

function resolveJSZip(jszipLib) {
  const lib = jszipLib || (typeof globalThis !== 'undefined' ? globalThis.JSZip : null);
  if (!lib) {
    throw new Error('JSZip library is not loaded.');
  }
  return lib;
}

export function createBlankWordDocument(title = 'Untitled_Document') {
  return {
    type: 'word',
    title,
    blocks: [
      {
        kind: 'paragraph',
        style: 'h1',
        align: 'left',
        runs: [{ text: title.replace(/_/g, ' '), bold: true }]
      },
      {
        kind: 'paragraph',
        style: 'normal',
        align: 'left',
        runs: [{ text: 'Start typing your document here...' }]
      }
    ]
  };
}

export function createSampleWordDocument() {
  return {
    type: 'word',
    title: 'Project_Proposal_Brief',
    blocks: [
      {
        kind: 'paragraph',
        style: 'h1',
        align: 'left',
        runs: [{ text: 'Q4 Product Launch & Architecture Brief', bold: true, color: '#185ABD' }]
      },
      {
        kind: 'paragraph',
        style: 'normal',
        align: 'left',
        runs: [
          { text: 'Prepared for the Executive Steering Committee. This document outlines the ' },
          { text: 'core deliverables', bold: true },
          { text: ', timeline milestones, and resource allocation for the upcoming release.' }
        ]
      },
      {
        kind: 'paragraph',
        style: 'h2',
        align: 'left',
        runs: [{ text: 'Key Objectives', bold: true }]
      },
      {
        kind: 'listItem',
        listType: 'ul',
        align: 'left',
        runs: [{ text: 'Deliver offline-first editing on both Web and Android devices.' }]
      },
      {
        kind: 'listItem',
        listType: 'ul',
        align: 'left',
        runs: [{ text: 'Support custom-named exports for Spreadsheets, Documents, and Presentations.' }]
      },
      {
        kind: 'listItem',
        listType: 'ul',
        align: 'left',
        runs: [{ text: 'Maintain strict data privacy with zero mandatory cloud uploads.' }]
      },
      {
        kind: 'paragraph',
        style: 'h2',
        align: 'left',
        runs: [{ text: 'Milestone Schedule', bold: true }]
      },
      {
        kind: 'table',
        rows: [
          [
            { header: true, runs: [{ text: 'Phase', bold: true }] },
            { header: true, runs: [{ text: 'Deliverable', bold: true }] },
            { header: true, runs: [{ text: 'Owner', bold: true }] },
            { header: true, runs: [{ text: 'Status', bold: true }] }
          ],
          [
            { runs: [{ text: 'Phase 1' }] },
            { runs: [{ text: 'OOXML Core Parsers' }] },
            { runs: [{ text: 'Platform Team' }] },
            { runs: [{ text: 'Completed', bold: true, color: '#107C41' }] }
          ],
          [
            { runs: [{ text: 'Phase 2' }] },
            { runs: [{ text: 'Web & Android UI' }] },
            { runs: [{ text: 'Mobile Team' }] },
            { runs: [{ text: 'In Progress', bold: true, color: '#C43E1C' }] }
          ]
        ]
      }
    ]
  };
}

/**
 * Parses a .docx ArrayBuffer / Uint8Array into a structured editable Word document.
 */
export async function parseDocxBuffer(buffer, filename = 'Document.docx', jszipLib = null) {
  const JSZip = resolveJSZip(jszipLib);
  const zip = await JSZip.loadAsync(buffer);

  const docFile = zip.file('word/document.xml');
  if (!docFile) {
    throw new Error('Invalid .docx archive: missing word/document.xml');
  }
  const docXml = await docFile.async('string');
  const docAst = parseXml(docXml);
  const body = findChild(docAst, 'body');
  if (!body) {
    throw new Error('Invalid .docx structure: missing w:body');
  }

  // Parse relationships (images & hyperlinks)
  const relsMap = {};
  const relsFile = zip.file('word/_rels/document.xml.rels');
  if (relsFile) {
    const relsXml = await relsFile.async('string');
    const relsAst = parseXml(relsXml);
    for (const rel of findChildren(relsAst, 'Relationship')) {
      const id = getAttr(rel, 'Id');
      const target = getAttr(rel, 'Target');
      const type = getAttr(rel, 'Type') || '';
      const mode = getAttr(rel, 'TargetMode') || '';
      if (id && target) {
        relsMap[id] = { target, type, mode };
      }
    }
  }

  // Preload embedded media referenced in rels
  const mediaDataUrls = {};
  for (const [rId, rel] of Object.entries(relsMap)) {
    if (rel.type.includes('/image') && rel.mode !== 'External') {
      const cleanPath = rel.target.startsWith('/') ? rel.target.slice(1) : `word/${rel.target.replace(/^\.\//, '')}`;
      const mediaFile = zip.file(cleanPath) || zip.file(rel.target);
      if (mediaFile) {
        const bytes = await mediaFile.async('uint8array');
        const mime = mimeFromImageFilename(cleanPath);
        mediaDataUrls[rId] = `data:${mime};base64,${uint8ToBase64(bytes)}`;
      }
    }
  }

  // Parse numbering definitions to distinguish bullets vs numbered lists
  const numIdToListType = await parseNumberingMap(zip);

  const blocks = [];
  for (const child of body.children) {
    if (child.localName === 'p') {
      const parsed = parseParagraphNode(child, relsMap, mediaDataUrls, numIdToListType);
      blocks.push(...parsed);
    } else if (child.localName === 'tbl') {
      blocks.push(parseTableNode(child, relsMap, mediaDataUrls));
    }
  }

  if (blocks.length === 0) {
    blocks.push({ kind: 'paragraph', style: 'normal', align: 'left', runs: [{ text: '' }] });
  }

  return {
    type: 'word',
    title: filename.replace(/\.[^/.]+$/, '') || 'Document',
    blocks
  };
}

async function parseNumberingMap(zip) {
  const numMap = {};
  const numFile = zip.file('word/numbering.xml');
  if (!numFile) return numMap;

  const xml = await numFile.async('string');
  const ast = parseXml(xml);
  if (!ast) return numMap;

  const abstractFormats = {};
  for (const abs of findChildren(ast, 'abstractNum')) {
    const absId = getAttr(abs, 'abstractNumId');
    const lvl = findChild(abs, 'lvl');
    const numFmt = lvl ? findChild(lvl, 'numFmt') : null;
    const fmtVal = numFmt ? getAttr(numFmt, 'val') : 'bullet';
    if (absId) {
      abstractFormats[absId] = fmtVal === 'bullet' ? 'ul' : 'ol';
    }
  }

  for (const num of findChildren(ast, 'num')) {
    const numId = getAttr(num, 'numId');
    const absRef = findChild(num, 'abstractNumId');
    const absId = absRef ? getAttr(absRef, 'val') : null;
    if (numId) {
      numMap[numId] = abstractFormats[absId] || 'ul';
    }
  }
  return numMap;
}

function parseParagraphNode(pNode, relsMap, mediaDataUrls, numIdToListType) {
  const pPr = findChild(pNode, 'pPr');
  let style = 'normal';
  let align = 'left';
  let listType = null;

  if (pPr) {
    const pStyle = findChild(pPr, 'pStyle');
    const styleVal = (pStyle ? getAttr(pStyle, 'val') : '') || '';
    const lower = styleVal.toLowerCase();
    if (lower.includes('heading1') || lower === 'h1' || lower === 'title') style = 'h1';
    else if (lower.includes('heading2') || lower === 'h2' || lower === 'subtitle') style = 'h2';
    else if (lower.includes('heading3') || lower === 'h3') style = 'h3';

    const jc = findChild(pPr, 'jc');
    const jcVal = jc ? getAttr(jc, 'val') : null;
    if (jcVal === 'center' || jcVal === 'right' || jcVal === 'both' || jcVal === 'justify') {
      align = jcVal === 'both' ? 'justify' : jcVal;
    }

    const numPr = findChild(pPr, 'numPr');
    if (numPr) {
      const numIdNode = findChild(numPr, 'numId');
      const numId = numIdNode ? getAttr(numIdNode, 'val') : null;
      if (numId && numId !== '0') {
        listType = numIdToListType[numId] || 'ul';
      }
    }
  }

  const runs = [];
  const extractedImages = [];

  for (const child of pNode.children) {
    if (child.localName === 'r') {
      const parsedRun = parseRunNode(child, relsMap, mediaDataUrls);
      for (const item of parsedRun) {
        if (item.kind === 'image') {
          extractedImages.push(item);
        } else {
          runs.push(item);
        }
      }
    } else if (child.localName === 'hyperlink') {
      const rId = getAttr(child, 'id');
      const href = rId && relsMap[rId] ? relsMap[rId].target : null;
      for (const rNode of findChildren(child, 'r')) {
        for (const item of parseRunNode(rNode, relsMap, mediaDataUrls)) {
          if (item.kind !== 'image') {
            if (href) item.href = href;
            runs.push(item);
          }
        }
      }
    }
  }

  const outBlocks = [];
  if (runs.length > 0 || extractedImages.length === 0) {
    if (listType) {
      outBlocks.push({ kind: 'listItem', listType, align, runs });
    } else {
      outBlocks.push({ kind: 'paragraph', style, align, runs });
    }
  }

  for (const img of extractedImages) {
    outBlocks.push({ kind: 'image', src: img.src, alt: img.alt || 'Embedded Image', align });
  }

  return outBlocks;
}

function parseRunNode(rNode, relsMap, mediaDataUrls) {
  const items = [];
  const rPr = findChild(rNode, 'rPr');
  const styleProps = {};

  if (rPr) {
    const b = findChild(rPr, 'b');
    if (b && getAttr(b, 'val') !== '0' && getAttr(b, 'val') !== 'false') styleProps.bold = true;

    const i = findChild(rPr, 'i');
    if (i && getAttr(i, 'val') !== '0' && getAttr(i, 'val') !== 'false') styleProps.italic = true;

    const u = findChild(rPr, 'u');
    if (u && getAttr(u, 'val') !== 'none') styleProps.underline = true;

    const strike = findChild(rPr, 'strike') || findChild(rPr, 'dstrike');
    if (strike && getAttr(strike, 'val') !== '0') styleProps.strike = true;

    const color = findChild(rPr, 'color');
    if (color) {
      const hex = normalizeHexColor(getAttr(color, 'val'));
      if (hex && hex !== '#AUTO') styleProps.color = hex;
    }

    const highlight = findChild(rPr, 'highlight');
    if (highlight) {
      const hVal = getAttr(highlight, 'val');
      if (hVal && hVal !== 'none') {
        styleProps.bg = mapHighlightNameToHex(hVal);
      }
    }

    const sz = findChild(rPr, 'sz');
    if (sz) {
      const halfPts = parseInt(getAttr(sz, 'val'), 10);
      if (Number.isFinite(halfPts) && halfPts > 0) {
        styleProps.fontSize = Math.round(halfPts / 2);
      }
    }
  }

  // Check for embedded images inside w:drawing or w:pict
  const blips = findAll(rNode, 'blip');
  for (const blip of blips) {
    const rId = getAttr(blip, 'embed') || getAttr(blip, 'link');
    if (rId && mediaDataUrls[rId]) {
      items.push({ kind: 'image', src: mediaDataUrls[rId], alt: 'Image' });
    }
  }

  let text = '';
  for (const child of rNode.children) {
    if (child.localName === 't' || child.localName === 'delText') {
      text += getNodeText(child);
    } else if (child.localName === 'tab') {
      text += '    ';
    } else if (child.localName === 'br') {
      text += '\n';
    }
  }

  if (text !== '') {
    items.push({ text, ...styleProps });
  }
  return items;
}

function mapHighlightNameToHex(name) {
  const map = {
    yellow: '#FEF08A',
    green: '#BBF7D0',
    cyan: '#A5F3FC',
    magenta: '#F5D0FE',
    blue: '#BFDBFE',
    red: '#FECACA',
    darkYellow: '#FDE047',
    lightGray: '#E5E7EB'
  };
  return map[name] || normalizeHexColor(name, '#FEF08A');
}

function parseTableNode(tblNode, relsMap, mediaDataUrls) {
  const rows = [];
  const trNodes = findChildren(tblNode, 'tr');
  trNodes.forEach((tr, rIdx) => {
    const rowCells = [];
    for (const tc of findChildren(tr, 'tc')) {
      const runs = [];
      for (const p of findChildren(tc, 'p')) {
        const parsed = parseParagraphNode(p, relsMap, mediaDataUrls, {});
        for (const blk of parsed) {
          if (blk.runs && blk.runs.length) {
            if (runs.length > 0) runs.push({ text: '\n' });
            runs.push(...blk.runs);
          }
        }
      }
      rowCells.push({
        header: rIdx === 0,
        runs: runs.length ? runs : [{ text: '' }]
      });
    }
    if (rowCells.length > 0) rows.push(rowCells);
  });
  return { kind: 'table', rows };
}

// --- HTML Conversion for WYSIWYG Editor ---

export function blocksToHtml(blocks) {
  if (!Array.isArray(blocks) || blocks.length === 0) {
    return '<p><br></p>';
  }

  const out = [];
  let activeList = null;

  const closeList = () => {
    if (activeList) {
      out.push(`</${activeList}>`);
      activeList = null;
    }
  };

  for (const blk of blocks) {
    if (blk.kind === 'listItem') {
      const tag = blk.listType === 'ol' ? 'ol' : 'ul';
      if (activeList !== tag) {
        closeList();
        out.push(`<${tag}>`);
        activeList = tag;
      }
      const alignAttr = blk.align && blk.align !== 'left' ? ` style="text-align:${blk.align}"` : '';
      out.push(`<li${alignAttr}>${runsToHtml(blk.runs)}</li>`);
      continue;
    }

    closeList();

    if (blk.kind === 'image') {
      const alignStyle = blk.align === 'center' ? 'text-align:center;' : blk.align === 'right' ? 'text-align:right;' : '';
      out.push(`<p style="${alignStyle}"><img src="${escapeXml(blk.src)}" alt="${escapeXml(blk.alt || 'Image')}" style="max-width:100%;height:auto;border-radius:4px;" /></p>`);
      continue;
    }

    if (blk.kind === 'table') {
      out.push('<table class="doc-table"><tbody>');
      for (const row of blk.rows || []) {
        out.push('<tr>');
        for (const cell of row) {
          const tag = cell.header ? 'th' : 'td';
          out.push(`<${tag}>${runsToHtml(cell.runs)}</${tag}>`);
        }
        out.push('</tr>');
      }
      out.push('</tbody></table>');
      continue;
    }

    const tag = blk.style === 'h1' ? 'h1' : blk.style === 'h2' ? 'h2' : blk.style === 'h3' ? 'h3' : 'p';
    const alignAttr = blk.align && blk.align !== 'left' ? ` style="text-align:${blk.align}"` : '';
    const inner = runsToHtml(blk.runs);
    out.push(`<${tag}${alignAttr}>${inner || '<br>'}</${tag}>`);
  }

  closeList();
  return out.join('\n');
}

function runsToHtml(runs) {
  if (!Array.isArray(runs) || runs.length === 0) return '';
  return runs
    .map((r) => {
      let html = escapeXml(r.text || '').replace(/\n/g, '<br>');
      if (!html) return '';
      const styles = [];
      if (r.color) styles.push(`color:${r.color}`);
      if (r.bg) styles.push(`background-color:${r.bg}`);
      if (r.fontSize) styles.push(`font-size:${r.fontSize}pt`);

      if (r.bold) html = `<strong>${html}</strong>`;
      if (r.italic) html = `<em>${html}</em>`;
      if (r.underline) html = `<u>${html}</u>`;
      if (r.strike) html = `<s>${html}</s>`;
      if (styles.length > 0) html = `<span style="${styles.join(';')}">${html}</span>`;
      if (r.href) html = `<a href="${escapeXml(r.href)}" target="_blank" rel="noopener">${html}</a>`;
      return html;
    })
    .join('');
}

/**
 * Converts HTML produced by the WYSIWYG contenteditable editor back into structured blocks.
 * Works both in Browser (using DOMParser if available) and in Node.js (regex/XML fallback).
 */
export function htmlToBlocks(htmlString) {
  if (!htmlString || typeof htmlString !== 'string') {
    return [{ kind: 'paragraph', style: 'normal', align: 'left', runs: [{ text: '' }] }];
  }

  if (typeof DOMParser !== 'undefined') {
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div>${htmlString}</div>`, 'text/html');
    const container = doc.body.firstElementChild;
    return domContainerToBlocks(container);
  }

  // Lightweight pure-JS fallback for Node.js tests
  return simpleHtmlToBlocks(htmlString);
}

function domContainerToBlocks(container) {
  const blocks = [];
  if (!container) return blocks;

  const extractAlign = (el) => {
    const ta = el.style?.textAlign || el.getAttribute?.('align') || '';
    if (ta === 'center' || ta === 'right' || ta === 'justify') return ta;
    return 'left';
  };

  const extractRuns = (node, inherited = {}) => {
    const runs = [];
    for (const child of node.childNodes) {
      if (child.nodeType === 3) {
        const text = child.textContent;
        if (text) runs.push({ text, ...inherited });
      } else if (child.nodeType === 1) {
        const tag = child.tagName.toLowerCase();
        if (tag === 'br') {
          runs.push({ text: '\n', ...inherited });
          continue;
        }
        if (tag === 'img') continue;

        const nextStyle = { ...inherited };
        if (tag === 'b' || tag === 'strong') nextStyle.bold = true;
        if (tag === 'i' || tag === 'em') nextStyle.italic = true;
        if (tag === 'u') nextStyle.underline = true;
        if (tag === 's' || tag === 'strike' || tag === 'del') nextStyle.strike = true;
        if (tag === 'a' && child.getAttribute('href')) nextStyle.href = child.getAttribute('href');

        const st = child.style;
        if (st) {
          if (st.fontWeight === 'bold' || Number(st.fontWeight) >= 600) nextStyle.bold = true;
          if (st.fontStyle === 'italic') nextStyle.italic = true;
          if (st.textDecoration?.includes('underline')) nextStyle.underline = true;
          if (st.textDecoration?.includes('line-through')) nextStyle.strike = true;
          if (st.color) {
            const hex = cssColorToHex(st.color);
            if (hex) nextStyle.color = hex;
          }
          if (st.backgroundColor && st.backgroundColor !== 'transparent') {
            const hex = cssColorToHex(st.backgroundColor);
            if (hex) nextStyle.bg = hex;
          }
          if (st.fontSize) {
            const ptMatch = /^(\d+(?:\.\d+)?)pt$/i.exec(st.fontSize.trim());
            const pxMatch = /^(\d+(?:\.\d+)?)px$/i.exec(st.fontSize.trim());
            if (ptMatch) nextStyle.fontSize = Math.round(Number(ptMatch[1]));
            else if (pxMatch) nextStyle.fontSize = Math.round(Number(pxMatch[1]) * 0.75);
          }
        }
        runs.push(...extractRuns(child, nextStyle));
      }
    }
    return runs;
  };

  for (const child of container.childNodes) {
    if (child.nodeType === 3) {
      const txt = child.textContent.trim();
      if (txt) {
        blocks.push({ kind: 'paragraph', style: 'normal', align: 'left', runs: [{ text: txt }] });
      }
      continue;
    }
    if (child.nodeType !== 1) continue;

    const tag = child.tagName.toLowerCase();
    if (tag === 'ul' || tag === 'ol') {
      for (const li of child.querySelectorAll(':scope > li')) {
        blocks.push({
          kind: 'listItem',
          listType: tag,
          align: extractAlign(li),
          runs: extractRuns(li)
        });
      }
    } else if (tag === 'table') {
      const rows = [];
      for (const tr of child.querySelectorAll('tr')) {
        const rowCells = [];
        for (const cell of tr.querySelectorAll('th, td')) {
          rowCells.push({
            header: cell.tagName.toLowerCase() === 'th',
            runs: extractRuns(cell)
          });
        }
        if (rowCells.length) rows.push(rowCells);
      }
      if (rows.length) blocks.push({ kind: 'table', rows });
    } else {
      const imgs = child.querySelectorAll ? child.querySelectorAll('img') : [];
      const align = extractAlign(child);
      const runs = extractRuns(child);
      const style = tag === 'h1' ? 'h1' : tag === 'h2' ? 'h2' : tag === 'h3' ? 'h3' : 'normal';
      if (runs.length > 0 || imgs.length === 0) {
        blocks.push({ kind: 'paragraph', style, align, runs });
      }
      for (const img of imgs) {
        const src = img.getAttribute('src');
        if (src) {
          blocks.push({ kind: 'image', src, alt: img.getAttribute('alt') || 'Image', align });
        }
      }
    }
  }

  return blocks.length ? blocks : [{ kind: 'paragraph', style: 'normal', align: 'left', runs: [{ text: '' }] }];
}

function cssColorToHex(colorStr) {
  if (!colorStr) return null;
  const trimmed = colorStr.trim();
  if (trimmed.startsWith('#')) return normalizeHexColor(trimmed);
  const rgbMatch = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i.exec(trimmed);
  if (rgbMatch) {
    const toHex = (n) => Math.max(0, Math.min(255, Number(n))).toString(16).padStart(2, '0').toUpperCase();
    return `#${toHex(rgbMatch[1])}${toHex(rgbMatch[2])}${toHex(rgbMatch[3])}`;
  }
  return null;
}

function simpleHtmlToBlocks(htmlString) {
  const blocks = [];
  const blockRe = /<(h1|h2|h3|p|li)([^>]*)>([\s\S]*?)<\/\1>/gi;
  let match;
  while ((match = blockRe.exec(htmlString)) !== null) {
    const tag = match[1].toLowerCase();
    const inner = decodeXmlEntities(match[3].replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, ''));
    if (tag === 'li') {
      blocks.push({ kind: 'listItem', listType: 'ul', align: 'left', runs: [{ text: inner }] });
    } else {
      blocks.push({
        kind: 'paragraph',
        style: tag === 'p' ? 'normal' : tag,
        align: 'left',
        runs: [{ text: inner }]
      });
    }
  }
  return blocks.length ? blocks : [{ kind: 'paragraph', style: 'normal', align: 'left', runs: [{ text: decodeXmlEntities(htmlString.replace(/<[^>]+>/g, '')) }] }];
}

// --- OOXML .docx Export ---

export async function exportDocxBuffer(docModel, jszipLib = null) {
  const JSZip = resolveJSZip(jszipLib);
  const zip = new JSZip();

  const mediaEntries = [];
  const relEntries = [
    { id: 'rId1', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles', target: 'styles.xml' },
    { id: 'rId2', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering', target: 'numbering.xml' }
  ];
  let nextRelIdx = 3;
  const mediaExtensions = new Set();

  const allocateImageRel = (dataUrl) => {
    const parsed = dataUrlToBytes(dataUrl);
    if (!parsed) return null;
    const idx = mediaEntries.length + 1;
    const filename = `image${idx}.${parsed.ext}`;
    mediaExtensions.add(parsed.ext);
    mediaEntries.push({ filename, bytes: parsed.bytes });
    const rId = `rId${nextRelIdx++}`;
    relEntries.push({
      id: rId,
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
      target: `media/${filename}`
    });
    return rId;
  };

  const allocateHyperlinkRel = (href) => {
    const rId = `rId${nextRelIdx++}`;
    relEntries.push({
      id: rId,
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
      target: href,
      targetMode: 'External'
    });
    return rId;
  };

  const bodyXmlParts = [];
  let imageDocPrId = 1;

  for (const blk of docModel.blocks || []) {
    if (blk.kind === 'image') {
      const rId = allocateImageRel(blk.src);
      if (rId) {
        bodyXmlParts.push(buildImageParagraphXml(rId, imageDocPrId++, blk.align || 'left', blk.alt || 'Image'));
      }
      continue;
    }

    if (blk.kind === 'table') {
      bodyXmlParts.push(buildTableXml(blk, allocateHyperlinkRel));
      continue;
    }

    bodyXmlParts.push(buildParagraphXml(blk, allocateHyperlinkRel));
  }

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    ${bodyXmlParts.join('\n    ')}
    <w:sectPr>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${relEntries.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${escapeXml(r.target)}"${r.targetMode ? ` TargetMode="${r.targetMode}"` : ''}/>`).join('\n  ')}
</Relationships>`;

  const extraMediaDefaults = Array.from(mediaExtensions).map((ext) => {
    const ct = ext === 'jpg' || ext === 'jpeg' ? 'image/jpeg' : `image/${ext}`;
    return `<Default Extension="${ext}" ContentType="${ct}"/>`;
  }).join('\n  ');

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${extraMediaDefaults}
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
</Types>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  zip.file('[Content_Types].xml', contentTypesXml);
  zip.file('_rels/.rels', rootRelsXml);
  zip.file('word/document.xml', documentXml);
  zip.file('word/_rels/document.xml.rels', relsXml);
  zip.file('word/styles.xml', buildStylesXml());
  zip.file('word/numbering.xml', buildNumberingXml());

  for (const media of mediaEntries) {
    zip.file(`word/media/${media.filename}`, media.bytes);
  }

  return await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

function buildParagraphXml(blk, allocateHyperlinkRel) {
  const pPrParts = [];
  if (blk.kind === 'listItem') {
    const numId = blk.listType === 'ol' ? '2' : '1';
    pPrParts.push(`<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr>`);
  } else if (blk.style === 'h1') {
    pPrParts.push('<w:pStyle w:val="Heading1"/>');
  } else if (blk.style === 'h2') {
    pPrParts.push('<w:pStyle w:val="Heading2"/>');
  } else if (blk.style === 'h3') {
    pPrParts.push('<w:pStyle w:val="Heading3"/>');
  }

  if (blk.align && blk.align !== 'left') {
    const jc = blk.align === 'justify' ? 'both' : blk.align;
    pPrParts.push(`<w:jc w:val="${jc}"/>`);
  }

  const pPr = pPrParts.length ? `<w:pPr>${pPrParts.join('')}</w:pPr>` : '';
  const runsXml = (blk.runs || []).map((r) => buildRunXml(r, allocateHyperlinkRel)).join('');
  return `<w:p>${pPr}${runsXml}</w:p>`;
}

function buildRunXml(run, allocateHyperlinkRel) {
  const rPrParts = [];
  if (run.bold) rPrParts.push('<w:b/>');
  if (run.italic) rPrParts.push('<w:i/>');
  if (run.underline || run.href) rPrParts.push('<w:u w:val="single"/>');
  if (run.strike) rPrParts.push('<w:strike/>');
  if (run.color) {
    rPrParts.push(`<w:color w:val="${run.color.replace('#', '')}"/>`);
  } else if (run.href) {
    rPrParts.push('<w:color w:val="185ABD"/>');
  }
  if (run.bg) {
    rPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${run.bg.replace('#', '')}"/>`);
  }
  if (run.fontSize) {
    const halfPts = Math.max(12, Math.round(run.fontSize * 2));
    rPrParts.push(`<w:sz w:val="${halfPts}"/><w:szCs w:val="${halfPts}"/>`);
  }

  const rPr = rPrParts.length ? `<w:rPr>${rPrParts.join('')}</w:rPr>` : '';
  const lines = String(run.text ?? '').split('\n');
  const contentXml = lines
    .map((line, idx) => {
      const tXml = `<w:t xml:space="preserve">${escapeXml(line)}</w:t>`;
      return idx > 0 ? `<w:br/>${tXml}` : tXml;
    })
    .join('');

  const runXml = `<w:r>${rPr}${contentXml}</w:r>`;
  if (run.href && allocateHyperlinkRel) {
    const rId = allocateHyperlinkRel(run.href);
    return `<w:hyperlink r:id="${rId}">${runXml}</w:hyperlink>`;
  }
  return runXml;
}

function buildTableXml(blk, allocateHyperlinkRel) {
  const rowsXml = (blk.rows || [])
    .map((row) => {
      const cellsXml = row
        .map((cell) => {
          const shd = cell.header ? '<w:shd w:val="clear" w:color="auto" w:fill="EBF3FC"/>' : '';
          const pXml = buildParagraphXml({ kind: 'paragraph', style: 'normal', align: 'left', runs: cell.runs || [] }, allocateHyperlinkRel);
          return `<w:tc><w:tcPr>${shd}<w:tcMar><w:top w:w="90" w:type="dxa"/><w:left w:w="130" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/><w:right w:w="130" w:type="dxa"/></w:tcMar></w:tcPr>${pXml}</w:tc>`;
        })
        .join('');
      return `<w:tr>${cellsXml}</w:tr>`;
    })
    .join('');

  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="9360" w:type="dxa"/>
      <w:tblBorders>
        <w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
        <w:left w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
        <w:bottom w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
        <w:right w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
      </w:tblBorders>
    </w:tblPr>
    ${rowsXml}
  </w:tbl>`;
}

function buildImageParagraphXml(rId, docPrId, align, alt) {
  const jc = align && align !== 'left' ? `<w:jc w:val="${align === 'justify' ? 'center' : align}"/>` : '';
  const cx = 4572000; // ~5 inches
  const cy = 2857500; // ~3.1 inches
  return `<w:p>
    ${jc ? `<w:pPr>${jc}</w:pPr>` : ''}
    <w:r>
      <w:drawing>
        <wp:inline distT="0" distB="0" distL="0" distR="0">
          <wp:extent cx="${cx}" cy="${cy}"/>
          <wp:docPr id="${docPrId}" name="${escapeXml(alt)}"/>
          <a:graphic>
            <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:pic>
                <pic:nvPicPr>
                  <pic:cNvPr id="${docPrId}" name="${escapeXml(alt)}"/>
                  <pic:cNvPicPr/>
                </pic:nvPicPr>
                <pic:blipFill>
                  <a:blip r:embed="${rId}"/>
                  <a:stretch><a:fillRect/></a:stretch>
                </pic:blipFill>
                <pic:spPr>
                  <a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                </pic:spPr>
              </pic:pic>
            </a:graphicData>
          </a:graphic>
        </wp:inline>
      </w:drawing>
    </w:r>
  </w:p>`;
}

function buildStylesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr>
    <w:pPr><w:spacing w:after="140" w:line="276" w:lineRule="auto"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:spacing w:before="240" w:after="120"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="40"/><w:color w:val="0F172A"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:spacing w:before="200" w:after="100"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="32"/><w:color w:val="1E293B"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:spacing w:before="160" w:after="80"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="26"/><w:color w:val="334155"/></w:rPr>
  </w:style>
</w:styles>`;
}

function buildNumberingXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="bullet"/>
      <w:lvlText w:val="•"/>
      <w:lvlJc w:val="left"/>
      <w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
    </w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="2">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="%1."/>
      <w:lvlJc w:val="left"/>
      <w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>
</w:numbering>`;
}

export function exportWordHtml(docModel) {
  const title = escapeXml(docModel.title || 'Document');
  const bodyHtml = blocksToHtml(docModel.blocks);
  return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <title>${title}</title>
  <style>
    body { font-family: Calibri, Arial, sans-serif; max-width: 800px; margin: 40px auto; padding: 0 24px; color: #1e293b; line-height: 1.6; }
    table { border-collapse: collapse; width: 100%; margin: 16px 0; }
    th, td { border: 1px solid #cbd5e1; padding: 8px 12px; text-align: left; }
    th { background: #ebf3fc; }
  </style>
</head>
<body>
${bodyHtml}
</body>
</html>`;
}
