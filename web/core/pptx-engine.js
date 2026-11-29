/**
 * PowerPoint (.pptx) OOXML Engine.
 * Parses .pptx ZIP archives into an editable slide/element model with speaker notes & images,
 * and serializes edited presentations back into valid .pptx OOXML archives.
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
  dataUrlToBytes
} from './ooxml-utils.js';

const DEFAULT_SLIDE_W = 12192000; // 16:9 widescreen (13.333 in)
const DEFAULT_SLIDE_H = 6858000;  // 7.5 in

function resolveJSZip(jszipLib) {
  const lib = jszipLib || (typeof globalThis !== 'undefined' ? globalThis.JSZip : null);
  if (!lib) {
    throw new Error('JSZip library is not loaded.');
  }
  return lib;
}

function uid(prefix = 'el') {
  return `${prefix}_${Math.random().toString(36).slice(2, 9)}`;
}

export function createBlankPresentation(title = 'Untitled_Presentation') {
  return {
    type: 'powerpoint',
    title,
    slideWidthEmu: DEFAULT_SLIDE_W,
    slideHeightEmu: DEFAULT_SLIDE_H,
    activeSlideIndex: 0,
    slides: [
      {
        id: uid('slide'),
        bg: '#FFFFFF',
        notes: 'Opening title slide.',
        elements: [
          {
            id: uid('el'),
            kind: 'text',
            shapeType: 'textbox',
            x: 8,
            y: 26,
            w: 84,
            h: 22,
            text: title.replace(/_/g, ' '),
            fontSize: 40,
            bold: true,
            italic: false,
            color: '#0F172A',
            fill: '',
            borderColor: '',
            align: 'center'
          },
          {
            id: uid('el'),
            kind: 'text',
            shapeType: 'textbox',
            x: 16,
            y: 52,
            w: 68,
            h: 14,
            text: 'Click to edit subtitle or add new elements',
            fontSize: 20,
            bold: false,
            italic: false,
            color: '#475569',
            fill: '',
            borderColor: '',
            align: 'center'
          }
        ]
      }
    ]
  };
}

export function createSamplePresentation() {
  return {
    type: 'powerpoint',
    title: 'Quarterly_Review_Deck',
    slideWidthEmu: DEFAULT_SLIDE_W,
    slideHeightEmu: DEFAULT_SLIDE_H,
    activeSlideIndex: 0,
    slides: [
      {
        id: uid('slide'),
        bg: '#0F172A',
        notes: 'Welcome everyone to the Q4 product review.',
        elements: [
          {
            id: uid('el'),
            kind: 'shape',
            shapeType: 'roundRect',
            x: 7,
            y: 12,
            w: 22,
            h: 8,
            text: 'Q4 BUSINESS REVIEW',
            fontSize: 13,
            bold: true,
            italic: false,
            color: '#FFFFFF',
            fill: '#C43E1C',
            borderColor: '',
            align: 'center'
          },
          {
            id: uid('el'),
            kind: 'text',
            shapeType: 'textbox',
            x: 7,
            y: 28,
            w: 86,
            h: 24,
            text: 'Product Growth & Mobile Roadmap',
            fontSize: 42,
            bold: true,
            italic: false,
            color: '#FFFFFF',
            fill: '',
            borderColor: '',
            align: 'left'
          },
          {
            id: uid('el'),
            kind: 'text',
            shapeType: 'textbox',
            x: 7,
            y: 56,
            w: 75,
            h: 14,
            text: 'Offline-first workflows across Web and Android platforms',
            fontSize: 20,
            bold: false,
            italic: false,
            color: '#CBD5E1',
            fill: '',
            borderColor: '',
            align: 'left'
          }
        ]
      },
      {
        id: uid('slide'),
        bg: '#FFFFFF',
        notes: 'Walk through the three core pillars and key metrics.',
        elements: [
          {
            id: uid('el'),
            kind: 'text',
            shapeType: 'textbox',
            x: 6,
            y: 7,
            w: 88,
            h: 13,
            text: 'Key Highlights & Milestones',
            fontSize: 30,
            bold: true,
            italic: false,
            color: '#0F172A',
            fill: '',
            borderColor: '',
            align: 'left'
          },
          {
            id: uid('el'),
            kind: 'shape',
            shapeType: 'roundRect',
            x: 6,
            y: 26,
            w: 27,
            h: 56,
            text: '1. Fast Open\n\nLoad XLSX, DOCX, and PPTX directly from local device storage.',
            fontSize: 17,
            bold: false,
            italic: false,
            color: '#1E293B',
            fill: '#F1F5F9',
            borderColor: '#CBD5E1',
            align: 'left'
          },
          {
            id: uid('el'),
            kind: 'shape',
            shapeType: 'roundRect',
            x: 36.5,
            y: 26,
            w: 27,
            h: 56,
            text: '2. Live Editing\n\nEdit formulas, rich paragraphs, tables, shapes, and speaker notes.',
            fontSize: 17,
            bold: false,
            italic: false,
            color: '#1E293B',
            fill: '#FFF7ED',
            borderColor: '#FDBA74',
            align: 'left'
          },
          {
            id: uid('el'),
            kind: 'shape',
            shapeType: 'roundRect',
            x: 67,
            y: 26,
            w: 27,
            h: 56,
            text: '3. Custom Save\n\nExport with your own custom filename to Web or Android Downloads.',
            fontSize: 17,
            bold: false,
            italic: false,
            color: '#1E293B',
            fill: '#ECFDF5',
            borderColor: '#6EE7B7',
            align: 'left'
          }
        ]
      }
    ]
  };
}

/**
 * Parses a .pptx ArrayBuffer / Uint8Array into an editable presentation deck.
 */
export async function parsePptxBuffer(buffer, filename = 'Presentation.pptx', jszipLib = null) {
  const JSZip = resolveJSZip(jszipLib);
  const zip = await JSZip.loadAsync(buffer);

  const presFile = zip.file('ppt/presentation.xml');
  if (!presFile) {
    throw new Error('Invalid .pptx archive: missing ppt/presentation.xml');
  }

  const presAst = parseXml(await presFile.async('string'));
  const sldSz = findChild(presAst, 'sldSz');
  const slideWidthEmu = parseInt(getAttr(sldSz, 'cx'), 10) || DEFAULT_SLIDE_W;
  const slideHeightEmu = parseInt(getAttr(sldSz, 'cy'), 10) || DEFAULT_SLIDE_H;

  // Resolve slide paths via presentation.xml.rels
  const presRels = {};
  const presRelsFile = zip.file('ppt/_rels/presentation.xml.rels');
  if (presRelsFile) {
    const relsAst = parseXml(await presRelsFile.async('string'));
    for (const rel of findChildren(relsAst, 'Relationship')) {
      const id = getAttr(rel, 'Id');
      const target = getAttr(rel, 'Target');
      if (id && target) {
        presRels[id] = normalizeZipTarget('ppt/', target);
      }
    }
  }

  const slidePaths = [];
  const sldIdLst = findChild(presAst, 'sldIdLst');
  if (sldIdLst) {
    for (const sldId of findChildren(sldIdLst, 'sldId')) {
      const rId = getAttr(sldId, 'id') || getAttr(sldId, 'r:id');
      if (rId && presRels[rId]) {
        slidePaths.push(presRels[rId]);
      }
    }
  }

  if (slidePaths.length === 0) {
    // Fallback: collect ppt/slides/slide*.xml sorted numerically
    const found = Object.keys(zip.files)
      .filter((p) => /^ppt\/slides\/slide\d+\.xml$/i.test(p))
      .sort((a, b) => {
        const na = parseInt(a.match(/(\d+)/)[1], 10);
        const nb = parseInt(b.match(/(\d+)/)[1], 10);
        return na - nb;
      });
    slidePaths.push(...found);
  }

  const slides = [];
  for (const slidePath of slidePaths) {
    const sFile = zip.file(slidePath);
    if (!sFile) continue;
    const slideXml = await sFile.async('string');
    const slideAst = parseXml(slideXml);

    const slideRelPath = slidePath.replace('ppt/slides/', 'ppt/slides/_rels/') + '.rels';
    const slideRels = {};
    const sRelFile = zip.file(slideRelPath);
    if (sRelFile) {
      const sRelAst = parseXml(await sRelFile.async('string'));
      for (const rel of findChildren(sRelAst, 'Relationship')) {
        const id = getAttr(rel, 'Id');
        const target = getAttr(rel, 'Target');
        const type = getAttr(rel, 'Type') || '';
        if (id && target) {
          slideRels[id] = { path: normalizeZipTarget('ppt/slides/', target), type };
        }
      }
    }

    const mediaMap = {};
    let notesText = '';

    for (const [rId, rel] of Object.entries(slideRels)) {
      if (rel.type.includes('/image')) {
        const mf = zip.file(rel.path);
        if (mf) {
          const bytes = await mf.async('uint8array');
          mediaMap[rId] = `data:${mimeFromImageFilename(rel.path)};base64,${uint8ToBase64(bytes)}`;
        }
      } else if (rel.type.includes('/notesSlide')) {
        const nf = zip.file(rel.path);
        if (nf) {
          notesText = extractNotesText(await nf.async('string'));
        }
      }
    }

    const parsedSlide = parseSlideAst(slideAst, slideWidthEmu, slideHeightEmu, mediaMap);
    parsedSlide.notes = notesText;
    slides.push(parsedSlide);
  }

  return {
    type: 'powerpoint',
    title: filename.replace(/\.[^/.]+$/, '') || 'Presentation',
    slideWidthEmu,
    slideHeightEmu,
    activeSlideIndex: 0,
    slides: slides.length ? slides : createBlankPresentation(filename).slides
  };
}

function normalizeZipTarget(baseDir, target) {
  if (target.startsWith('/')) return target.slice(1);
  const stack = baseDir.split('/').filter(Boolean);
  for (const part of target.split('/')) {
    if (!part || part === '.') continue;
    if (part === '..') stack.pop();
    else stack.push(part);
  }
  return stack.join('/');
}

function extractNotesText(notesXml) {
  const ast = parseXml(notesXml);
  if (!ast) return '';
  const paragraphs = [];
  for (const p of findAll(ast, 'p')) {
    const txt = findAll(p, 't').map((t) => getNodeText(t)).join('');
    if (txt.trim()) paragraphs.push(txt);
  }
  return paragraphs.join('\n').trim();
}

function parseSlideAst(slideAst, slideW, slideH, mediaMap) {
  const cSld = findChild(slideAst, 'cSld');
  let bg = '#FFFFFF';

  if (cSld) {
    const bgNode = findChild(cSld, 'bg');
    if (bgNode) {
      const srgb = findAll(bgNode, 'srgbClr')[0];
      if (srgb) {
        bg = normalizeHexColor(getAttr(srgb, 'val'), '#FFFFFF');
      }
    }
  }

  const spTree = cSld ? findChild(cSld, 'spTree') : null;
  const elements = [];

  if (spTree) {
    for (const node of spTree.children) {
      if (node.localName === 'sp') {
        const el = parseShapeElement(node, slideW, slideH);
        if (el) elements.push(el);
      } else if (node.localName === 'pic') {
        const el = parsePictureElement(node, slideW, slideH, mediaMap);
        if (el) elements.push(el);
      } else if (node.localName === 'graphicFrame') {
        const el = parseTableElement(node, slideW, slideH);
        if (el) elements.push(el);
      }
    }
  }

  return {
    id: uid('slide'),
    bg,
    notes: '',
    elements
  };
}

function parseXfrmRect(spPr, slideW, slideH) {
  const xfrm = spPr ? findChild(spPr, 'xfrm') : null;
  const off = xfrm ? findChild(xfrm, 'off') : null;
  const ext = xfrm ? findChild(xfrm, 'ext') : null;
  const xEmu = parseInt(getAttr(off, 'x'), 10);
  const yEmu = parseInt(getAttr(off, 'y'), 10);
  const wEmu = parseInt(getAttr(ext, 'cx'), 10);
  const hEmu = parseInt(getAttr(ext, 'cy'), 10);

  if (!Number.isFinite(wEmu) || wEmu <= 0 || !Number.isFinite(hEmu) || hEmu <= 0) {
    return { x: 10, y: 15, w: 80, h: 20 };
  }

  return {
    x: round2((Math.max(0, xEmu || 0) / slideW) * 100),
    y: round2((Math.max(0, yEmu || 0) / slideH) * 100),
    w: round2(Math.max(4, Math.min(100, (wEmu / slideW) * 100))),
    h: round2(Math.max(4, Math.min(100, (hEmu / slideH) * 100)))
  };
}

function round2(n) {
  return Math.round(n * 100) / 100;
}

function parseShapeElement(spNode, slideW, slideH) {
  const spPr = findChild(spNode, 'spPr');
  const rect = parseXfrmRect(spPr, slideW, slideH);
  const prstGeom = spPr ? findChild(spPr, 'prstGeom') : null;
  const prst = getAttr(prstGeom, 'prst') || 'rect';

  let fill = '';
  if (spPr) {
    const solidFill = findChild(spPr, 'solidFill');
    const srgb = solidFill ? findChild(solidFill, 'srgbClr') : null;
    if (srgb) fill = normalizeHexColor(getAttr(srgb, 'val'), '');
  }

  let borderColor = '';
  const ln = spPr ? findChild(spPr, 'ln') : null;
  if (ln) {
    const lnFill = findChild(ln, 'solidFill');
    const srgb = lnFill ? findChild(lnFill, 'srgbClr') : null;
    if (srgb) borderColor = normalizeHexColor(getAttr(srgb, 'val'), '');
  }

  const txBody = findChild(spNode, 'txBody');
  const lines = [];
  let fontSize = 18;
  let bold = false;
  let italic = false;
  let color = '#0F172A';
  let align = 'left';

  if (txBody) {
    const pNodes = findChildren(txBody, 'p');
    pNodes.forEach((p, idx) => {
      if (idx === 0) {
        const pPr = findChild(p, 'pPr');
        const algn = pPr ? getAttr(pPr, 'algn') : null;
        if (algn === 'ctr') align = 'center';
        else if (algn === 'r') align = 'right';
      }

      const rNodes = findChildren(p, 'r');
      let lineText = '';
      rNodes.forEach((r, rIdx) => {
        if (idx === 0 && rIdx === 0) {
          const rPr = findChild(r, 'rPr');
          if (rPr) {
            if (getAttr(rPr, 'b') === '1') bold = true;
            if (getAttr(rPr, 'i') === '1') italic = true;
            const sz = parseInt(getAttr(rPr, 'sz'), 10);
            if (Number.isFinite(sz) && sz > 0) fontSize = Math.round(sz / 100);
            const sf = findChild(rPr, 'solidFill');
            const srgb = sf ? findChild(sf, 'srgbClr') : null;
            if (srgb) color = normalizeHexColor(getAttr(srgb, 'val'), '#0F172A');
          }
        }
        for (const t of findChildren(r, 't')) {
          lineText += getNodeText(t);
        }
      });
      lines.push(lineText);
    });
  }

  const text = lines.join('\n').trimEnd();
  if (!text && !fill && !borderColor) return null;

  const isShape = Boolean(fill || borderColor || prst === 'ellipse' || prst === 'roundRect');
  const shapeType = prst === 'ellipse' ? 'ellipse' : prst === 'roundRect' ? 'roundRect' : isShape ? 'rect' : 'textbox';

  return {
    id: uid('el'),
    kind: isShape ? 'shape' : 'text',
    shapeType,
    ...rect,
    text,
    fontSize,
    bold,
    italic,
    color,
    fill,
    borderColor,
    align
  };
}

function parsePictureElement(picNode, slideW, slideH, mediaMap) {
  const spPr = findChild(picNode, 'spPr');
  const rect = parseXfrmRect(spPr, slideW, slideH);
  const blip = findAll(picNode, 'blip')[0];
  const rId = blip ? getAttr(blip, 'embed') || getAttr(blip, 'link') : null;
  if (!rId || !mediaMap[rId]) return null;

  return {
    id: uid('img'),
    kind: 'image',
    ...rect,
    src: mediaMap[rId],
    alt: 'Slide Image'
  };
}

function parseTableElement(gfNode, slideW, slideH) {
  const xfrm = findChild(gfNode, 'xfrm');
  const rect = parseXfrmRect({ children: xfrm ? [xfrm] : [] }, slideW, slideH);
  const tbl = findAll(gfNode, 'tbl')[0];
  if (!tbl) return null;

  const rows = [];
  findChildren(tbl, 'tr').forEach((tr, rIdx) => {
    const row = [];
    for (const tc of findChildren(tr, 'tc')) {
      const txt = findAll(tc, 't').map((t) => getNodeText(t)).join('');
      row.push({ text: txt, header: rIdx === 0 });
    }
    if (row.length) rows.push(row);
  });
  if (rows.length === 0) return null;

  return {
    id: uid('tbl'),
    kind: 'table',
    ...rect,
    rows
  };
}

// --- Deck Editing Operations ---

export function addSlide(deck, preset = 'titleContent') {
  const slide = {
    id: uid('slide'),
    bg: '#FFFFFF',
    notes: '',
    elements: []
  };

  if (preset === 'title') {
    slide.elements.push(
      createDefaultTextElement({ x: 8, y: 30, w: 84, h: 20, text: 'Slide Title', fontSize: 38, bold: true, align: 'center' }),
      createDefaultTextElement({ x: 18, y: 54, w: 64, h: 14, text: 'Subtitle text', fontSize: 20, color: '#64748B', align: 'center' })
    );
  } else if (preset === 'titleContent') {
    slide.elements.push(
      createDefaultTextElement({ x: 6, y: 8, w: 88, h: 13, text: 'Section Title', fontSize: 30, bold: true }),
      createDefaultTextElement({ x: 6, y: 24, w: 88, h: 64, text: '• Key point one\n• Key point two\n• Key point three', fontSize: 20, color: '#334155' })
    );
  } else if (preset === 'twoColumn') {
    slide.elements.push(
      createDefaultTextElement({ x: 6, y: 8, w: 88, h: 13, text: 'Comparison Overview', fontSize: 30, bold: true }),
      createDefaultShapeElement({ x: 6, y: 25, w: 42, h: 62, text: 'Left Column\n\nAdd details here.', fill: '#F8FAFC', borderColor: '#CBD5E1' }),
      createDefaultShapeElement({ x: 52, y: 25, w: 42, h: 62, text: 'Right Column\n\nAdd details here.', fill: '#FFF7ED', borderColor: '#FDBA74' })
    );
  }

  const insertAt = Math.min(deck.slides.length, (deck.activeSlideIndex ?? deck.slides.length - 1) + 1);
  deck.slides.splice(insertAt, 0, slide);
  deck.activeSlideIndex = insertAt;
  return slide;
}

export function duplicateSlide(deck, index) {
  const src = deck.slides[index];
  if (!src) return null;
  const copy = JSON.parse(JSON.stringify(src));
  copy.id = uid('slide');
  copy.elements.forEach((el) => { el.id = uid(el.kind); });
  deck.slides.splice(index + 1, 0, copy);
  deck.activeSlideIndex = index + 1;
  return copy;
}

export function deleteSlide(deck, index) {
  if (deck.slides.length <= 1 || !deck.slides[index]) return false;
  deck.slides.splice(index, 1);
  if (deck.activeSlideIndex >= deck.slides.length) {
    deck.activeSlideIndex = deck.slides.length - 1;
  }
  return true;
}

export function moveSlide(deck, fromIdx, toIdx) {
  if (fromIdx < 0 || fromIdx >= deck.slides.length || toIdx < 0 || toIdx >= deck.slides.length) return false;
  const [moved] = deck.slides.splice(fromIdx, 1);
  deck.slides.splice(toIdx, 0, moved);
  deck.activeSlideIndex = toIdx;
  return true;
}

export function createDefaultTextElement(overrides = {}) {
  return {
    id: uid('el'),
    kind: 'text',
    shapeType: 'textbox',
    x: 12,
    y: 25,
    w: 60,
    h: 18,
    text: 'New Text Box',
    fontSize: 22,
    bold: false,
    italic: false,
    color: '#0F172A',
    fill: '',
    borderColor: '',
    align: 'left',
    ...overrides
  };
}

export function createDefaultShapeElement(overrides = {}) {
  return {
    id: uid('shp'),
    kind: 'shape',
    shapeType: 'roundRect',
    x: 20,
    y: 30,
    w: 36,
    h: 28,
    text: 'Shape Label',
    fontSize: 18,
    bold: false,
    italic: false,
    color: '#0F172A',
    fill: '#E0F2FE',
    borderColor: '#38BDF8',
    align: 'center',
    ...overrides
  };
}

// --- OOXML .pptx Export ---

export async function exportPptxBuffer(deck, jszipLib = null) {
  const JSZip = resolveJSZip(jszipLib);
  const zip = new JSZip();

  const slideW = deck.slideWidthEmu || DEFAULT_SLIDE_W;
  const slideH = deck.slideHeightEmu || DEFAULT_SLIDE_H;
  const slides = deck.slides && deck.slides.length ? deck.slides : createBlankPresentation().slides;

  const mediaFiles = [];
  const mediaExts = new Set();
  const contentTypeOverrides = [
    '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
    '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
    '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
    '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    '<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>',
    '<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>',
    '<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>'
  ];

  const presRels = [
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>',
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>',
    '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>'
  ];
  let nextPresRelId = 5;
  const slideIdEntries = [];

  slides.forEach((slide, idx) => {
    const slideNum = idx + 1;
    const slideRId = `rId${nextPresRelId++}`;
    presRels.push(`<Relationship Id="${slideRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${slideNum}.xml"/>`);
    slideIdEntries.push(`<p:sldId id="${256 + idx}" r:id="${slideRId}"/>`);
    contentTypeOverrides.push(`<Override PartName="/ppt/slides/slide${slideNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`);

    const slideRels = [
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
    ];
    let nextSlideRel = 2;

    if (slide.notes && slide.notes.trim()) {
      const notesRId = `rId${nextSlideRel++}`;
      slideRels.push(`<Relationship Id="${notesRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide${slideNum}.xml"/>`);
      contentTypeOverrides.push(`<Override PartName="/ppt/notesSlides/notesSlide${slideNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`);
      zip.file(`ppt/notesSlides/notesSlide${slideNum}.xml`, buildNotesSlideXml(slide.notes));
      zip.file(`ppt/notesSlides/_rels/notesSlide${slideNum}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide${slideNum}.xml"/>
</Relationships>`);
    }

    const shapesXml = [];
    let spIdCounter = 2;

    for (const el of slide.elements || []) {
      const spId = spIdCounter++;
      if (el.kind === 'image' && el.src) {
        const parsed = dataUrlToBytes(el.src);
        if (parsed) {
          const mediaIdx = mediaFiles.length + 1;
          const mediaFilename = `image${mediaIdx}.${parsed.ext}`;
          mediaExts.add(parsed.ext);
          mediaFiles.push({ filename: mediaFilename, bytes: parsed.bytes });
          const rId = `rId${nextSlideRel++}`;
          slideRels.push(`<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${mediaFilename}"/>`);
          shapesXml.push(buildPicXml(spId, el, rId, slideW, slideH));
        }
      } else if (el.kind === 'table' && Array.isArray(el.rows)) {
        shapesXml.push(buildSlideTableXml(spId, el, slideW, slideH));
      } else {
        shapesXml.push(buildShapeXml(spId, el, slideW, slideH));
      }
    }

    const slideXml = buildSlideXml(slide.bg || '#FFFFFF', shapesXml);
    zip.file(`ppt/slides/slide${slideNum}.xml`, slideXml);
    zip.file(`ppt/slides/_rels/slide${slideNum}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${slideRels.join('\n  ')}
</Relationships>`);
  });

  for (const m of mediaFiles) {
    zip.file(`ppt/media/${m.filename}`, m.bytes);
  }

  const mediaDefaults = Array.from(mediaExts).map((ext) => {
    const ct = ext === 'jpg' || ext === 'jpeg' ? 'image/jpeg' : `image/${ext}`;
    return `<Default Extension="${ext}" ContentType="${ct}"/>`;
  }).join('\n  ');

  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${mediaDefaults}
  ${contentTypeOverrides.join('\n  ')}
</Types>`);

  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`);

  zip.file('ppt/presentation.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>
    ${slideIdEntries.join('\n    ')}
  </p:sldIdLst>
  <p:sldSz cx="${slideW}" cy="${slideH}"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`);

  zip.file('ppt/_rels/presentation.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${presRels.join('\n  ')}
</Relationships>`);

  zip.file('ppt/slideMasters/slideMaster1.xml', buildSlideMasterXml());
  zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`);

  zip.file('ppt/slideLayouts/slideLayout1.xml', buildSlideLayoutXml());
  zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`);

  zip.file('ppt/theme/theme1.xml', buildThemeXml());
  zip.file('ppt/presProps.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>');
  zip.file('ppt/viewProps.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:viewPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>');
  zip.file('ppt/tableStyles.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>');

  return await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

function pctRectToEmu(el, slideW, slideH) {
  return {
    x: Math.round(((el.x || 0) / 100) * slideW),
    y: Math.round(((el.y || 0) / 100) * slideH),
    cx: Math.max(100000, Math.round(((el.w || 20) / 100) * slideW)),
    cy: Math.max(100000, Math.round(((el.h || 15) / 100) * slideH))
  };
}

function buildSlideXml(bgHex, shapesXml) {
  const bgClean = (bgHex || '#FFFFFF').replace('#', '');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg>
      <p:bgPr>
        <a:solidFill><a:srgbClr val="${bgClean}"/></a:solidFill>
        <a:effectLst/>
      </p:bgPr>
    </p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      ${shapesXml.join('\n      ')}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;
}

function buildShapeXml(spId, el, slideW, slideH) {
  const { x, y, cx, cy } = pctRectToEmu(el, slideW, slideH);
  const prst = el.shapeType === 'ellipse' ? 'ellipse' : el.shapeType === 'roundRect' ? 'roundRect' : 'rect';
  const fillXml = el.fill
    ? `<a:solidFill><a:srgbClr val="${el.fill.replace('#', '')}"/></a:solidFill>`
    : '<a:noFill/>';
  const lnXml = el.borderColor
    ? `<a:ln w="19050"><a:solidFill><a:srgbClr val="${el.borderColor.replace('#', '')}"/></a:solidFill></a:ln>`
    : '<a:ln><a:noFill/></a:ln>';

  const algn = el.align === 'center' ? 'ctr' : el.align === 'right' ? 'r' : 'l';
  const sz = Math.max(800, Math.round((el.fontSize || 18) * 100));
  const clr = (el.color || '#0F172A').replace('#', '');
  const bAttr = el.bold ? ' b="1"' : '';
  const iAttr = el.italic ? ' i="1"' : '';

  const lines = String(el.text ?? '').split('\n');
  const pXml = lines
    .map((line) => `<a:p><a:pPr algn="${algn}"/><a:r><a:rPr lang="en-US" sz="${sz}"${bAttr}${iAttr} dirty="0"><a:solidFill><a:srgbClr val="${clr}"/></a:solidFill></a:rPr><a:t>${escapeXml(line)}</a:t></a:r></a:p>`)
    .join('');

  const txBoxAttr = el.kind === 'text' ? ' txBox="1"' : '';
  return `<p:sp>
    <p:nvSpPr><p:cNvPr id="${spId}" name="Shape ${spId}"/><p:cNvSpPr${txBoxAttr}/><p:nvPr/></p:nvSpPr>
    <p:spPr>
      <a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
      <a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>
      ${fillXml}
      ${lnXml}
    </p:spPr>
    <p:txBody>
      <a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720"/>
      <a:lstStyle/>
      ${pXml}
    </p:txBody>
  </p:sp>`;
}

function buildPicXml(spId, el, rId, slideW, slideH) {
  const { x, y, cx, cy } = pctRectToEmu(el, slideW, slideH);
  return `<p:pic>
    <p:nvPicPr><p:cNvPr id="${spId}" name="${escapeXml(el.alt || 'Image')}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
    <p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
    <p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
  </p:pic>`;
}

function buildSlideTableXml(spId, el, slideW, slideH) {
  const { x, y, cx, cy } = pctRectToEmu(el, slideW, slideH);
  const colsCount = Math.max(1, el.rows[0]?.length || 1);
  const colW = Math.round(cx / colsCount);
  const rowH = Math.round(cy / Math.max(1, el.rows.length));

  const gridCols = Array.from({ length: colsCount }, () => `<a:gridCol w="${colW}"/>`).join('');
  const trsXml = el.rows
    .map((row) => {
      const tcs = row
        .map((cell) => {
          const fill = cell.header ? 'E2E8F0' : 'FFFFFF';
          const boldAttr = cell.header ? ' b="1"' : '';
          return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1400"${boldAttr}><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill></a:rPr><a:t>${escapeXml(cell.text ?? '')}</a:t></a:r></a:p></a:txBody><a:tcPr><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill></a:tcPr></a:tc>`;
        })
        .join('');
      return `<a:tr h="${rowH}">${tcs}</a:tr>`;
    })
    .join('');

  return `<p:graphicFrame>
    <p:nvGraphicFramePr><p:cNvPr id="${spId}" name="Table ${spId}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>
    <p:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></p:xfrm>
    <a:graphic>
      <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
        <a:tbl>
          <a:tblPr firstRow="1" bandRow="1"/>
          <a:tblGrid>${gridCols}</a:tblGrid>
          ${trsXml}
        </a:tbl>
      </a:graphicData>
    </a:graphic>
  </p:graphicFrame>`;
}

function buildNotesSlideXml(notesText) {
  const lines = String(notesText || '').split('\n');
  const pXml = lines
    .map((line) => `<a:p><a:r><a:rPr lang="en-US"/><a:t>${escapeXml(line)}</a:t></a:r></a:p>`)
    .join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/>${pXml}</p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:notes>`;
}

function buildSlideMasterXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>`;
}

function buildSlideLayoutXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;
}

function buildThemeXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Studio Theme">
  <a:themeElements>
    <a:clrScheme name="Office Studio">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1E293B"/></a:dk2>
      <a:lt2><a:srgbClr val="F8FAFC"/></a:lt2>
      <a:accent1><a:srgbClr val="185ABD"/></a:accent1>
      <a:accent2><a:srgbClr val="C43E1C"/></a:accent2>
      <a:accent3><a:srgbClr val="107C41"/></a:accent3>
      <a:accent4><a:srgbClr val="0EA5E9"/></a:accent4>
      <a:accent5><a:srgbClr val="8B5CF6"/></a:accent5>
      <a:accent6><a:srgbClr val="F59E0B"/></a:accent6>
      <a:hlink><a:srgbClr val="185ABD"/></a:hlink>
      <a:folHlink><a:srgbClr val="6D28D9"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Office">
      <a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`;
}
