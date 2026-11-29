import {
  detectOfficeType,
  sanitizeCustomFilename,
  stripExtension,
  mimeTypeForExtension,
  base64ToUint8
} from '../core/ooxml-utils.js';

import {
  createBlankWorkbook,
  createSampleSpreadsheetWorkbook,
  parseSpreadsheetBuffer,
  exportSpreadsheetBuffer
} from '../core/spreadsheet-engine.js';

import {
  createBlankWordDocument,
  createSampleWordDocument,
  parseDocxBuffer,
  exportDocxBuffer,
  exportWordHtml
} from '../core/docx-engine.js';

import {
  createBlankPresentation,
  createSamplePresentation,
  parsePptxBuffer,
  exportPptxBuffer
} from '../core/pptx-engine.js';

import {
  isAndroidNative,
  canShareFiles,
  saveBytesWithCustomName,
  shareBytesFile,
  saveRecentDraft,
  listRecentDrafts,
  deleteRecentDraft
} from './file-bridge.js';

import { createSpreadsheetController } from './spreadsheet-ui.js';
import { createWordController } from './word-ui.js';
import { createPowerPointController } from './powerpoint-ui.js';

const FORMAT_OPTIONS = {
  spreadsheet: [
    { ext: 'xlsx', label: 'Excel Workbook (.xlsx)' },
    { ext: 'csv', label: 'Comma-Separated Values (.csv)' },
    { ext: 'xls', label: 'Legacy Excel 97-2003 (.xls)' }
  ],
  word: [
    { ext: 'docx', label: 'Word Document (.docx)' },
    { ext: 'html', label: 'Web Document (.html)' }
  ],
  powerpoint: [
    { ext: 'pptx', label: 'PowerPoint Presentation (.pptx)' }
  ]
};

let activeDocId = null;
let activeDocType = null;
let isDirty = false;
let pendingImageCallback = null;
let toastTimer = null;

// DOM Elements
const viewHome = document.getElementById('view-home');
const viewSpreadsheet = document.getElementById('view-spreadsheet');
const viewWord = document.getElementById('view-word');
const viewPowerPoint = document.getElementById('view-powerpoint');

const docBadge = document.getElementById('doc-badge');
const docTitleInput = document.getElementById('doc-title-input');
const dirtyIndicator = document.getElementById('dirty-indicator');
const btnSaveAs = document.getElementById('btn-save-as');
const btnShareDoc = document.getElementById('btn-share-doc');

const hiddenFileInput = document.getElementById('hidden-file-input');
const hiddenImageInput = document.getElementById('hidden-image-input');
const dropzone = document.getElementById('home-dropzone');
const recentSection = document.getElementById('recent-section');
const recentList = document.getElementById('recent-list');

const saveModal = document.getElementById('save-modal');
const saveCustomNameInput = document.getElementById('save-custom-name');
const saveFormatSelect = document.getElementById('save-format-select');
const saveFilenamePreview = document.getElementById('save-filename-preview');
const saveModalSafBtn = document.getElementById('save-modal-saf');

const toastBanner = document.getElementById('toast-banner');

function showToast(msg) {
  toastBanner.textContent = msg;
  toastBanner.classList.remove('hidden');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => toastBanner.classList.add('hidden'), 3200);
}

function markDirty() {
  isDirty = true;
  dirtyIndicator.classList.remove('hidden');
  scheduleDraftPersist();
}

let persistTimer = null;
function scheduleDraftPersist() {
  clearTimeout(persistTimer);
  persistTimer = setTimeout(async () => {
    const model = getCurrentModel();
    if (!model || !activeDocId) return;
    await saveRecentDraft({
      id: activeDocId,
      title: model.title || 'Untitled',
      docType: activeDocType,
      model
    });
  }, 600);
}

function requestImageFile(callback) {
  pendingImageCallback = callback;
  hiddenImageInput.value = '';
  hiddenImageInput.click();
}

hiddenImageInput.addEventListener('change', () => {
  const file = hiddenImageInput.files?.[0];
  if (!file || !pendingImageCallback) return;
  const reader = new FileReader();
  reader.onload = () => {
    pendingImageCallback(reader.result, file.name);
    pendingImageCallback = null;
  };
  reader.readAsDataURL(file);
});

const spreadsheetCtrl = createSpreadsheetController({
  onDirty: markDirty,
  onToast: showToast
});

const wordCtrl = createWordController({
  onDirty: markDirty,
  onRequestImage: requestImageFile,
  onToast: showToast
});

const pptCtrl = createPowerPointController({
  onDirty: markDirty,
  onRequestImage: requestImageFile,
  onToast: showToast
});

function getCurrentModel() {
  if (activeDocType === 'spreadsheet') return spreadsheetCtrl.getWorkbook();
  if (activeDocType === 'word') return wordCtrl.getDocument();
  if (activeDocType === 'powerpoint') return pptCtrl.getDeck();
  return null;
}

function setActiveView(type, model = null, docId = null) {
  activeDocType = type;
  document.body.classList.remove('mode-spreadsheet', 'mode-word', 'mode-powerpoint');

  viewHome.classList.add('hidden');
  viewSpreadsheet.classList.add('hidden');
  viewWord.classList.add('hidden');
  viewPowerPoint.classList.add('hidden');

  if (!type) {
    docBadge.classList.add('hidden');
    docTitleInput.classList.add('hidden');
    dirtyIndicator.classList.add('hidden');
    btnSaveAs.classList.add('hidden');
    btnShareDoc.classList.add('hidden');
    viewHome.classList.remove('hidden');
    refreshRecentList();
    return;
  }

  activeDocId = docId || `doc_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
  isDirty = false;
  dirtyIndicator.classList.add('hidden');

  document.body.classList.add(`mode-${type}`);
  docBadge.className = `doc-badge ${type}`;
  docBadge.textContent = type === 'spreadsheet' ? 'Excel' : type === 'word' ? 'Word' : 'PowerPoint';
  docBadge.classList.remove('hidden');

  docTitleInput.value = model?.title || 'Untitled';
  docTitleInput.classList.remove('hidden');
  btnSaveAs.classList.remove('hidden');
  if (canShareFiles()) {
    btnShareDoc.classList.remove('hidden');
  } else {
    btnShareDoc.classList.add('hidden');
  }

  if (type === 'spreadsheet') {
    viewSpreadsheet.classList.remove('hidden');
    spreadsheetCtrl.load(model);
  } else if (type === 'word') {
    viewWord.classList.remove('hidden');
    wordCtrl.load(model);
  } else if (type === 'powerpoint') {
    viewPowerPoint.classList.remove('hidden');
    pptCtrl.load(model);
  }

  saveRecentDraft({
    id: activeDocId,
    title: model.title || 'Untitled',
    docType: activeDocType,
    model
  });
}

docTitleInput.addEventListener('input', () => {
  const model = getCurrentModel();
  if (model) {
    model.title = docTitleInput.value.trim() || 'Untitled';
    markDirty();
  }
});

// --- Open File Flows ---

async function openOfficeFileBuffer(arrayBuffer, filename) {
  const type = detectOfficeType(filename);
  if (!type) {
    showToast(`Unsupported file type: ${filename}. Please select .xlsx, .xls, .csv, .docx, or .pptx.`);
    return;
  }

  try {
    if (type === 'spreadsheet') {
      const wb = parseSpreadsheetBuffer(arrayBuffer, filename);
      setActiveView('spreadsheet', wb);
      showToast(`Opened spreadsheet: ${filename}`);
    } else if (type === 'word') {
      const doc = await parseDocxBuffer(arrayBuffer, filename);
      setActiveView('word', doc);
      showToast(`Opened Word document: ${filename}`);
    } else if (type === 'powerpoint') {
      const deck = await parsePptxBuffer(arrayBuffer, filename);
      setActiveView('powerpoint', deck);
      showToast(`Opened presentation: ${filename}`);
    }
  } catch (err) {
    console.error(err);
    showToast(`Failed to open "${filename}": ${err.message}`);
  }
}

async function triggerOpenFilePicker() {
  hiddenFileInput.value = '';
  hiddenFileInput.click();
}

hiddenFileInput.addEventListener('change', async () => {
  const file = hiddenFileInput.files?.[0];
  if (!file) return;
  const buf = await file.arrayBuffer();
  await openOfficeFileBuffer(buf, file.name);
});

document.getElementById('btn-open-file').addEventListener('click', triggerOpenFilePicker);
document.getElementById('btn-hero-open').addEventListener('click', triggerOpenFilePicker);
dropzone.addEventListener('click', triggerOpenFilePicker);

dropzone.addEventListener('dragover', (e) => {
  e.preventDefault();
  dropzone.classList.add('dragover');
});
dropzone.addEventListener('dragleave', () => dropzone.classList.remove('dragover'));
dropzone.addEventListener('drop', async (e) => {
  e.preventDefault();
  dropzone.classList.remove('dragover');
  const file = e.dataTransfer?.files?.[0];
  if (!file) return;
  await openOfficeFileBuffer(await file.arrayBuffer(), file.name);
});

// Create New / Sample Templates
document.querySelectorAll('[data-new-type]').forEach((btn) => {
  btn.addEventListener('click', () => {
    const type = btn.dataset.newType;
    const tpl = btn.dataset.template;
    if (type === 'spreadsheet') {
      setActiveView('spreadsheet', tpl === 'sample' ? createSampleSpreadsheetWorkbook() : createBlankWorkbook());
    } else if (type === 'word') {
      setActiveView('word', tpl === 'sample' ? createSampleWordDocument() : createBlankWordDocument());
    } else if (type === 'powerpoint') {
      setActiveView('powerpoint', tpl === 'sample' ? createSamplePresentation() : createBlankPresentation());
    }
  });
});

// Home Navigation
document.getElementById('btn-home').addEventListener('click', () => {
  if (activeDocType) {
    scheduleDraftPersist();
  }
  setActiveView(null);
});

// --- Save With Custom Name Modal ---

function openSaveModal() {
  const model = getCurrentModel();
  if (!model || !activeDocType) return;

  const opts = FORMAT_OPTIONS[activeDocType] || [];
  saveFormatSelect.innerHTML = '';
  opts.forEach((o) => {
    const option = document.createElement('option');
    option.value = o.ext;
    option.textContent = o.label;
    saveFormatSelect.appendChild(option);
  });

  saveCustomNameInput.value = stripExtension(docTitleInput.value || model.title || 'Untitled_Document');
  updateSavePreview();

  if (isAndroidNative() && typeof window.AndroidBridge?.saveFileAs === 'function') {
    saveModalSafBtn.classList.remove('hidden');
  } else {
    saveModalSafBtn.classList.add('hidden');
  }

  saveModal.classList.remove('hidden');
  setTimeout(() => {
    saveCustomNameInput.focus();
    saveCustomNameInput.select();
  }, 30);
}

function updateSavePreview() {
  const ext = saveFormatSelect.value || 'xlsx';
  const finalName = sanitizeCustomFilename(saveCustomNameInput.value, ext);
  saveFilenamePreview.textContent = finalName;
}

saveCustomNameInput.addEventListener('input', updateSavePreview);
saveFormatSelect.addEventListener('change', updateSavePreview);

async function buildExportPayload(ext) {
  const model = getCurrentModel();
  if (!model) throw new Error('No active document.');

  model.title = stripExtension(saveCustomNameInput.value || model.title);
  docTitleInput.value = model.title;

  let bytes;
  if (activeDocType === 'spreadsheet') {
    bytes = exportSpreadsheetBuffer(model, ext);
  } else if (activeDocType === 'word') {
    if (ext === 'html') {
      bytes = new TextEncoder().encode(exportWordHtml(model));
    } else {
      bytes = await exportDocxBuffer(model);
    }
  } else if (activeDocType === 'powerpoint') {
    bytes = await exportPptxBuffer(model);
  }

  const filename = sanitizeCustomFilename(saveCustomNameInput.value, ext);
  const mimeType = mimeTypeForExtension(ext);
  return { bytes, filename, mimeType, model };
}

async function performSave(useAndroidSaf = false) {
  try {
    const ext = saveFormatSelect.value;
    const { bytes, filename, mimeType, model } = await buildExportPayload(ext);
    const res = await saveBytesWithCustomName({ bytes, filename, mimeType, useAndroidSaf });

    if (res.ok) {
      isDirty = false;
      dirtyIndicator.classList.add('hidden');
      saveModal.classList.add('hidden');
      await saveRecentDraft({
        id: activeDocId,
        title: model.title,
        docType: activeDocType,
        model
      });
      showToast(res.message);
    } else if (!res.cancelled) {
      showToast(res.message);
    }
  } catch (err) {
    console.error(err);
    showToast(`Save failed: ${err.message}`);
  }
}

btnSaveAs.addEventListener('click', openSaveModal);
document.getElementById('save-modal-close').addEventListener('click', () => saveModal.classList.add('hidden'));
document.getElementById('save-modal-cancel').addEventListener('click', () => saveModal.classList.add('hidden'));
document.getElementById('save-modal-confirm').addEventListener('click', () => performSave(false));
saveModalSafBtn.addEventListener('click', () => performSave(true));
saveCustomNameInput.addEventListener('keydown', (e) => {
  if (e.key === 'Enter') {
    e.preventDefault();
    performSave(false);
  }
});

// Share document
btnShareDoc.addEventListener('click', async () => {
  try {
    const defaultExt = FORMAT_OPTIONS[activeDocType][0].ext;
    const model = getCurrentModel();
    saveCustomNameInput.value = stripExtension(docTitleInput.value || model?.title || 'Document');
    const { bytes, filename, mimeType } = await buildExportPayload(defaultExt);
    const res = await shareBytesFile({ bytes, filename, mimeType });
    if (!res.ok && res.message) showToast(res.message);
  } catch (err) {
    if (err.name !== 'AbortError') {
      showToast(`Share failed: ${err.message}`);
    }
  }
});

// --- Recent Offline Drafts ---

async function refreshRecentList() {
  const items = await listRecentDrafts();
  if (!items.length) {
    recentSection.classList.add('hidden');
    return;
  }
  recentSection.classList.remove('hidden');
  recentList.innerHTML = '';

  items.forEach((item) => {
    const card = document.createElement('div');
    card.className = 'recent-item';

    const pill = document.createElement('div');
    pill.className = `app-pill-icon ${item.docType === 'spreadsheet' ? 'excel' : item.docType === 'word' ? 'word' : 'ppt'}`;
    pill.style.width = '32px';
    pill.style.height = '32px';
    pill.style.fontSize = '13px';
    pill.textContent = item.docType === 'spreadsheet' ? 'X' : item.docType === 'word' ? 'W' : 'P';

    const meta = document.createElement('div');
    meta.className = 'recent-meta';
    const d = new Date(item.updatedAt || Date.now());
    meta.innerHTML = `<div class="recent-name">${escapeHtml(item.title || 'Untitled')}</div><div class="recent-sub">${item.docType.toUpperCase()} • ${d.toLocaleString()}</div>`;
    meta.addEventListener('click', () => {
      setActiveView(item.docType, item.model, item.id);
    });

    const del = document.createElement('button');
    del.className = 'btn btn-icon';
    del.title = 'Remove draft';
    del.textContent = '✕';
    del.addEventListener('click', async () => {
      await deleteRecentDraft(item.id);
      refreshRecentList();
    });

    card.appendChild(pill);
    card.appendChild(meta);
    card.appendChild(del);
    recentList.appendChild(card);
  });
}

function escapeHtml(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

// --- Theme & Keyboard Shortcuts ---

const themeBtn = document.getElementById('btn-theme');
if (localStorage.getItem('officeStudioTheme') === 'dark') {
  document.body.classList.add('dark-theme');
}
themeBtn.addEventListener('click', () => {
  document.body.classList.toggle('dark-theme');
  localStorage.setItem('officeStudioTheme', document.body.classList.contains('dark-theme') ? 'dark' : 'light');
});

window.addEventListener('keydown', (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
    if (activeDocType) {
      e.preventDefault();
      openSaveModal();
    }
  } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'o') {
    e.preventDefault();
    triggerOpenFilePicker();
  }
});

// Hook for Android Native "Open With Office Studio" intent
window.openIncomingOfficeFile = async (base64Data, filename) => {
  const bytes = base64ToUint8(base64Data);
  await openOfficeFileBuffer(bytes.buffer, filename || 'Document.docx');
};

// Initial Load
refreshRecentList();
if (isAndroidNative()) {
  const apkBtn = document.getElementById('btn-download-apk');
  if (apkBtn) apkBtn.classList.add('hidden');
  if (typeof window.AndroidBridge?.notifyWebReady === 'function') {
    window.AndroidBridge.notifyWebReady();
  }
}
