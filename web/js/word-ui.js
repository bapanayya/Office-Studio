import { blocksToHtml, htmlToBlocks } from '../core/docx-engine.js';

export function createWordController({ onDirty, onRequestImage, onToast }) {
  let docModel = null;

  const editorEl = document.getElementById('wd-editor');
  const statsEl = document.getElementById('wd-stats');
  const blockSelect = document.getElementById('wd-block-style');
  const fontSizeSelect = document.getElementById('wd-font-size');
  const textColorInput = document.getElementById('wd-text-color');
  const bgColorInput = document.getElementById('wd-bg-color');
  const zoomSlider = document.getElementById('wd-zoom');
  const zoomValEl = document.getElementById('wd-zoom-val');

  function updateStats() {
    const text = (editorEl.innerText || '').trim();
    const words = text ? text.split(/\s+/).filter(Boolean).length : 0;
    const chars = text.length;
    statsEl.textContent = `${words} words • ${chars} characters`;
  }

  function exec(cmd, value = null) {
    editorEl.focus();
    document.execCommand(cmd, false, value);
    onDirty();
    updateStats();
  }

  // Ribbon buttons
  document.querySelectorAll('#view-word [data-cmd]').forEach((btn) => {
    btn.addEventListener('click', () => {
      exec(btn.dataset.cmd);
    });
  });

  blockSelect.addEventListener('change', () => {
    exec('formatBlock', blockSelect.value);
  });

  fontSizeSelect.addEventListener('change', () => {
    exec('fontSize', fontSizeSelect.value);
  });

  textColorInput.addEventListener('input', () => {
    exec('foreColor', textColorInput.value);
  });

  bgColorInput.addEventListener('input', () => {
    exec('hiliteColor', bgColorInput.value);
  });

  document.getElementById('wd-insert-table').addEventListener('click', () => {
    const rowsStr = prompt('Table size (rows x columns, e.g. 3x3):', '3x3');
    if (!rowsStr) return;
    const m = /^(\d+)\s*[xX×,]\s*(\d+)$/.exec(rowsStr.trim());
    const rows = m ? Math.max(1, Math.min(20, parseInt(m[1], 10))) : 3;
    const cols = m ? Math.max(1, Math.min(10, parseInt(m[2], 10))) : 3;

    let html = '<table><tbody>';
    for (let r = 0; r < rows; r++) {
      html += '<tr>';
      for (let c = 0; c < cols; c++) {
        html += r === 0 ? `<th>Header ${c + 1}</th>` : '<td>Cell</td>';
      }
      html += '</tr>';
    }
    html += '</tbody></table><p><br></p>';
    exec('insertHTML', html);
    onToast(`Inserted ${rows}×${cols} table`);
  });

  document.getElementById('wd-insert-image').addEventListener('click', () => {
    onRequestImage((dataUrl, filename) => {
      const imgHtml = `<p><img src="${dataUrl}" alt="${filename || 'Image'}" style="max-width:100%;height:auto;border-radius:4px;" /></p>`;
      exec('insertHTML', imgHtml);
      onToast('Inserted image into document');
    });
  });

  zoomSlider.addEventListener('input', () => {
    const pct = zoomSlider.value;
    zoomValEl.textContent = `${pct}%`;
    editorEl.style.transform = `scale(${Number(pct) / 100})`;
  });

  editorEl.addEventListener('input', () => {
    onDirty();
    updateStats();
  });

  return {
    load(doc) {
      docModel = doc;
      editorEl.innerHTML = blocksToHtml(doc.blocks);
      updateStats();
    },
    getDocument() {
      if (!docModel) return null;
      docModel.blocks = htmlToBlocks(editorEl.innerHTML);
      return docModel;
    }
  };
}
