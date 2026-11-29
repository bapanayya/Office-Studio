import {
  colIndexToLabel,
  formatCellRef,
  getCell,
  getCellDisplay,
  setRawCell,
  recalculateWorkbook,
  addSheet,
  renameSheet,
  deleteSheet,
  insertRow,
  deleteRow,
  insertColumn,
  deleteColumn,
  sortSheetByColumn
} from '../core/spreadsheet-engine.js';

export function createSpreadsheetController({ onDirty, onToast }) {
  let workbook = null;
  let selected = { r: 0, c: 0 };
  let editingCell = null;

  const gridContainer = document.getElementById('xl-grid-container');
  const tabsBar = document.getElementById('xl-sheet-tabs');
  const cellRefBox = document.getElementById('xl-cell-ref');
  const formulaInput = document.getElementById('xl-formula-input');

  const findModal = document.getElementById('find-modal');
  const findQuery = document.getElementById('find-query');
  const replaceQuery = document.getElementById('replace-query');

  function activeSheet() {
    if (!workbook) return null;
    return workbook.sheets[workbook.activeSheetIndex] || workbook.sheets[0];
  }

  function render() {
    if (!workbook) return;
    const sheet = activeSheet();
    if (!sheet) return;

    renderTabs();
    renderGrid(sheet);
    syncFormulaBar(sheet);
  }

  function renderTabs() {
    tabsBar.innerHTML = '';
    workbook.sheets.forEach((sheet, idx) => {
      const btn = document.createElement('button');
      btn.className = `sheet-tab${idx === workbook.activeSheetIndex ? ' active' : ''}`;
      btn.textContent = sheet.name;
      btn.title = 'Click to switch sheet, double-click to rename';
      btn.addEventListener('click', () => {
        commitInlineEdit();
        workbook.activeSheetIndex = idx;
        selected = { r: 0, c: 0 };
        render();
      });
      btn.addEventListener('dblclick', () => {
        const next = prompt('Rename worksheet:', sheet.name);
        if (next && renameSheet(workbook, idx, next)) {
          onDirty();
          renderTabs();
        }
      });
      tabsBar.appendChild(btn);
    });

    const addBtn = document.createElement('button');
    addBtn.className = 'btn';
    addBtn.style.padding = '4px 10px';
    addBtn.style.fontSize = '12px';
    addBtn.textContent = '+ Sheet';
    addBtn.addEventListener('click', () => {
      commitInlineEdit();
      addSheet(workbook);
      selected = { r: 0, c: 0 };
      onDirty();
      render();
    });
    tabsBar.appendChild(addBtn);

    if (workbook.sheets.length > 1) {
      const delBtn = document.createElement('button');
      delBtn.className = 'btn';
      delBtn.style.padding = '4px 10px';
      delBtn.style.fontSize = '12px';
      delBtn.textContent = 'Delete Sheet';
      delBtn.addEventListener('click', () => {
        if (deleteSheet(workbook, workbook.activeSheetIndex)) {
          selected = { r: 0, c: 0 };
          onDirty();
          render();
        }
      });
      tabsBar.appendChild(delBtn);
    }
  }

  function renderGrid(sheet) {
    const table = document.createElement('table');
    table.className = 'sheet-table';

    const thead = document.createElement('thead');
    const headRow = document.createElement('tr');
    const corner = document.createElement('th');
    corner.className = 'sheet-corner';
    headRow.appendChild(corner);

    for (let c = 0; c < sheet.cols; c++) {
      const th = document.createElement('th');
      th.className = `sheet-col-header${c === selected.c ? ' selected-col' : ''}`;
      th.textContent = colIndexToLabel(c);
      if (sheet.colWidths && sheet.colWidths[c]) {
        th.style.width = `${sheet.colWidths[c]}px`;
      }
      th.addEventListener('click', () => {
        commitInlineEdit();
        selected = { r: 0, c };
        render();
      });
      headRow.appendChild(th);
    }
    thead.appendChild(headRow);
    table.appendChild(thead);

    const tbody = document.createElement('tbody');
    for (let r = 0; r < sheet.rows; r++) {
      const tr = document.createElement('tr');
      const rHead = document.createElement('th');
      rHead.className = `sheet-row-header${r === selected.r ? ' selected-row' : ''}`;
      rHead.textContent = String(r + 1);
      rHead.addEventListener('click', () => {
        commitInlineEdit();
        selected = { r, c: 0 };
        render();
      });
      tr.appendChild(rHead);

      for (let c = 0; c < sheet.cols; c++) {
        const td = document.createElement('td');
        const isSel = r === selected.r && c === selected.c;
        td.className = `sheet-cell${isSel ? ' selected' : ''}`;
        td.dataset.r = String(r);
        td.dataset.c = String(c);

        const cell = getCell(sheet, r, c);
        if (cell?.style?.bg) td.style.backgroundColor = cell.style.bg;
        if (cell?.style?.color) td.style.color = cell.style.color;

        if (editingCell && editingCell.r === r && editingCell.c === c) {
          const inp = document.createElement('input');
          inp.type = 'text';
          inp.className = 'sheet-cell-input';
          inp.value = editingCell.initialValue ?? (cell?.raw ?? '');
          inp.addEventListener('keydown', (e) => {
            if (e.key === 'Enter') {
              e.preventDefault();
              commitInlineEdit(inp.value);
              moveSelection(1, 0);
            } else if (e.key === 'Tab') {
              e.preventDefault();
              commitInlineEdit(inp.value);
              moveSelection(0, e.shiftKey ? -1 : 1);
            } else if (e.key === 'Escape') {
              editingCell = null;
              render();
            }
          });
          inp.addEventListener('blur', () => {
            if (editingCell && editingCell.r === r && editingCell.c === c) {
              commitInlineEdit(inp.value);
            }
          });
          td.appendChild(inp);
          setTimeout(() => inp.focus(), 0);
        } else {
          const div = document.createElement('div');
          div.className = 'sheet-cell-display';
          div.textContent = getCellDisplay(sheet, r, c);
          if (cell?.style?.bold) div.style.fontWeight = '700';
          if (cell?.style?.italic) div.style.fontStyle = 'italic';
          if (cell?.style?.align) {
            div.style.justifyContent =
              cell.style.align === 'right' ? 'flex-end' : cell.style.align === 'center' ? 'center' : 'flex-start';
          }
          td.appendChild(div);
        }

        td.addEventListener('click', () => {
          if (editingCell && (editingCell.r !== r || editingCell.c !== c)) {
            const activeInp = gridContainer.querySelector('.sheet-cell-input');
            commitInlineEdit(activeInp ? activeInp.value : undefined);
          }
          selected = { r, c };
          render();
        });
        td.addEventListener('dblclick', () => {
          selected = { r, c };
          startInlineEdit();
        });

        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }

    table.appendChild(tbody);
    gridContainer.innerHTML = '';
    gridContainer.appendChild(table);
  }

  function syncFormulaBar(sheet) {
    const ref = formatCellRef(selected.r, selected.c);
    cellRefBox.textContent = ref;
    const cell = getCell(sheet, selected.r, selected.c);
    formulaInput.value = cell?.raw ?? '';
  }

  function startInlineEdit(initialChar = null) {
    const sheet = activeSheet();
    if (!sheet) return;
    const cell = getCell(sheet, selected.r, selected.c);
    editingCell = {
      r: selected.r,
      c: selected.c,
      initialValue: initialChar !== null ? initialChar : (cell?.raw ?? '')
    };
    render();
  }

  function commitInlineEdit(explicitValue = undefined) {
    if (!editingCell || !workbook) return;
    const sheet = activeSheet();
    const val = explicitValue !== undefined
      ? explicitValue
      : (gridContainer.querySelector('.sheet-cell-input')?.value ?? '');
    setRawCell(sheet, editingCell.r, editingCell.c, val);
    editingCell = null;
    recalculateWorkbook(workbook);
    onDirty();
    render();
  }

  function moveSelection(dr, dc) {
    const sheet = activeSheet();
    if (!sheet) return;
    selected.r = Math.max(0, Math.min(sheet.rows - 1, selected.r + dr));
    selected.c = Math.max(0, Math.min(sheet.cols - 1, selected.c + dc));
    render();
  }

  function applyCellStyle(patchFn) {
    const sheet = activeSheet();
    if (!sheet) return;
    const cell = getCell(sheet, selected.r, selected.c);
    const currentStyle = cell?.style || {};
    const patch = patchFn(currentStyle);
    setRawCell(sheet, selected.r, selected.c, cell?.raw ?? '', patch);
    onDirty();
    render();
  }

  // Formula bar events
  formulaInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      const sheet = activeSheet();
      if (!sheet) return;
      setRawCell(sheet, selected.r, selected.c, formulaInput.value);
      recalculateWorkbook(workbook);
      onDirty();
      moveSelection(1, 0);
    }
  });

  // Grid keyboard navigation
  gridContainer.tabIndex = 0;
  gridContainer.addEventListener('keydown', (e) => {
    if (editingCell || document.activeElement === formulaInput) return;
    if (e.key === 'ArrowDown') { e.preventDefault(); moveSelection(1, 0); }
    else if (e.key === 'ArrowUp') { e.preventDefault(); moveSelection(-1, 0); }
    else if (e.key === 'ArrowRight') { e.preventDefault(); moveSelection(0, 1); }
    else if (e.key === 'ArrowLeft') { e.preventDefault(); moveSelection(0, -1); }
    else if (e.key === 'Enter' || e.key === 'F2') { e.preventDefault(); startInlineEdit(); }
    else if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault();
      const sheet = activeSheet();
      setRawCell(sheet, selected.r, selected.c, '');
      recalculateWorkbook(workbook);
      onDirty();
      render();
    } else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
      e.preventDefault();
      startInlineEdit(e.key);
    }
  });

  // Toolbar bindings
  document.getElementById('xl-bold').addEventListener('click', () => applyCellStyle((s) => ({ bold: !s.bold })));
  document.getElementById('xl-italic').addEventListener('click', () => applyCellStyle((s) => ({ italic: !s.italic })));
  document.getElementById('xl-align-left').addEventListener('click', () => applyCellStyle(() => ({ align: 'left' })));
  document.getElementById('xl-align-center').addEventListener('click', () => applyCellStyle(() => ({ align: 'center' })));
  document.getElementById('xl-align-right').addEventListener('click', () => applyCellStyle(() => ({ align: 'right' })));
  document.getElementById('xl-bg-color').addEventListener('change', (e) => applyCellStyle(() => ({ bg: e.target.value })));
  document.getElementById('xl-text-color').addEventListener('change', (e) => applyCellStyle(() => ({ color: e.target.value })));

  document.getElementById('xl-add-row').addEventListener('click', () => {
    const sheet = activeSheet();
    if (!sheet) return;
    insertRow(sheet, selected.r + 1);
    recalculateWorkbook(workbook);
    onDirty();
    render();
  });
  document.getElementById('xl-del-row').addEventListener('click', () => {
    const sheet = activeSheet();
    if (!sheet) return;
    deleteRow(sheet, selected.r);
    selected.r = Math.min(selected.r, sheet.rows - 1);
    recalculateWorkbook(workbook);
    onDirty();
    render();
  });
  document.getElementById('xl-add-col').addEventListener('click', () => {
    const sheet = activeSheet();
    if (!sheet) return;
    insertColumn(sheet, selected.c + 1);
    recalculateWorkbook(workbook);
    onDirty();
    render();
  });
  document.getElementById('xl-del-col').addEventListener('click', () => {
    const sheet = activeSheet();
    if (!sheet) return;
    deleteColumn(sheet, selected.c);
    selected.c = Math.min(selected.c, sheet.cols - 1);
    recalculateWorkbook(workbook);
    onDirty();
    render();
  });
  document.getElementById('xl-sort-asc').addEventListener('click', () => {
    const sheet = activeSheet();
    if (!sheet) return;
    sortSheetByColumn(sheet, selected.c, true, true);
    recalculateWorkbook(workbook);
    onDirty();
    render();
    onToast(`Sorted column ${colIndexToLabel(selected.c)} A → Z`);
  });
  document.getElementById('xl-sort-desc').addEventListener('click', () => {
    const sheet = activeSheet();
    if (!sheet) return;
    sortSheetByColumn(sheet, selected.c, false, true);
    recalculateWorkbook(workbook);
    onDirty();
    render();
    onToast(`Sorted column ${colIndexToLabel(selected.c)} Z → A`);
  });

  // Find & Replace
  document.getElementById('xl-find-btn').addEventListener('click', () => {
    findModal.classList.remove('hidden');
    findQuery.focus();
  });
  document.getElementById('find-modal-close').addEventListener('click', () => findModal.classList.add('hidden'));
  document.getElementById('find-next-btn').addEventListener('click', () => {
    const q = findQuery.value.trim().toLowerCase();
    const sheet = activeSheet();
    if (!q || !sheet) return;
    for (let r = 0; r < sheet.rows; r++) {
      for (let c = 0; c < sheet.cols; c++) {
        if (r < selected.r || (r === selected.r && c <= selected.c)) continue;
        const disp = getCellDisplay(sheet, r, c).toLowerCase();
        if (disp.includes(q)) {
          selected = { r, c };
          render();
          return;
        }
      }
    }
    onToast('No more matches found.');
  });
  document.getElementById('replace-all-btn').addEventListener('click', () => {
    const q = findQuery.value;
    const rep = replaceQuery.value;
    const sheet = activeSheet();
    if (!q || !sheet) return;
    let count = 0;
    for (const [addr, cell] of Object.entries(sheet.cells)) {
      if (!cell.formula && String(cell.raw || '').includes(q)) {
        cell.raw = String(cell.raw).split(q).join(rep);
        count++;
      }
    }
    recalculateWorkbook(workbook);
    onDirty();
    render();
    findModal.classList.add('hidden');
    onToast(`Replaced ${count} cell(s).`);
  });

  return {
    load(wb) {
      workbook = wb;
      selected = { r: 0, c: 0 };
      editingCell = null;
      render();
    },
    getWorkbook() {
      commitInlineEdit();
      return workbook;
    }
  };
}
