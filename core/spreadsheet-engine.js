/**
 * Spreadsheet Engine for Excel (.xlsx, .xls) and CSV files.
 * Supports multi-sheet workbooks, formula evaluation, cell styling metadata,
 * row/column editing, sorting, and export to .xlsx / .xls / .csv.
 */

export function colIndexToLabel(colIdx) {
  let label = '';
  let n = colIdx;
  while (n >= 0) {
    label = String.fromCharCode((n % 26) + 65) + label;
    n = Math.floor(n / 26) - 1;
  }
  return label;
}

export function labelToColIndex(label) {
  const clean = String(label || '').toUpperCase().replace(/[^A-Z]/g, '');
  let idx = 0;
  for (let i = 0; i < clean.length; i++) {
    idx = idx * 26 + (clean.charCodeAt(i) - 64);
  }
  return idx - 1;
}

export function parseCellRef(ref) {
  const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(String(ref || '').trim());
  if (!m) return null;
  return {
    c: labelToColIndex(m[1]),
    r: parseInt(m[2], 10) - 1
  };
}

export function formatCellRef(r, c) {
  return `${colIndexToLabel(c)}${r + 1}`;
}

function resolveXlsxLib(xlsxLib) {
  const lib = xlsxLib || (typeof globalThis !== 'undefined' ? globalThis.XLSX : null);
  if (!lib) {
    throw new Error('SheetJS (XLSX) library is not loaded.');
  }
  return lib;
}

function createEmptyGrid(rows = 30, cols = 14) {
  const cells = {};
  return { rows, cols, cells, colWidths: {} };
}

export function createBlankWorkbook(name = 'Untitled_Spreadsheet') {
  return {
    type: 'spreadsheet',
    title: name,
    activeSheetIndex: 0,
    sheets: [
      {
        name: 'Sheet1',
        ...createEmptyGrid(30, 12)
      }
    ]
  };
}

export function createSampleSpreadsheetWorkbook() {
  const wb = {
    type: 'spreadsheet',
    title: 'Quarterly_Budget_Plan',
    activeSheetIndex: 0,
    sheets: [
      {
        name: 'Budget',
        rows: 24,
        cols: 10,
        colWidths: { 0: 210, 1: 120, 2: 120, 3: 120, 4: 130, 5: 130 },
        cells: {}
      },
      {
        name: 'Summary',
        rows: 16,
        cols: 8,
        colWidths: { 0: 200, 1: 140 },
        cells: {}
      }
    ]
  };

  const budgetRows = [
    ['Category', 'Planned ($)', 'Actual ($)', 'Variance ($)', 'Status'],
    ['Engineering & Cloud', 12500, 11850, '=B2-C2', '=IF(D2>=0,"Under Budget","Over Budget")'],
    ['Design & Research', 4200, 4350, '=B3-C3', '=IF(D3>=0,"Under Budget","Over Budget")'],
    ['Marketing & Launch', 6800, 6100, '=B4-C4', '=IF(D4>=0,"Under Budget","Over Budget")'],
    ['Operations & Legal', 3100, 2950, '=B5-C5', '=IF(D5>=0,"Under Budget","Over Budget")'],
    ['Team Training', 1800, 1500, '=B6-C6', '=IF(D6>=0,"Under Budget","Over Budget")'],
    ['Total', '=SUM(B2:B6)', '=SUM(C2:C6)', '=SUM(D2:D6)', '=IF(D7>=0,"Healthy","Review")']
  ];

  budgetRows.forEach((row, r) => {
    row.forEach((val, c) => {
      const style = {};
      if (r === 0) {
        style.bold = true;
        style.bg = '#E8F5E9';
        style.color = '#0F5132';
      } else if (r === 6) {
        style.bold = true;
        style.bg = '#F3F4F6';
      }
      if (c >= 1 && c <= 3 && r > 0) {
        style.align = 'right';
      }
      setRawCell(wb.sheets[0], r, c, String(val), style);
    });
  });

  const summaryRows = [
    ['Metric', 'Value'],
    ['Line Items', '=COUNT(Budget!B2:B6)'],
    ['Average Planned', '=ROUND(AVERAGE(Budget!B2:B6), 2)'],
    ['Max Planned', '=MAX(Budget!B2:B6)'],
    ['Min Planned', '=MIN(Budget!B2:B6)']
  ];
  summaryRows.forEach((row, r) => {
    row.forEach((val, c) => {
      const style = r === 0 ? { bold: true, bg: '#E8F5E9', color: '#0F5132' } : {};
      setRawCell(wb.sheets[1], r, c, String(val), style);
    });
  });

  recalculateWorkbook(wb);
  return wb;
}

export function setRawCell(sheet, r, c, rawInput, stylePatch = null) {
  const key = formatCellRef(r, c);
  const str = rawInput === null || rawInput === undefined ? '' : String(rawInput);

  if (r + 1 > sheet.rows) sheet.rows = r + 1;
  if (c + 1 > sheet.cols) sheet.cols = c + 1;

  const existing = sheet.cells[key];
  if (str === '' && (!stylePatch || Object.keys(stylePatch).length === 0) && !existing?.style) {
    delete sheet.cells[key];
    return;
  }

  const nextStyle = { ...(existing?.style || {}), ...(stylePatch || {}) };
  if (str.startsWith('=')) {
    sheet.cells[key] = {
      raw: str,
      formula: str.slice(1).trim(),
      value: existing?.value ?? '',
      style: nextStyle
    };
  } else {
    const parsed = coerceLiteralValue(str);
    sheet.cells[key] = {
      raw: str,
      formula: null,
      value: parsed,
      style: nextStyle
    };
  }
}

export function coerceLiteralValue(str) {
  if (str === '') return '';
  if (str.toLowerCase() === 'true') return true;
  if (str.toLowerCase() === 'false') return false;
  if (/^-?\d+(\.\d+)?$/.test(str.trim())) {
    const num = Number(str.trim());
    if (Number.isFinite(num)) return num;
  }
  return str;
}

export function getCell(sheet, r, c) {
  if (!sheet || !sheet.cells) return null;
  return sheet.cells[formatCellRef(r, c)] || null;
}

export function getCellDisplay(sheet, r, c) {
  const cell = getCell(sheet, r, c);
  if (!cell) return '';
  if (cell.error) return cell.error;
  if (cell.value === null || cell.value === undefined) return '';
  return String(cell.value);
}

/**
 * Parses an Excel/CSV binary buffer into the internal editable workbook model.
 */
export function parseSpreadsheetBuffer(buffer, filename = 'Workbook.xlsx', xlsxLib = null) {
  const XLSX = resolveXlsxLib(xlsxLib);
  const data = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  const workbook = XLSX.read(data, { type: 'array', cellFormula: true, cellStyles: true, cellNF: true });

  const sheets = workbook.SheetNames.map((sheetName) => {
    const ws = workbook.Sheets[sheetName];
    const ref = ws['!ref'] || 'A1:J25';
    const range = XLSX.utils.decode_range(ref);
    const rows = Math.max(range.e.r + 6, 25);
    const cols = Math.max(range.e.c + 3, 10);
    const cells = {};
    const colWidths = {};

    if (Array.isArray(ws['!cols'])) {
      ws['!cols'].forEach((colInfo, idx) => {
        if (colInfo && (colInfo.wpx || colInfo.wch)) {
          colWidths[idx] = Math.max(60, Math.min(360, colInfo.wpx || Math.round(colInfo.wch * 8.5)));
        }
      });
    }

    for (let r = range.s.r; r <= range.e.r; r++) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = ws[addr];
        if (!cell) continue;
        const formula = cell.f ? String(cell.f) : null;
        const val = cell.v !== undefined ? cell.v : (cell.w ?? '');
        const raw = formula ? `=${formula}` : (val === undefined || val === null ? '' : String(val));

        const style = {};
        if (cell.s && cell.s.font) {
          if (cell.s.font.bold) style.bold = true;
          if (cell.s.font.italic) style.italic = true;
          if (cell.s.font.color && cell.s.font.color.rgb) {
            style.color = `#${cell.s.font.color.rgb.slice(-6)}`;
          }
        }
        if (cell.s && cell.s.fill && cell.s.fill.fgColor && cell.s.fill.fgColor.rgb) {
          style.bg = `#${cell.s.fill.fgColor.rgb.slice(-6)}`;
        }
        if (cell.s && cell.s.alignment && cell.s.alignment.horizontal) {
          style.align = cell.s.alignment.horizontal;
        } else if (typeof val === 'number') {
          style.align = 'right';
        }

        cells[addr] = {
          raw,
          formula,
          value: val,
          style
        };
      }
    }

    return {
      name: sheetName,
      rows,
      cols,
      colWidths,
      cells
    };
  });

  const model = {
    type: 'spreadsheet',
    title: filename.replace(/\.[^/.]+$/, '') || 'Workbook',
    activeSheetIndex: 0,
    sheets: sheets.length ? sheets : createBlankWorkbook(filename).sheets
  };

  recalculateWorkbook(model);
  return model;
}

/**
 * Recalculates all formula cells across all sheets in the workbook.
 */
export function recalculateWorkbook(workbook) {
  if (!workbook || !Array.isArray(workbook.sheets)) return;
  const cache = new Map();

  for (let sIdx = 0; sIdx < workbook.sheets.length; sIdx++) {
    const sheet = workbook.sheets[sIdx];
    for (const [addr, cell] of Object.entries(sheet.cells)) {
      if (cell.formula !== null && cell.formula !== undefined) {
        const res = evaluateSheetCell(workbook, sIdx, addr, cache, new Set());
        if (res && typeof res === 'object' && res.__err) {
          cell.error = res.__err;
          cell.value = res.__err;
        } else {
          delete cell.error;
          cell.value = res;
        }
      } else {
        delete cell.error;
        cell.value = coerceLiteralValue(cell.raw ?? '');
      }
    }
  }
}

function evaluateSheetCell(workbook, sheetIdx, addr, cache, visiting) {
  const key = `${sheetIdx}!${addr.toUpperCase()}`;
  if (cache.has(key)) return cache.get(key);
  if (visiting.has(key)) return { __err: '#CYCLE!' };

  const sheet = workbook.sheets[sheetIdx];
  if (!sheet) return 0;
  const cell = sheet.cells[addr.toUpperCase()];
  if (!cell) return '';

  if (cell.formula === null || cell.formula === undefined) {
    return cell.value !== undefined ? cell.value : coerceLiteralValue(cell.raw ?? '');
  }

  visiting.add(key);
  let result;
  try {
    result = evaluateFormulaExpression(cell.formula, workbook, sheetIdx, cache, visiting);
  } catch (err) {
    result = { __err: '#ERR!' };
  }
  visiting.delete(key);
  cache.set(key, result);
  return result;
}

function expandRangeValues(rangeToken, workbook, defaultSheetIdx, cache, visiting) {
  let targetSheetIdx = defaultSheetIdx;
  let rangePart = rangeToken.trim();
  const bangIdx = rangePart.indexOf('!');
  if (bangIdx !== -1) {
    const sheetName = rangePart.slice(0, bangIdx).replace(/^'|'$/g, '');
    const found = workbook.sheets.findIndex((s) => s.name.toLowerCase() === sheetName.toLowerCase());
    if (found !== -1) targetSheetIdx = found;
    rangePart = rangePart.slice(bangIdx + 1);
  }

  const [startStr, endStr] = rangePart.split(':');
  const start = parseCellRef(startStr);
  const end = parseCellRef(endStr);
  if (!start || !end) return [];

  const minR = Math.min(start.r, end.r);
  const maxR = Math.max(start.r, end.r);
  const minC = Math.min(start.c, end.c);
  const maxC = Math.max(start.c, end.c);
  const values = [];

  for (let r = minR; r <= maxR; r++) {
    for (let c = minC; c <= maxC; c++) {
      const val = evaluateSheetCell(workbook, targetSheetIdx, formatCellRef(r, c), cache, visiting);
      if (val && typeof val === 'object' && val.__err) throw new Error(val.__err);
      values.push(val);
    }
  }
  return values;
}

function splitTopLevelArgs(argStr) {
  const args = [];
  let current = '';
  let depth = 0;
  let inQuotes = false;
  for (let i = 0; i < argStr.length; i++) {
    const ch = argStr[i];
    if (ch === '"') {
      inQuotes = !inQuotes;
      current += ch;
    } else if (!inQuotes) {
      if (ch === '(') depth++;
      else if (ch === ')') depth--;
      else if (ch === ',' && depth === 0) {
        args.push(current.trim());
        current = '';
        continue;
      }
      current += ch;
    } else {
      current += ch;
    }
  }
  if (current.trim() !== '') args.push(current.trim());
  return args;
}

function toNumericList(vals) {
  return vals
    .map((v) => (typeof v === 'number' ? v : (v !== '' && v !== null && !Number.isNaN(Number(v)) ? Number(v) : null)))
    .filter((v) => v !== null && Number.isFinite(v));
}

function evaluateFormulaExpression(expr, workbook, sheetIdx, cache, visiting) {
  const trimmed = expr.trim();
  if (!trimmed) return '';

  // Handle top-level IF(cond, trueExpr, falseExpr)
  const fnCallMatch = /^([A-Za-z_][A-Za-z0-9_]*)\(([\s\S]*)\)$/.exec(trimmed);
  if (fnCallMatch && isBalancedOuterParens(trimmed, fnCallMatch[1].length)) {
    const fnName = fnCallMatch[1].toUpperCase();
    const argsRaw = splitTopLevelArgs(fnCallMatch[2]);

    if (fnName === 'IF') {
      const condVal = evaluateFormulaExpression(argsRaw[0] || '0', workbook, sheetIdx, cache, visiting);
      const branch = condVal ? (argsRaw[1] ?? '""') : (argsRaw[2] ?? '""');
      return evaluateFormulaExpression(branch, workbook, sheetIdx, cache, visiting);
    }

    const flatValues = [];
    for (const arg of argsRaw) {
      if (/^([^!]+!)?\$?[A-Za-z]+\$?\d+:\$?[A-Za-z]+\$?\d+$/.test(arg)) {
        flatValues.push(...expandRangeValues(arg, workbook, sheetIdx, cache, visiting));
      } else {
        flatValues.push(evaluateFormulaExpression(arg, workbook, sheetIdx, cache, visiting));
      }
    }

    const nums = toNumericList(flatValues);
    switch (fnName) {
      case 'SUM':
        return nums.reduce((a, b) => a + b, 0);
      case 'AVERAGE':
      case 'AVG':
        return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0;
      case 'MIN':
        return nums.length ? Math.min(...nums) : 0;
      case 'MAX':
        return nums.length ? Math.max(...nums) : 0;
      case 'COUNT':
        return nums.length;
      case 'COUNTA':
        return flatValues.filter((v) => v !== '' && v !== null && v !== undefined).length;
      case 'ROUND': {
        const val = Number(flatValues[0] ?? 0);
        const digits = Number(flatValues[1] ?? 0);
        const factor = Math.pow(10, digits);
        return Math.round(val * factor) / factor;
      }
      case 'ABS':
        return Math.abs(Number(flatValues[0] ?? 0));
      case 'SQRT':
        return Math.sqrt(Number(flatValues[0] ?? 0));
      case 'POWER':
        return Math.pow(Number(flatValues[0] ?? 0), Number(flatValues[1] ?? 1));
      case 'CONCAT':
      case 'CONCATENATE':
        return flatValues.map((v) => (v === null || v === undefined ? '' : String(v))).join('');
      case 'UPPER':
        return String(flatValues[0] ?? '').toUpperCase();
      case 'LOWER':
        return String(flatValues[0] ?? '').toLowerCase();
      case 'LEN':
        return String(flatValues[0] ?? '').length;
      default:
        return { __err: `#NAME?` };
    }
  }

  // Replace nested function calls, cell references, and comparisons safely
  let jsExpr = '';
  let i = 0;
  while (i < trimmed.length) {
    const ch = trimmed[i];

    // String literal
    if (ch === '"') {
      let j = i + 1;
      while (j < trimmed.length && trimmed[j] !== '"') j++;
      jsExpr += JSON.stringify(trimmed.slice(i + 1, j));
      i = j + 1;
      continue;
    }

    // Identifier: could be function call or sheet!cell or cell ref
    if (/[A-Za-z_$]/.test(ch)) {
      let j = i;
      while (j < trimmed.length && /[A-Za-z0-9_$!]/.test(trimmed[j])) j++;
      const token = trimmed.slice(i, j);

      // Nested function call
      if (trimmed[j] === '(') {
        let depth = 1;
        let k = j + 1;
        let inQ = false;
        while (k < trimmed.length && depth > 0) {
          if (trimmed[k] === '"') inQ = !inQ;
          else if (!inQ) {
            if (trimmed[k] === '(') depth++;
            else if (trimmed[k] === ')') depth--;
          }
          k++;
        }
        const subCall = trimmed.slice(i, k);
        const val = evaluateFormulaExpression(subCall, workbook, sheetIdx, cache, visiting);
        if (val && typeof val === 'object' && val.__err) return val;
        jsExpr += typeof val === 'number' || typeof val === 'boolean' ? String(val) : JSON.stringify(val);
        i = k;
        continue;
      }

      // Sheet!Cell or Cell ref
      let targetIdx = sheetIdx;
      let cellPart = token;
      const bang = token.indexOf('!');
      if (bang !== -1) {
        const sName = token.slice(0, bang).replace(/^'|'$/g, '');
        const idx = workbook.sheets.findIndex((s) => s.name.toLowerCase() === sName.toLowerCase());
        if (idx !== -1) targetIdx = idx;
        cellPart = token.slice(bang + 1);
      }

      if (parseCellRef(cellPart)) {
        const refVal = evaluateSheetCell(workbook, targetIdx, cellPart.replace(/\$/g, ''), cache, visiting);
        if (refVal && typeof refVal === 'object' && refVal.__err) return refVal;
        if (refVal === '' || refVal === null || refVal === undefined) {
          jsExpr += '0';
        } else if (typeof refVal === 'number' || typeof refVal === 'boolean') {
          jsExpr += String(refVal);
        } else {
          jsExpr += JSON.stringify(refVal);
        }
        i = j;
        continue;
      }

      if (token.toUpperCase() === 'TRUE' || token.toUpperCase() === 'FALSE') {
        jsExpr += token.toLowerCase();
        i = j;
        continue;
      }

      return { __err: '#NAME?' };
    }

    // Comparison operators: <> -> !==, single = -> ===
    if (ch === '<' && trimmed[i + 1] === '>') {
      jsExpr += '!==';
      i += 2;
      continue;
    }
    if (ch === '=' && trimmed[i - 1] !== '<' && trimmed[i - 1] !== '>' && trimmed[i + 1] !== '=') {
      jsExpr += '===';
      i++;
      continue;
    }
    if (ch === '^') {
      jsExpr += '**';
      i++;
      continue;
    }

    if (/[0-9.+\-*/()<>!=\s]/.test(ch)) {
      jsExpr += ch;
      i++;
      continue;
    }

    return { __err: '#VALUE!' };
  }

  // Evaluate pure arithmetic/comparison expression safely
  const fn = new Function(`"use strict"; return (${jsExpr});`);
  const evaluated = fn();
  if (typeof evaluated === 'number' && !Number.isFinite(evaluated)) {
    return { __err: '#DIV/0!' };
  }
  return evaluated;
}

function isBalancedOuterParens(str, openParenIndex) {
  let depth = 0;
  let inQuotes = false;
  for (let i = openParenIndex; i < str.length; i++) {
    const ch = str[i];
    if (ch === '"') inQuotes = !inQuotes;
    else if (!inQuotes) {
      if (ch === '(') depth++;
      else if (ch === ')') {
        depth--;
        if (depth === 0) return i === str.length - 1;
      }
    }
  }
  return false;
}

// --- Sheet Structure Operations ---

export function addSheet(workbook, proposedName = null) {
  let idx = workbook.sheets.length + 1;
  let name = proposedName || `Sheet${idx}`;
  while (workbook.sheets.some((s) => s.name.toLowerCase() === name.toLowerCase())) {
    idx++;
    name = `Sheet${idx}`;
  }
  workbook.sheets.push({ name, ...createEmptyGrid(30, 12) });
  workbook.activeSheetIndex = workbook.sheets.length - 1;
  return workbook.sheets[workbook.activeSheetIndex];
}

export function renameSheet(workbook, sheetIndex, newName) {
  const clean = String(newName || '').trim().slice(0, 31);
  if (!clean || !workbook.sheets[sheetIndex]) return false;
  if (workbook.sheets.some((s, i) => i !== sheetIndex && s.name.toLowerCase() === clean.toLowerCase())) {
    return false;
  }
  workbook.sheets[sheetIndex].name = clean;
  return true;
}

export function deleteSheet(workbook, sheetIndex) {
  if (workbook.sheets.length <= 1 || !workbook.sheets[sheetIndex]) return false;
  workbook.sheets.splice(sheetIndex, 1);
  if (workbook.activeSheetIndex >= workbook.sheets.length) {
    workbook.activeSheetIndex = workbook.sheets.length - 1;
  }
  return true;
}

export function insertRow(sheet, atRowIndex) {
  const updated = {};
  for (const [addr, cell] of Object.entries(sheet.cells)) {
    const pos = parseCellRef(addr);
    if (!pos) continue;
    const newR = pos.r >= atRowIndex ? pos.r + 1 : pos.r;
    updated[formatCellRef(newR, pos.c)] = cell;
  }
  sheet.cells = updated;
  sheet.rows += 1;
}

export function deleteRow(sheet, rowIndex) {
  if (sheet.rows <= 1) return;
  const updated = {};
  for (const [addr, cell] of Object.entries(sheet.cells)) {
    const pos = parseCellRef(addr);
    if (!pos || pos.r === rowIndex) continue;
    const newR = pos.r > rowIndex ? pos.r - 1 : pos.r;
    updated[formatCellRef(newR, pos.c)] = cell;
  }
  sheet.cells = updated;
  sheet.rows = Math.max(1, sheet.rows - 1);
}

export function insertColumn(sheet, atColIndex) {
  const updated = {};
  for (const [addr, cell] of Object.entries(sheet.cells)) {
    const pos = parseCellRef(addr);
    if (!pos) continue;
    const newC = pos.c >= atColIndex ? pos.c + 1 : pos.c;
    updated[formatCellRef(pos.r, newC)] = cell;
  }
  sheet.cells = updated;
  sheet.cols += 1;
}

export function deleteColumn(sheet, colIndex) {
  if (sheet.cols <= 1) return;
  const updated = {};
  for (const [addr, cell] of Object.entries(sheet.cells)) {
    const pos = parseCellRef(addr);
    if (!pos || pos.c === colIndex) continue;
    const newC = pos.c > colIndex ? pos.c - 1 : pos.c;
    updated[formatCellRef(pos.r, newC)] = cell;
  }
  sheet.cells = updated;
  sheet.cols = Math.max(1, sheet.cols - 1);
}

export function sortSheetByColumn(sheet, colIndex, ascending = true, hasHeader = true) {
  const startRow = hasHeader ? 1 : 0;
  let maxUsedRow = -1;
  let maxUsedCol = 0;

  for (const addr of Object.keys(sheet.cells)) {
    const pos = parseCellRef(addr);
    if (pos) {
      if (pos.r > maxUsedRow) maxUsedRow = pos.r;
      if (pos.c > maxUsedCol) maxUsedCol = pos.c;
    }
  }
  if (maxUsedRow < startRow) return;

  const rowRecords = [];
  for (let r = startRow; r <= maxUsedRow; r++) {
    const rowCells = [];
    let hasAny = false;
    for (let c = 0; c <= maxUsedCol; c++) {
      const cell = sheet.cells[formatCellRef(r, c)] || null;
      if (cell && cell.raw !== '') hasAny = true;
      rowCells.push(cell);
    }
    if (hasAny) rowRecords.push(rowCells);
  }

  rowRecords.sort((a, b) => {
    const va = a[colIndex]?.value ?? '';
    const vb = b[colIndex]?.value ?? '';
    const na = typeof va === 'number' ? va : Number(va);
    const nb = typeof vb === 'number' ? vb : Number(vb);
    let cmp;
    if (va !== '' && vb !== '' && Number.isFinite(na) && Number.isFinite(nb)) {
      cmp = na - nb;
    } else {
      cmp = String(va).localeCompare(String(vb), undefined, { numeric: true, sensitivity: 'base' });
    }
    return ascending ? cmp : -cmp;
  });

  // Clear sortable area and rewrite
  for (let r = startRow; r <= maxUsedRow; r++) {
    for (let c = 0; c <= maxUsedCol; c++) {
      delete sheet.cells[formatCellRef(r, c)];
    }
  }

  rowRecords.forEach((rowCells, idx) => {
    const r = startRow + idx;
    rowCells.forEach((cell, c) => {
      if (cell) sheet.cells[formatCellRef(r, c)] = cell;
    });
  });
}

/**
 * Exports the workbook to binary Uint8Array (.xlsx, .xls, or .csv).
 */
export function exportSpreadsheetBuffer(workbook, format = 'xlsx', xlsxLib = null) {
  const XLSX = resolveXlsxLib(xlsxLib);
  recalculateWorkbook(workbook);

  const fmt = format.replace(/^\./, '').toLowerCase();

  if (fmt === 'csv') {
    const activeSheet = workbook.sheets[workbook.activeSheetIndex] || workbook.sheets[0];
    const ws = buildSheetJsWorksheet(activeSheet, XLSX);
    const csvText = XLSX.utils.sheet_to_csv(ws);
    return new TextEncoder().encode(csvText);
  }

  const outWb = XLSX.utils.book_new();
  for (const sheet of workbook.sheets) {
    const ws = buildSheetJsWorksheet(sheet, XLSX);
    XLSX.utils.book_append_sheet(outWb, ws, sheet.name.slice(0, 31) || 'Sheet');
  }

  const bookType = fmt === 'xls' ? 'biff8' : 'xlsx';
  const out = XLSX.write(outWb, { type: 'array', bookType });
  return out instanceof Uint8Array ? out : new Uint8Array(out);
}

function buildSheetJsWorksheet(sheet, XLSX) {
  const ws = {};
  let maxR = 0;
  let maxC = 0;
  let hasCells = false;

  for (const [addr, cell] of Object.entries(sheet.cells)) {
    const pos = parseCellRef(addr);
    if (!pos) continue;
    if (cell.raw === '' && !cell.formula) continue;
    hasCells = true;
    if (pos.r > maxR) maxR = pos.r;
    if (pos.c > maxC) maxC = pos.c;

    const val = cell.value;
    let t = 's';
    let v = val === undefined || val === null ? '' : val;
    if (typeof v === 'number') t = 'n';
    else if (typeof v === 'boolean') t = 'b';
    else v = String(v);

    const cellObj = { t, v };
    if (cell.formula) {
      cellObj.f = cell.formula;
    }
    ws[addr] = cellObj;
  }

  ws['!ref'] = hasCells ? `A1:${formatCellRef(maxR, maxC)}` : 'A1:A1';
  if (sheet.colWidths && Object.keys(sheet.colWidths).length > 0) {
    const cols = [];
    for (let c = 0; c <= maxC; c++) {
      cols.push(sheet.colWidths[c] ? { wpx: sheet.colWidths[c] } : { wch: 14 });
    }
    ws['!cols'] = cols;
  }
  return ws;
}
