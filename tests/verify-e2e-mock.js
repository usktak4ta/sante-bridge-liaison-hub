/**
 * @fileoverview SANTE-BRIDGE 全自動E2Eモック検証スクリプト
 * GAS環境（SpreadsheetApp, DriveApp, DocumentApp, UrlFetchApp, PropertiesService, Logger, LockService）を
 * ローカルのNode.js上でモック化し、タスク1〜3およびコンプライアンス基準を自動検証する。
 * ※ 外部API通信は一切発生せず、すべて架空のダミーデータ（「山田太郎」「○○中央病院」「△△中央病院」等）で検証する。
 */

const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');

const ROOT_DIR = path.resolve(__dirname, '..');
const SRC_DIR = path.join(ROOT_DIR, 'src');

// ============================================================================
// Ин-メモリ Spreadsheet / Sheet / Range モック実装
// ============================================================================
class MockRange {
  constructor(sheet, row, col, numRows = 1, numCols = 1) {
    this.sheet = sheet;
    this.row = row;
    this.col = col;
    this.numRows = numRows;
    this.numCols = numCols;
  }
  getSheet() {
    return this.sheet;
  }
  getRow() {
    return this.row;
  }
  getColumn() {
    return this.col;
  }
  getNumRows() {
    return this.numRows;
  }
  getNumColumns() {
    return this.numCols;
  }
  getValue() {
    return this.sheet._getCell(this.row, this.col).value;
  }
  setValue(val) {
    this.sheet._getCell(this.row, this.col).value = val;
    return this;
  }
  getFormula() {
    return this.sheet._getCell(this.row, this.col).formula || '';
  }
  setFormula(formulaStr) {
    const f = String(formulaStr || '');
    const cell = this.sheet._getCell(this.row, this.col);
    cell.formula = f;
    cell.value = f;
    return this;
  }
  merge() {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._getCell(this.row + r, this.col + c).merged = true;
      }
    }
    return this;
  }
  getValues() {
    const res = [];
    for (let r = 0; r < this.numRows; r++) {
      const rowArr = [];
      for (let c = 0; c < this.numCols; c++) {
        rowArr.push(this.sheet._getCell(this.row + r, this.col + c).value);
      }
      res.push(rowArr);
    }
    return res;
  }
  setValues(matrix) {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._getCell(this.row + r, this.col + c).value =
          matrix[r] && matrix[r][c] !== undefined ? matrix[r][c] : '';
      }
    }
    return this;
  }
  getNote() {
    return this.sheet._getCell(this.row, this.col).note;
  }
  setNote(noteStr) {
    this.sheet._getCell(this.row, this.col).note = String(noteStr || '');
    this.sheet._noteEvents.push({
      type: 'setNote',
      row: this.row,
      col: this.col,
      note: String(noteStr || ''),
    });
    return this;
  }
  getNotes() {
    const res = [];
    for (let r = 0; r < this.numRows; r++) {
      const rowArr = [];
      for (let c = 0; c < this.numCols; c++) {
        rowArr.push(this.sheet._getCell(this.row + r, this.col + c).note);
      }
      res.push(rowArr);
    }
    return res;
  }
  setNotes(notesMatrix) {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        const val = notesMatrix[r] && notesMatrix[r][c] !== undefined ? String(notesMatrix[r][c]) : '';
        this.sheet._getCell(this.row + r, this.col + c).note = val;
        this.sheet._noteEvents.push({
          type: 'setNotes',
          row: this.row + r,
          col: this.col + c,
          note: val,
        });
      }
    }
    return this;
  }
  clearNote() {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._getCell(this.row + r, this.col + c).note = '';
        this.sheet._noteEvents.push({
          type: 'clearNote',
          row: this.row + r,
          col: this.col + c,
          note: '',
        });
      }
    }
    return this;
  }
  clearContent() {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._getCell(this.row + r, this.col + c).value = '';
      }
    }
    return this;
  }
  clearDataValidations() {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        const cell = this.sheet._getCell(this.row + r, this.col + c);
        cell.dataValidation = null;
        cell.hasCheckbox = false;
      }
    }
    return this;
  }
  setNumberFormat(fmt) {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._getCell(this.row + r, this.col + c).numberFormat = String(fmt || '');
      }
    }
    return this;
  }
  getNumberFormat() {
    return this.sheet._getCell(this.row, this.col).numberFormat || '';
  }
  getNumberFormats() {
    this.sheet._batchOps.push('getNumberFormats');
    const res = [];
    for (let r = 0; r < this.numRows; r++) {
      const rowArr = [];
      for (let c = 0; c < this.numCols; c++) {
        rowArr.push(this.sheet._getCell(this.row + r, this.col + c).numberFormat || '');
      }
      res.push(rowArr);
    }
    return res;
  }
  setNumberFormats(matrix) {
    this.sheet._batchOps.push('setNumberFormats');
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        const fmt = matrix[r] && matrix[r][c] !== undefined && matrix[r][c] !== null ? String(matrix[r][c]) : '';
        this.sheet._getCell(this.row + r, this.col + c).numberFormat = fmt;
      }
    }
    return this;
  }
  setDataValidation(rule) {
    this.sheet._lastDataValidation = rule;
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        const cell = this.sheet._getCell(this.row + r, this.col + c);
        cell.dataValidation = rule || null;
        if (rule && rule.criteriaType === 'CHECKBOX') {
          cell.hasCheckbox = true;
        }
      }
    }
    return this;
  }
  getDataValidation() {
    return this.sheet._getCell(this.row, this.col).dataValidation || null;
  }
  getDataValidations() {
    this.sheet._batchOps.push('getDataValidations');
    const res = [];
    for (let r = 0; r < this.numRows; r++) {
      const rowArr = [];
      for (let c = 0; c < this.numCols; c++) {
        rowArr.push(this.sheet._getCell(this.row + r, this.col + c).dataValidation || null);
      }
      res.push(rowArr);
    }
    return res;
  }
  setDataValidations(matrix) {
    this.sheet._batchOps.push('setDataValidations');
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        const rule = matrix[r] && matrix[r][c] !== undefined ? matrix[r][c] : null;
        const cell = this.sheet._getCell(this.row + r, this.col + c);
        cell.dataValidation = rule || null;
        cell.hasCheckbox = Boolean(rule && rule.criteriaType === 'CHECKBOX');
      }
    }
    return this;
  }
  insertCheckboxes() {
    const checkboxRule = {
      criteriaType: 'CHECKBOX',
      listValues: [],
      allowInvalid: false,
      getCriteriaType() {
        return 'CHECKBOX';
      },
      getCriteriaValues() {
        return [];
      },
      getAllowInvalid() {
        return false;
      },
    };
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        const cell = this.sheet._getCell(this.row + r, this.col + c);
        cell.hasCheckbox = true;
        cell.dataValidation = checkboxRule;
      }
    }
    return this;
  }
  hasCheckbox() {
    return Boolean(this.sheet._getCell(this.row, this.col).hasCheckbox);
  }
  setBorder(top, left, bottom, right, vertical, horizontal) {
    const enabled = Boolean(top || left || bottom || right || vertical || horizontal);
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._getCell(this.row + r, this.col + c).hasBorder = enabled;
      }
    }
    return this;
  }
  hasBorder() {
    return Boolean(this.sheet._getCell(this.row, this.col).hasBorder);
  }
  setHorizontalAlignment(align) {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._getCell(this.row + r, this.col + c).horizontalAlignment = align ? String(align) : '';
      }
    }
    return this;
  }
  getHorizontalAlignment() {
    return this.sheet._getCell(this.row, this.col).horizontalAlignment || '';
  }
  getHorizontalAlignments() {
    this.sheet._batchOps.push('getHorizontalAlignments');
    const res = [];
    for (let r = 0; r < this.numRows; r++) {
      const rowArr = [];
      for (let c = 0; c < this.numCols; c++) {
        rowArr.push(this.sheet._getCell(this.row + r, this.col + c).horizontalAlignment || '');
      }
      res.push(rowArr);
    }
    return res;
  }
  setHorizontalAlignments(matrix) {
    this.sheet._batchOps.push('setHorizontalAlignments');
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        const val = matrix[r] && matrix[r][c] !== undefined ? matrix[r][c] : null;
        this.sheet._getCell(this.row + r, this.col + c).horizontalAlignment = val ? String(val) : '';
      }
    }
    return this;
  }
  setVerticalAlignment(align) {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._getCell(this.row + r, this.col + c).verticalAlignment = align ? String(align) : '';
      }
    }
    return this;
  }
  getVerticalAlignment() {
    return this.sheet._getCell(this.row, this.col).verticalAlignment || '';
  }
  getVerticalAlignments() {
    this.sheet._batchOps.push('getVerticalAlignments');
    const res = [];
    for (let r = 0; r < this.numRows; r++) {
      const rowArr = [];
      for (let c = 0; c < this.numCols; c++) {
        rowArr.push(this.sheet._getCell(this.row + r, this.col + c).verticalAlignment || '');
      }
      res.push(rowArr);
    }
    return res;
  }
  setVerticalAlignments(matrix) {
    this.sheet._batchOps.push('setVerticalAlignments');
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        const val = matrix[r] && matrix[r][c] !== undefined ? matrix[r][c] : null;
        this.sheet._getCell(this.row + r, this.col + c).verticalAlignment = val ? String(val) : '';
      }
    }
    return this;
  }
  setFontWeight(weight) {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._getCell(this.row + r, this.col + c).fontWeight = weight ? String(weight) : '';
      }
    }
    return this;
  }
  getFontWeight() {
    return this.sheet._getCell(this.row, this.col).fontWeight || '';
  }
  getFontWeights() {
    this.sheet._batchOps.push('getFontWeights');
    const res = [];
    for (let r = 0; r < this.numRows; r++) {
      const rowArr = [];
      for (let c = 0; c < this.numCols; c++) {
        rowArr.push(this.sheet._getCell(this.row + r, this.col + c).fontWeight || '');
      }
      res.push(rowArr);
    }
    return res;
  }
  setFontWeights(matrix) {
    this.sheet._batchOps.push('setFontWeights');
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        const val = matrix[r] && matrix[r][c] !== undefined ? matrix[r][c] : null;
        this.sheet._getCell(this.row + r, this.col + c).fontWeight = val ? String(val) : '';
      }
    }
    return this;
  }
  setFontColor(color) {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._getCell(this.row + r, this.col + c).fontColor = color ? String(color) : '';
      }
    }
    return this;
  }
  getFontColor() {
    return this.sheet._getCell(this.row, this.col).fontColor || '';
  }
  getFontColors() {
    this.sheet._batchOps.push('getFontColors');
    const res = [];
    for (let r = 0; r < this.numRows; r++) {
      const rowArr = [];
      for (let c = 0; c < this.numCols; c++) {
        rowArr.push(this.sheet._getCell(this.row + r, this.col + c).fontColor || '');
      }
      res.push(rowArr);
    }
    return res;
  }
  setFontColors(matrix) {
    this.sheet._batchOps.push('setFontColors');
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        const val = matrix[r] && matrix[r][c] !== undefined ? matrix[r][c] : null;
        this.sheet._getCell(this.row + r, this.col + c).fontColor = val ? String(val) : '';
      }
    }
    return this;
  }
  setFontSize(size) {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._getCell(this.row + r, this.col + c).fontSize = size;
      }
    }
    return this;
  }
  setWrap(flag) {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._getCell(this.row + r, this.col + c).wrap = Boolean(flag);
      }
    }
    return this;
  }
  isWrap() {
    return Boolean(this.sheet._getCell(this.row, this.col).wrap);
  }
  breakApart() {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._getCell(this.row + r, this.col + c).merged = false;
      }
    }
    return this;
  }
  setBackground(bg) {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._getCell(this.row + r, this.col + c).background = bg ? String(bg) : '';
      }
    }
    return this;
  }
  getBackground() {
    return this.sheet._getCell(this.row, this.col).background || '';
  }
  getBackgrounds() {
    this.sheet._batchOps.push('getBackgrounds');
    const res = [];
    for (let r = 0; r < this.numRows; r++) {
      const rowArr = [];
      for (let c = 0; c < this.numCols; c++) {
        rowArr.push(this.sheet._getCell(this.row + r, this.col + c).background || '#ffffff');
      }
      res.push(rowArr);
    }
    return res;
  }
  setBackgrounds(matrix) {
    this.sheet._batchOps.push('setBackgrounds');
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        const bg = matrix[r] && matrix[r][c] !== undefined ? matrix[r][c] : null;
        const bgStr = bg ? String(bg) : '';
        this.sheet._getCell(this.row + r, this.col + c).background =
          bgStr && bgStr.toLowerCase() !== '#ffffff' ? bgStr : '';
      }
    }
    return this;
  }
}

let nextMockSheetId = 1;

class MockSheet {
  constructor(name, parent, opts) {
    const options = opts || {};
    this._sheetId = nextMockSheetId++;
    this.name = name;
    this.parent = parent;
    this.cells = new Map();
    this._noteEvents = [];
    this._batchOps = [];
    this.conditionalRules = [];
    this._maxRows = options.maxRows || 500;
    this._maxCols = options.maxCols || 26;
    this._strictBounds = Boolean(options.strictBounds);
  }
  getSheetId() {
    return this._sheetId;
  }
  getName() {
    return this.name;
  }
  getParent() {
    return this.parent;
  }
  _key(r, c) {
    return `${r}:${c}`;
  }
  _getCell(r, c) {
    const k = this._key(r, c);
    if (!this.cells.has(k)) {
      this.cells.set(k, { value: '', note: '' });
    }
    return this.cells.get(k);
  }
  getLastRow() {
    let maxR = 0;
    for (const [k, cell] of this.cells.entries()) {
      if (cell.value !== '' && cell.value !== null && cell.value !== undefined) {
        const r = parseInt(k.split(':')[0], 10);
        if (r > maxR) maxR = r;
      }
    }
    return maxR;
  }
  getLastColumn() {
    let maxC = 0;
    for (const [k, cell] of this.cells.entries()) {
      if (cell.value !== '' && cell.value !== null && cell.value !== undefined) {
        const c = parseInt(k.split(':')[1], 10);
        if (c > maxC) maxC = c;
      }
    }
    return maxC;
  }
  getMaxRows() {
    return this._strictBounds ? this._maxRows : Math.max(this.getLastRow(), this._maxRows);
  }
  getMaxColumns() {
    return this._strictBounds ? this._maxCols : Math.max(this.getLastColumn(), this._maxCols);
  }
  insertRowsAfter(afterPosition, howMany) {
    const count = Math.max(0, Number(howMany) || 0);
    this._maxRows += count;
    return this;
  }
  insertColumnsAfter(afterPosition, howMany) {
    const count = Math.max(0, Number(howMany) || 0);
    this._maxCols += count;
    return this;
  }
  getRange(arg1, arg2, arg3, arg4) {
    if (typeof arg1 === 'string') {
      if (arg1 === 'C2:C3') return new MockRange(this, 2, 3, 2, 1);
      if (arg1 === 'C2') return new MockRange(this, 2, 3, 1, 1);
      if (arg1 === 'B2') return new MockRange(this, 2, 2, 1, 1);
      if (arg1 === 'B3') return new MockRange(this, 3, 2, 1, 1);
      const a1Match = arg1.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/i);
      if (a1Match) {
        const colFromLetters = (letters) => {
          let n = 0;
          const up = letters.toUpperCase();
          for (let i = 0; i < up.length; i++) {
            n = n * 26 + (up.charCodeAt(i) - 64);
          }
          return n;
        };
        const r1 = parseInt(a1Match[2], 10);
        const c1 = colFromLetters(a1Match[1]);
        const r2 = a1Match[4] ? parseInt(a1Match[4], 10) : r1;
        const c2 = a1Match[3] ? colFromLetters(a1Match[3]) : c1;
        return new MockRange(this, r1, c1, r2 - r1 + 1, c2 - c1 + 1);
      }
      return new MockRange(this, 1, 1, 1, 1);
    }
    const row = arg1;
    const col = arg2;
    const numRows = arg3 || 1;
    const numCols = arg4 || 1;
    if (this._strictBounds) {
      if (row < 1 || col < 1 || numRows < 1 || numCols < 1) {
        throw new Error(`Invalid range coordinates: (${row},${col},${numRows},${numCols})`);
      }
      if (row + numRows - 1 > this._maxRows) {
        throw new Error(
          `Range row out of bounds on "${this.name}": requested endRow=${row + numRows - 1} > maxRows=${this._maxRows}`
        );
      }
      if (col + numCols - 1 > this._maxCols) {
        throw new Error(
          `Range column out of bounds on "${this.name}": requested endCol=${col + numCols - 1} > maxCols=${this._maxCols}`
        );
      }
    }
    return new MockRange(this, row, col, numRows, numCols);
  }
  setActiveRange(range) {
    this._activeRange = range;
    this._activeRangeList = null;
    if (this.parent) {
      this.parent._activeSheet = this;
      this.parent._activeRange = range;
      this.parent._activeRangeList = null;
    }
    return range;
  }
  getActiveRange() {
    return this._activeRange || null;
  }
  setActiveRangeList(ranges) {
    const list = Array.isArray(ranges) ? ranges.slice() : [];
    const rangeListObj = {
      getRanges: () => list.slice(),
    };
    this._activeRangeList = rangeListObj;
    this._activeRange = list.length > 0 ? list[0] : null;
    if (this.parent) {
      this.parent._activeSheet = this;
      this.parent._activeRangeList = rangeListObj;
      this.parent._activeRange = this._activeRange;
    }
    return rangeListObj;
  }
  getActiveRangeList() {
    return this._activeRangeList || null;
  }
  setFrozenRows(n) {
    this._frozenRows = Number(n) || 0;
  }
  getFrozenRows() {
    return this._frozenRows || 0;
  }
  setFrozenColumns(n) {
    this._frozenCols = Number(n) || 0;
  }
  getFrozenColumns() {
    return this._frozenCols || 0;
  }
  setColumnWidth(col, width) {
    if (!this._columnWidths) this._columnWidths = new Map();
    this._columnWidths.set(Number(col), Number(width));
  }
  getColumnWidth(col) {
    return this._columnWidths ? this._columnWidths.get(Number(col)) || 100 : 100;
  }
  showSheet() {
    this._hidden = false;
    return this;
  }
  hideSheet() {
    this._hidden = true;
    return this;
  }
  isSheetHidden() {
    return Boolean(this._hidden);
  }
  setName(newName) {
    if (state.failSetName) {
      throw new Error('Simulated setName failure');
    }
    const targetName = String(newName || '').trim();
    if (!targetName) {
      throw new Error('Invalid sheet name');
    }
    if (targetName === this.name) return this;
    if (this.parent) {
      if (this.parent.sheets.has(targetName)) {
        throw new Error(`A sheet with the name "${targetName}" already exists.`);
      }
      const rebuilt = new Map();
      for (const [k, v] of this.parent.sheets.entries()) {
        if (k === this.name) {
          rebuilt.set(targetName, this);
        } else {
          rebuilt.set(k, v);
        }
      }
      this.parent.sheets = rebuilt;
    }
    this.name = targetName;
    return this;
  }
  copyTo(targetSpreadsheet) {
    if (state.failCopyTo) {
      throw new Error('Simulated copyTo failure');
    }
    const destSs = targetSpreadsheet || this.parent;
    let copyName = `${this.name} のコピー`;
    let seq = 2;
    while (destSs && destSs.sheets && destSs.sheets.has(copyName)) {
      copyName = `${this.name} のコピー ${seq}`;
      seq++;
    }
    const clone = new MockSheet(copyName, destSs, {
      maxRows: this._maxRows,
      maxCols: this._maxCols,
      strictBounds: this._strictBounds,
    });
    for (const [k, cell] of this.cells.entries()) {
      clone.cells.set(k, { ...cell });
    }
    clone.conditionalRules = this.conditionalRules.slice();
    clone._frozenRows = this._frozenRows || 0;
    clone._frozenCols = this._frozenCols || 0;
    clone._hidden = Boolean(this._hidden);
    if (this._columnWidths) {
      clone._columnWidths = new Map(this._columnWidths);
    }
    if (destSs && destSs.sheets) {
      destSs.sheets.set(copyName, clone);
    }
    return clone;
  }
  clearNotes() {
    for (const cell of this.cells.values()) {
      cell.note = '';
    }
    return this;
  }
  getConditionalFormatRules() {
    return this.conditionalRules;
  }
  setConditionalFormatRules(rules) {
    this.conditionalRules = rules;
  }
  clear() {
    this.cells.clear();
    this._noteEvents.length = 0;
    this.conditionalRules = [];
  }
}

class MockSpreadsheet {
  constructor() {
    this.sheets = new Map();
    this.toasts = [];
    this._activeSheet = null;
    this._activeRange = null;
    this._activeRangeList = null;
    this._deletedSheetNames = [];
  }
  getSheets() {
    return Array.from(this.sheets.values());
  }
  getSheetByName(name) {
    return this.sheets.get(name) || null;
  }
  getActiveSheet() {
    return this._activeSheet || this.sheets.values().next().value || null;
  }
  setActiveSheet(sheet) {
    this._activeSheet = sheet;
    this._activeRange = sheet && typeof sheet.getActiveRange === 'function' ? sheet.getActiveRange() : null;
    this._activeRangeList =
      sheet && typeof sheet.getActiveRangeList === 'function' ? sheet.getActiveRangeList() : null;
    return sheet;
  }
  getActiveRange() {
    return this._activeRange || (this._activeSheet ? this._activeSheet.getActiveRange() : null);
  }
  getActiveRangeList() {
    return (
      this._activeRangeList ||
      (this._activeSheet && typeof this._activeSheet.getActiveRangeList === 'function'
        ? this._activeSheet.getActiveRangeList()
        : null)
    );
  }
  deleteSheet(sheet) {
    if (state.failDeleteSheet) {
      throw new Error('Simulated deleteSheet failure');
    }
    if (!sheet) {
      throw new Error('Cannot delete null sheet');
    }
    let foundKey = null;
    const targetId = typeof sheet.getSheetId === 'function' ? sheet.getSheetId() : null;
    for (const [k, v] of this.sheets.entries()) {
      if (v === sheet || (targetId !== null && typeof v.getSheetId === 'function' && v.getSheetId() === targetId)) {
        foundKey = k;
        break;
      }
    }
    if (foundKey === null) {
      throw new Error('Sheet not found in spreadsheet');
    }
    const deleted = this.sheets.get(foundKey);
    this.sheets.delete(foundKey);
    this._deletedSheetNames.push(deleted.getName());
    if (this._activeSheet === deleted) {
      this._activeSheet = this.sheets.values().next().value || null;
      this._activeRange = this._activeSheet ? this._activeSheet.getActiveRange() : null;
      this._activeRangeList = this._activeSheet ? this._activeSheet.getActiveRangeList() : null;
    }
  }
  insertSheet(name, indexOrOpts, maybeOpts) {
    const opts =
      typeof indexOrOpts === 'object' && indexOrOpts !== null
        ? indexOrOpts
        : maybeOpts || undefined;
    const s = new MockSheet(name, this, opts);
    if (typeof indexOrOpts === 'number' && !isNaN(indexOrOpts)) {
      const entries = Array.from(this.sheets.entries());
      const clampedIdx = Math.max(0, Math.min(indexOrOpts, entries.length));
      entries.splice(clampedIdx, 0, [name, s]);
      this.sheets = new Map(entries);
    } else {
      this.sheets.set(name, s);
    }
    // GAS 本番挙動と同様に insertSheet は新規タブをアクティブ化する
    this._activeSheet = s;
    return s;
  }
  toast(msg, title, timeout) {
    this.toasts.push({ msg, title, timeout });
  }
}

// ============================================================================
// テストサンドボックス構築
// ============================================================================
const state = {
  logs: [],
  httpRequests: [],
  docReplacements: [],
  props: {
    KINTONE_DOMAIN: 'example.cybozu.com',
    KINTONE_APP_ID: '195',
    KINTONE_API_TOKEN: 'dummy-kintone-token',
    REPORT_TEMPLATE_DOC_ID: 'dummy-template-doc-id',
    SLACK_WEBHOOK_URL: 'https://hooks.slack.com/services/T000/B000/DUMMY',
    LW_CLIENT_ID: 'dummy-lw-client-id',
    LW_CLIENT_SECRET: 'dummy-lw-secret',
    LW_SERVICE_ACCOUNT: 'dummy-sa@example.com',
    LW_PRIVATE_KEY: 'dummy-private-key',
    LW_BOT_ID: '99999',
    LW_REMINDER_TARGET_ID: 'channel-dummy-001',
  },
  failTemplateFetch: false,
  lwMessageHttpStatus: 200,
  lwMessageResponseBody: '{"status":"ok"}',
  kintoneHttpStatus: 200,
  kintoneResponseBody: null,
  activeSpreadsheet: new MockSpreadsheet(),
};

const sandbox = {
  Object,
  Array,
  String,
  Number,
  Boolean,
  Date,
  Math,
  RegExp,
  Set,
  Map,
  Error,
  JSON,
  parseInt,
  isNaN,
  Logger: {
    log: (msg) => state.logs.push(String(msg)),
  },
  PropertiesService: {
    getScriptProperties: () => ({
      getProperty: (k) => (state.props[k] !== undefined ? state.props[k] : ''),
      getProperties: () => ({ ...state.props }),
      setProperty: (k, v) => {
        state.props[k] = v;
      },
    }),
  },
  LockService: {
    getScriptLock: () => ({
      tryLock: (timeoutMs) => {
        state.lockTryCount = (state.lockTryCount || 0) + 1;
        state.lastLockTimeoutMs = timeoutMs;
        return !state.lockBusy;
      },
      releaseLock: () => {
        state.lockReleaseCount = (state.lockReleaseCount || 0) + 1;
      },
    }),
  },
  Utilities: {
    formatDate: (d, tz, fmt) => {
      const dt = d instanceof Date && !isNaN(d.getTime()) ? d : new Date('2026-10-31T09:00:00+09:00');
      const yyyy = dt.getFullYear();
      const mm = String(dt.getMonth() + 1).padStart(2, '0');
      const dd = String(dt.getDate()).padStart(2, '0');
      if (fmt === 'yyyy/MM/dd') return `${yyyy}/${mm}/${dd}`;
      if (fmt === 'yyyy-MM-dd HH:mm:ss') return `${yyyy}-${mm}-${dd} 09:00:00`;
      if (fmt === 'yyyyMMdd-HHmm') {
        const jst = new Date(dt.getTime() + 9 * 60 * 60 * 1000);
        const jy = jst.getUTCFullYear();
        const jm = String(jst.getUTCMonth() + 1).padStart(2, '0');
        const jd = String(jst.getUTCDate()).padStart(2, '0');
        const jh = String(jst.getUTCHours()).padStart(2, '0');
        const jmin = String(jst.getUTCMinutes()).padStart(2, '0');
        return `${jy}${jm}${jd}-${jh}${jmin}`;
      }
      return `${yyyy}-${mm}-${dd}`;
    },
    base64Encode: () => 'ZHVtbXk=',
    base64EncodeWebSafe: () => 'dummysig',
    computeRsaSha256Signature: () => [1, 2, 3, 4],
    Charset: { UTF_8: 'UTF-8' },
  },
  DriveApp: {
    getFileById: (id) => {
      if (state.failTemplateFetch) {
        const err = new Error(`Template ID ${id} could not be opened`);
        err.stack = `Error: Template ID ${id} could not be opened\n    at generateFirstReportDoc (DocGenerator.js:74:28)`;
        throw err;
      }
      return {
        makeCopy: (title) => {
          state.docCopyCount = (state.docCopyCount || 0) + 1;
          const seq = state.docCopyCount;
          return {
            getId: () => `copied-doc-${String(seq).padStart(3, '0')}`,
            getUrl: () => `https://docs.google.com/document/d/copied-doc-${String(seq).padStart(3, '0')}/edit`,
            getName: () => title,
          };
        },
      };
    },
    getFolderById: () => ({}),
  },
  DocumentApp: {
    openById: () => ({
      getBody: () => ({
        replaceText: (pat, val) => state.docReplacements.push({ pat, val }),
      }),
      getHeader: () => null,
      getFooter: () => null,
      saveAndClose: () => {},
    }),
  },
  UrlFetchApp: {
    fetch: (url, options) => {
      const parsedPayload =
        options && options.payload && typeof options.payload === 'string'
          ? (() => {
              try {
                return JSON.parse(options.payload);
              } catch (_) {
                return options.payload;
              }
            })()
          : options && options.payload;

      state.httpRequests.push({
        url,
        options,
        parsedPayload,
      });

      // Slack Webhook
      if (url.includes('hooks.slack.com')) {
        if (typeof state.slackWebhookHandler === 'function') {
          return state.slackWebhookHandler(url, options, parsedPayload);
        }
        return {
          getResponseCode: () => 200,
          getContentText: () => 'ok',
        };
      }
      // LINE WORKS OAuth Token
      if (url.includes('auth.worksmobile.com')) {
        return {
          getResponseCode: () => 200,
          getContentText: () => JSON.stringify({ access_token: 'dummy-lw-access-token' }),
        };
      }
      // LINE WORKS Bot Message
      if (url.includes('worksapis.com')) {
        return {
          getResponseCode: () => state.lwMessageHttpStatus,
          getContentText: () => state.lwMessageResponseBody,
        };
      }
      // kintone Form Fields API (項目定義チェック専用)
      if (url.includes('/k/v1/app/form/fields.json')) {
        if (typeof state.kintoneFormFieldsHandler === 'function') {
          return state.kintoneFormFieldsHandler(url, options);
        }
        return {
          getResponseCode: () => 200,
          getContentText: () => JSON.stringify({ properties: {}, revision: '1' }),
        };
      }
      // kintone REST API
      if (url.includes('/k/v1/records.json')) {
        const reqMethod = String((options && options.method) || 'get').toLowerCase();
        if (reqMethod === 'get' && typeof state.kintoneGetHandler === 'function') {
          return state.kintoneGetHandler(url, options);
        }
        if (typeof state.kintoneCustomHandler === 'function') {
          return state.kintoneCustomHandler(url, options, parsedPayload);
        }
        state.kintoneCallCounter = (state.kintoneCallCounter || 0) + 1;
        if (
          state.throwNetworkOnKintoneCallNumber &&
          state.kintoneCallCounter === state.throwNetworkOnKintoneCallNumber
        ) {
          throw new Error('Network timeout while connecting to kintone');
        }
        if (
          state.failOnKintoneCallNumber &&
          state.kintoneCallCounter === state.failOnKintoneCallNumber
        ) {
          return {
            getResponseCode: () => 500,
            getContentText: () => '{"code":"GAIA_SV01","message":"chunk error"}',
          };
        }
        if (state.kintoneHttpStatus && state.kintoneHttpStatus !== 200) {
          return {
            getResponseCode: () => state.kintoneHttpStatus,
            getContentText: () => state.kintoneResponseBody || '{"code":"GAIA_SV01","message":"error"}',
          };
        }
        const count =
          parsedPayload && Array.isArray(parsedPayload.records) ? parsedPayload.records.length : 1;
        return {
          getResponseCode: () => 200,
          getContentText: () =>
            JSON.stringify({
              ids: Array.from({ length: count }, (_, i) => String(9001 + i)),
              revisions: Array.from({ length: count }, () => '1'),
            }),
        };
      }
      return {
        getResponseCode: () => 200,
        getContentText: () => '{}',
      };
    },
  },
  ScriptApp: {
    WeekDay: { MONDAY: 'MONDAY', THURSDAY: 'THURSDAY' },
    getProjectTriggers: () => (state.triggers || []).slice(),
    deleteTrigger: (trigger) => {
      state.triggers = (state.triggers || []).filter((t) => t !== trigger);
    },
    newTrigger: (handlerFunction) => {
      const triggerSpec = {
        handlerFunction,
        everyDaysCount: null,
        everyWeeksCount: null,
        weekDay: null,
        hour: null,
        getHandlerFunction: () => handlerFunction,
      };
      const timeBuilder = {
        everyDays: (days) => {
          triggerSpec.everyDaysCount = days;
          return timeBuilder;
        },
        everyWeeks: (weeks) => {
          triggerSpec.everyWeeksCount = weeks;
          return timeBuilder;
        },
        onWeekDay: (wd) => {
          triggerSpec.weekDay = wd;
          return timeBuilder;
        },
        atHour: (h) => {
          triggerSpec.hour = h;
          return timeBuilder;
        },
        create: () => {
          if (!state.triggers) state.triggers = [];
          state.triggers.push(triggerSpec);
          return triggerSpec;
        },
      };
      return {
        timeBased: () => timeBuilder,
      };
    },
  },
  SpreadsheetApp: {
    BorderStyle: { SOLID: 'SOLID', SOLID_MEDIUM: 'SOLID_MEDIUM' },
    newDataValidation: () => {
      let listValues = [];
      let allowInvalid = false;
      return {
        requireValueInList: (vals) => {
          listValues = vals;
          return {
            setAllowInvalid: (flag) => {
              allowInvalid = Boolean(flag);
              return {
                build: () => ({ listValues, allowInvalid }),
              };
            },
          };
        },
      };
    },
    newConditionalFormatRule: () => {
      let textVal = '';
      let formulaVal = '';
      let bgVal = '';
      let ruleRanges = [];
      const chain = {
        setBackground: (bg) => {
          bgVal = bg;
          return chain;
        },
        setRanges: (r) => {
          ruleRanges = r;
          return chain;
        },
        build: () => ({
          textVal,
          formulaVal,
          bgVal,
          getRanges: () => ruleRanges,
        }),
      };
      return {
        whenTextEqualTo: (t) => {
          textVal = t;
          return chain;
        },
        whenFormulaSatisfied: (f) => {
          formulaVal = f;
          return chain;
        },
      };
    },
    getActiveSpreadsheet: () => state.activeSpreadsheet,
    flush: () => {
      state.flushCount = (state.flushCount || 0) + 1;
    },
    getUi: () => {
      if (state.throwOnGetUi) {
        throw new Error('Cannot call SpreadsheetApp.getUi() from this context.');
      }
      if (state.uiUnavailable) {
        return null;
      }
      return {
      ButtonSet: { OK: 'OK', YES_NO: 'YES_NO' },
      Button: { OK: 'OK', YES: 'YES', NO: 'NO', CLOSE: 'CLOSE' },
      alert: (title, prompt, buttonSet) => {
        if (!state.uiAlerts) state.uiAlerts = [];
        state.uiAlerts.push({
          title: String(title || ''),
          prompt: String(prompt || ''),
          buttonSet: String(buttonSet || ''),
        });
        if (state.throwOnUiAlert) {
          throw new Error('Simulated ui.alert failure');
        }
        if (typeof state.onUiAlert === 'function') {
          state.onUiAlert({ title, prompt, buttonSet });
        }
        return state.uiAlertResponse !== undefined ? state.uiAlertResponse : 'NO';
      },
      showModalDialog: (htmlOutput, title) => {
        if (!state.uiDialogs) state.uiDialogs = [];
        state.uiDialogs.push({ title: String(title || '') });
      },
      createMenu: (menuTitle) => {
        if (!state.menuItems) state.menuItems = [];
        if (!state.subMenus) state.subMenus = [];
        if (!state.menuEntries) state.menuEntries = [];
        const menuObj = {
          title: menuTitle,
          addItem(label, fnName) {
            state.menuItems.push({ menu: menuTitle, label, fnName });
            state.menuEntries.push({ menu: menuTitle, kind: 'item', label, fnName });
            return this;
          },
          addSeparator() {
            state.menuEntries.push({ menu: menuTitle, kind: 'separator' });
            return this;
          },
          addSubMenu(subMenu) {
            if (subMenu && subMenu.title) {
              state.subMenus.push({ parentMenu: menuTitle, subMenu: subMenu.title });
              state.menuEntries.push({ menu: menuTitle, kind: 'submenu', subMenu: subMenu.title });
            }
            return this;
          },
          addToUi() {
            return this;
          },
        };
        return menuObj;
      },
      };
    },
  },
};

vm.createContext(sandbox);

const MODULE_ORDER = [
  'Config.js',
  'LedgerMatcher.js',
  'DocGenerator.js',
  'KintoneClient.js',
  'ReminderService.js',
  'PastDataMigration.js',
  'Code.js',
];

MODULE_ORDER.forEach((file) => {
  const code = fs.readFileSync(path.join(SRC_DIR, file), 'utf8');
  vm.runInContext(code, sandbox, { filename: file });
});

const results = [];
function recordPass(category, description) {
  results.push({ category, description, status: 'PASS' });
  console.log(`✅ [PASS] [${category}] ${description}`);
}

// ============================================================================
// 1. タスク1の自動検証（テンプレート取得失敗時のPHI非出力）
// ============================================================================
{
  state.logs.length = 0;
  state.httpRequests.length = 0;
  state.failTemplateFetch = true;
  state.props.SLACK_WEBHOOK_URL = 'https://hooks.slack.com/services/T000/B000/DUMMY';

  assert.throws(() => {
    sandbox.generateFirstReportDoc(
      {
        visitDate: '2026-10-31',
        patientId: 'P00123',
        patientName: '山田太郎',
        facilityName: '○○中央病院',
        colNumber: 3,
      },
      []
    );
  });

  const slackReqs = state.httpRequests.filter((r) => r.url.includes('hooks.slack.com'));
  assert.strictEqual(slackReqs.length, 1, 'Slack通知が1回送信されること');
  const slackBodyStr = JSON.stringify(slackReqs[0].parsedPayload);
  const attachment = slackReqs[0].parsedPayload.attachments[0];

  assert(!slackBodyStr.includes('山田太郎'), 'Slack通知ペイロードに患者氏名「山田太郎」が1文字も含まれないこと');
  assert(
    !attachment.text.includes('at generateFirstReportDoc') && !attachment.text.includes('DocGenerator.js'),
    'Slack通知ペイロードにスタックトレースが含まれないこと'
  );
  recordPass(
    'タスク1',
    'generateFirstReportDoc テンプレート取得エラー時、Slack通知に患者氏名（「山田太郎」）およびスタックトレースが1文字も含まれないこと'
  );

  const fieldMap = {};
  attachment.fields.forEach((f) => {
    fieldMap[f.title] = f.value;
  });
  assert.deepStrictEqual(
    Object.keys(fieldMap).sort(),
    ['column', 'patientId', 'templateDocId'],
    'メタ情報が templateDocId, patientId, column のみであること'
  );
  assert.strictEqual(fieldMap.templateDocId, 'dummy-template-doc-id');
  assert.strictEqual(fieldMap.patientId, 'P00123');
  assert.strictEqual(fieldMap.column, '3');

  // Webhook未設定時の代替ログ検証
  state.logs.length = 0;
  state.props.SLACK_WEBHOOK_URL = '';
  assert.throws(() => {
    sandbox.generateFirstReportDoc(
      {
        visitDate: '2026-10-31',
        patientId: 'P00123',
        patientName: '山田太郎',
        facilityName: '○○中央病院',
        colNumber: 3,
      },
      []
    );
  });
  assert.strictEqual(state.logs.length, 1);
  assert(!state.logs[0].includes('山田太郎'), 'Webhook未設定時の代替ログに患者氏名が含まれないこと');
  assert(
    !state.logs[0].includes('DocGenerator.js'),
    'Webhook未設定時の代替ログにスタックトレースや本文が含まれないこと'
  );
  assert(
    state.logs[0].includes('[ERROR]') &&
      state.logs[0].includes('致命的エラー発生: 第一報テンプレート取得失敗') &&
      /length:\s*\d+/.test(state.logs[0]),
    '代替ログにはタイトル・レベル・文字数のみが出力されること'
  );
  recordPass(
    'タスク1',
    'メタ情報として templateDocId, patientId, column のみが出力され、Webhook未設定時の代替ログにはタイトル・レベル・文字数のみが出力されること'
  );

  state.failTemplateFetch = false;
  state.props.SLACK_WEBHOOK_URL = 'https://hooks.slack.com/services/T000/B000/DUMMY';
}

// ============================================================================
// 2. タスク2の自動検証（未返書リマインドのSlack・ログPHI非出力）
// ============================================================================
{
  state.activeSpreadsheet = new MockSpreadsheet();
  sandbox.setupAllSheets();

  // 当年度台帳に未返書の前方紹介ダミーデータを2件投入（14日以上経過1件、7〜13日経過1件）
  const ledgerSheetName = sandbox.getLedgerSheetName();
  const ledgerSheet = state.activeSpreadsheet.getSheetByName(ledgerSheetName);
  ledgerSheet.getRange(2, 1, 2, 18).setValues([
    [
      '101',
      '2026-10-10 09:00:00',
      '2026-10-10', // 21日経過 (🚨)
      'P00123',
      '山田太郎',
      '前方（紹介・受入）',
      '入院',
      'TEST-01',
      '○○中央病院',
      '内科',
      '佐藤一郎',
      '内科',
      '溝上太郎',
      '未作成',
      '',
      '',
      '送信完了',
      '',
    ],
    [
      '102',
      '2026-10-22 09:00:00',
      '2026-10-22', // 9日経過 (⚠️)
      'P00456',
      '鈴木花子',
      '前方（紹介・受入）',
      '外来',
      'TEST-02',
      '△△中央病院',
      '外科',
      '高橋次郎',
      '外科',
      '溝上太郎',
      '未作成',
      '',
      '',
      '不要',
      '',
    ],
  ]);

  state.logs.length = 0;
  state.httpRequests.length = 0;
  state.lwMessageHttpStatus = 200;
  state.lwMessageResponseBody = '{"status":"ok"}';

  sandbox.sendUnrepliedRemindersManual();

  // LINE WORKS送信ペイロードには詳細な一覧が含まれること
  const lwReqs = state.httpRequests.filter((r) => r.url.includes('worksapis.com'));
  assert.strictEqual(lwReqs.length, 1, 'LINE WORKSへメッセージが1回送信されること');
  const lwText = lwReqs[0].parsedPayload.content.text;
  assert(lwText.includes('山田太郎') && lwText.includes('P00123') && lwText.includes('○○中央病院'), 'LINE WORKSには詳細一覧が送信されること');

  // Slack通知には件数サマリーのみが出力され、PHIが一切含まれないこと
  const slackReqs = state.httpRequests.filter((r) => r.url.includes('hooks.slack.com'));
  assert.strictEqual(slackReqs.length, 1, 'Slackへリマインド通知が1回送信されること');
  const slackPayloadStr = JSON.stringify(slackReqs[0].parsedPayload);
  const slackAttachment = slackReqs[0].parsedPayload.attachments[0];

  assert(
    /返書未作成\s*\d+件（うち期限超過\s*\d+件）。詳細はLINE WORKSを確認/.test(slackAttachment.text),
    'Slack通知本文が「返書未作成 N件（うち期限超過 M件）。詳細はLINE WORKSを確認」形式であること'
  );
  ['山田太郎', '鈴木花子', 'P00123', 'P00456', '○○中央病院', '△△中央病院', '佐藤一郎', '高橋次郎', '溝上太郎'].forEach(
    (phiToken) => {
      assert(!slackPayloadStr.includes(phiToken), `Slack通知に「${phiToken}」が含まれないこと`);
      state.logs.forEach((logLine) => {
        assert(!logLine.includes(phiToken), `Logger.log に「${phiToken}」が含まれないこと`);
      });
    }
  );
  recordPass(
    'タスク2',
    '未返書リマインド実行時、LINE WORKSには詳細一覧が送られ、SlackおよびLogger.logには件数サマリーのみが出力されPHI（氏名・ID・施設名・医師名）が一切含まれないこと'
  );

  // LINE WORKS APIエラー（HTTP 400 / 500）時にレスポンス本文がSlackに出ないこと
  state.httpRequests.length = 0;
  state.lwMessageHttpStatus = 400;
  state.lwMessageResponseBody = JSON.stringify({
    code: 'INVALID_PARAMETER',
    description: '山田太郎の秘密レスポンス本文エラー詳細',
  });

  sandbox.executeUnrepliedReminderNotification();
  const errSlackReqs = state.httpRequests.filter(
    (r) =>
      r.url.includes('hooks.slack.com') &&
      JSON.stringify(r.parsedPayload).includes('LINE WORKS Bot送信エラー')
  );
  assert.strictEqual(errSlackReqs.length, 1, 'LINE WORKSエラー時にSlackエラー通知が送られること');
  const errSlackStr = JSON.stringify(errSlackReqs[0].parsedPayload);
  assert(
    !errSlackStr.includes('山田太郎の秘密レスポンス本文エラー詳細'),
    'Slack通知にLINE WORKSのエラーレスポンス本文が含まれないこと'
  );
  assert(
    errSlackStr.includes('400') && errSlackStr.includes('INVALID_PARAMETER'),
    'Slack通知にHTTPステータスコードとエラーコードのみが含まれること'
  );
  recordPass(
    'タスク2',
    'LINE WORKS APIエラー時、Slack通知にレスポンス本文が含まれず、HTTPステータスとエラーコードのみが通知されること'
  );

  state.lwMessageHttpStatus = 200;
  state.lwMessageResponseBody = '{"status":"ok"}';
}

// ============================================================================
// 3. タスク3の自動検証（施設名の部分一致による誤FAX防止とメモ自動消去）
// ============================================================================
{
  state.activeSpreadsheet = new MockSpreadsheet();
  sandbox.setupAllSheets();

  // 施設マスターシートにダミーデータ2件（「○○中央病院」「△△中央病院」）を登録
  const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
  masterSheet.getRange(2, 1, 2, 7).setValues([
    ['TEST-01', '○○中央病院', '東京都千代田区1-1', '03-0000-0001', '', '', ''],
    ['TEST-02', '△△中央病院', '東京都中央区2-2', '03-0000-0002', '', '', ''],
  ]);

  const masterList = sandbox.loadFacilityMasterList(state.activeSpreadsheet);

  // 3-1. resolveFacility('中央病院') の戻り値検証
  const partialRes = sandbox.resolveFacility('中央病院', masterList);
  assert.strictEqual(partialRes.isMatched, false, '部分一致時は isMatched: false であること');
  assert.strictEqual(partialRes.matchType, 'partial', '部分一致時は matchType: "partial" であること');
  assert.strictEqual(partialRes.lookupKey, '', '部分一致時は lookupKey が空文字であること');
  assert.strictEqual(partialRes.faxNumber, '', '部分一致時は faxNumber が空文字であること');
  assert.strictEqual(partialRes.officialName, '中央病院', '部分一致時は officialName が入力値のままであること');
  assert.strictEqual(partialRes.candidates.length, 2, 'candidates に2件格納されていること');
  assert.deepStrictEqual(
    Array.from(partialRes.candidates.map((c) => c.officialName)),
    ['○○中央病院', '△△中央病院']
  );
  recordPass(
    'タスク3-1',
    'resolveFacility("中央病院") が isMatched: false, matchType: "partial", lookupKey: "", faxNumber: "" を返し、candidates に「○○中央病院」「△△中央病院」の2件が入ること'
  );

  // 3-2. expandJsonAndMatchLedger / executeBatchProcess / reRunFiveLockMatchingForAllColumns の3か所検証
  const inputSheet = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
  const expectedPartialNote =
    '施設名が部分一致のみ: 候補 ○○中央病院／△△中央病院。マスター別名に登録するか正式名称を入力してください';

  // (a) expandJsonAndMatchLedger
  sandbox.expandJsonAndMatchLedger(
    JSON.stringify([
      {
        受診日: '2026-10-31',
        患者ID: 'P00999',
        患者氏名: '山田太郎',
        連携フェーズ: '前方（紹介・受入）',
        受入形態: '外来',
        連携先施設名: '中央病院',
        連携先医師名: '佐藤一郎',
        当院担当診療科: '内科',
        担当医師: '溝上太郎',
      },
    ]),
    state.activeSpreadsheet
  );

  const facilityCellC10 = inputSheet.getRange(10, 3); // C10 (10行目・C列)
  assert.strictEqual(
    facilityCellC10.getValue(),
    '中央病院',
    'expandJsonAndMatchLedger で10行目が勝手に上書きされないこと'
  );
  assert.strictEqual(
    facilityCellC10.getNote(),
    expectedPartialNote,
    'expandJsonAndMatchLedger で10行目に部分一致警告メモが付与されること'
  );

  // (b) reRunFiveLockMatchingForAllColumns
  facilityCellC10.clearNote();
  sandbox.reRunFiveLockMatchingForAllColumns();
  assert.strictEqual(
    facilityCellC10.getValue(),
    '中央病院',
    'reRunFiveLockMatchingForAllColumns で10行目が勝手に上書きされないこと'
  );
  assert.strictEqual(
    facilityCellC10.getNote(),
    expectedPartialNote,
    'reRunFiveLockMatchingForAllColumns で10行目に部分一致警告メモが付与されること'
  );

  // (c) executeBatchProcess
  facilityCellC10.clearNote();
  sandbox.executeBatchProcess();
  assert.strictEqual(
    facilityCellC10.getValue(),
    '中央病院',
    'executeBatchProcess で10行目が勝手に上書きされないこと'
  );
  assert.strictEqual(
    facilityCellC10.getNote(),
    expectedPartialNote,
    'executeBatchProcess で10行目に部分一致警告メモが付与されること'
  );
  recordPass(
    'タスク3-2',
    'expandJsonAndMatchLedger, executeBatchProcess, reRunFiveLockMatchingForAllColumns の3か所で10行目が上書きされず警告メモが付くこと'
  );

  // 3-3. スタッフが10行目を「○○中央病院」に修正して再実行した際、警告メモが自動消去（clearNote）されること
  facilityCellC10.setValue('○○中央病院');
  assert.strictEqual(facilityCellC10.getNote(), expectedPartialNote, '修正前は警告メモが残っていること');

  sandbox.reRunFiveLockMatchingForAllColumns();
  assert.strictEqual(
    facilityCellC10.getNote(),
    '',
    'reRunFiveLockMatchingForAllColumns 再実行後、exact一致により10行目の警告メモが自動消去(clearNote)されること'
  );

  // executeBatchProcess でも clearNote されることを確認
  facilityCellC10.setNote(expectedPartialNote);
  inputSheet.getRange(4, 3).setValue('⏳ 未連携'); // 再POST対象に戻す
  sandbox.executeBatchProcess();
  assert.strictEqual(
    facilityCellC10.getNote(),
    '',
    'executeBatchProcess 再実行後、exact一致により10行目の警告メモが自動消去(clearNote)されること'
  );
  recordPass(
    'タスク3-3',
    '入力値を「○○中央病院」に修正して再実行すると matchType が "exact" になり、10行目の警告メモが自動で消去（clearNote）されること'
  );

  // 3-4. generateFirstReportDoc での {{連携先FAX番号}} プレースホルダー検証
  state.docReplacements.length = 0;
  sandbox.generateFirstReportDoc(
    {
      visitDate: '2026-10-31',
      patientId: 'P00999',
      patientName: '山田太郎',
      facilityName: '中央病院', // partial
    },
    masterList
  );
  const partialFaxRep = state.docReplacements.find((r) => r.pat.includes('連携先FAX番号'));
  assert.strictEqual(
    partialFaxRep.val,
    '（要確認: 施設マスター未一致）',
    'matchType === "partial" のとき {{連携先FAX番号}} が「（要確認: 施設マスター未一致）」になること'
  );

  state.docReplacements.length = 0;
  sandbox.generateFirstReportDoc(
    {
      visitDate: '2026-10-31',
      patientId: 'P00999',
      patientName: '山田太郎',
      facilityName: '未登録クリニック', // none
    },
    masterList
  );
  const noneFaxRep = state.docReplacements.find((r) => r.pat.includes('連携先FAX番号'));
  assert.strictEqual(
    noneFaxRep.val,
    '（要確認: 施設マスター未一致）',
    'matchType === "none" のとき {{連携先FAX番号}} が「（要確認: 施設マスター未一致）」になること'
  );

  state.docReplacements.length = 0;
  sandbox.generateFirstReportDoc(
    {
      visitDate: '2026-10-31',
      patientId: 'P00999',
      patientName: '山田太郎',
      facilityName: '○○中央病院', // exact
    },
    masterList
  );
  const exactFaxRep = state.docReplacements.find((r) => r.pat.includes('連携先FAX番号'));
  assert.strictEqual(
    exactFaxRep.val,
    '03-0000-0001',
    'matchType === "exact" のときはマスターのFAX番号（03-0000-0001）が設定されること'
  );
  recordPass(
    'タスク3-4',
    'matchType が "partial" または "none" の状態で generateFirstReportDoc を実行した際、{{連携先FAX番号}} が「（要確認: 施設マスター未一致）」に置換され他施設のFAX番号が混入しないこと'
  );

  // 3-5. isLock2FacilityMatched で部分一致が一致と判定されないこと
  const lock2Partial = sandbox.isLock2FacilityMatched(
    { lookupKey: '', officialName: '中央病院' },
    'TEST-01',
    '○○中央病院',
    masterList
  );
  assert.strictEqual(lock2Partial, false, 'isLock2FacilityMatched で部分一致が false になること');

  const lock2Core = sandbox.isLock2FacilityMatched(
    { lookupKey: '', officialName: '医療法人 ○○中央病院' },
    'TEST-01',
    '○○中央病院',
    masterList
  );
  assert.strictEqual(lock2Core, true, 'isLock2FacilityMatched でコア名称の完全一致が true になること');
  recordPass(
    'タスク3-5',
    'isLock2FacilityMatched において単なる部分一致（includes）が一致（true）と判定されないこと'
  );
}

// ============================================================================
// 4. 返書ステータス拡張・ロック4・リマインドカットオフ・kintone送信・Slack High回帰検証
// ============================================================================
{
  // 4-1. ロック4 (isLock4UnrepliedForward) の論理修正検証
  const santeConfig = vm.runInContext('SANTE_CONFIG', sandbox);
  const forwardPhase = santeConfig.PHASES.FORWARD;
  assert.strictEqual(
    sandbox.isLock4UnrepliedForward(forwardPhase, '返書不要（医師判断）', ''),
    false,
    '返書日空 + ステータス「返書不要（医師判断）」→ 未返書でない(false)'
  );
  assert.strictEqual(
    sandbox.isLock4UnrepliedForward(forwardPhase, '作成・送付完了', ''),
    false,
    '返書日空 + ステータス「作成・送付完了」→ 未返書でない(false)'
  );
  assert.strictEqual(
    sandbox.isLock4UnrepliedForward(forwardPhase, '対象外', ''),
    false,
    '返書日空 + ステータス「対象外」→ 未返書でない(false)'
  );
  assert.strictEqual(
    sandbox.isLock4UnrepliedForward(forwardPhase, '未作成', ''),
    true,
    '返書日空 + ステータス「未作成」→ 未返書である(true)'
  );
  assert.strictEqual(
    sandbox.isLock4UnrepliedForward(forwardPhase, '', ''),
    true,
    '返書日空 + 空ステータス → 未返書である(true)'
  );
  assert.strictEqual(
    sandbox.isLock4UnrepliedForward(forwardPhase, '未作成', '2026-10-30'),
    false,
    '返書日あり + ステータス「未作成」→ 未返書でない(false)'
  );
  recordPass(
    '改修① ロック4',
    'isLock4UnrepliedForward で返書日空でも「返書不要（医師判断）」「作成・送付完了」「対象外」は false、「未作成」または空のみ true となること'
  );

  // 4-2. リマインド抽出 (extractUnrepliedReferrals) の共通化とカットオフ除外検証
  state.activeSpreadsheet = new MockSpreadsheet();
  sandbox.setupAllSheets();
  const ledgerSheetName = sandbox.getLedgerSheetName();
  const ledgerSheet = state.activeSpreadsheet.getSheetByName(ledgerSheetName);
  ledgerSheet.getRange(2, 1, 4, 18).setValues([
    [
      '201',
      '2026-10-01 09:00:00',
      '2026-10-01', // カットオフ(2026-10-15)より前
      'P00001',
      '山田太郎',
      '前方（紹介・受入）',
      '外来',
      'TEST-01',
      '○○中央病院',
      '内科',
      '佐藤一郎',
      '内科',
      '溝上太郎',
      '未作成',
      '',
      '',
      '不要',
      '',
    ],
    [
      '202',
      '2026-10-20 09:00:00',
      '2026-10-20', // カットオフ以降だが「返書不要（医師判断）」
      'P00002',
      '鈴木花子',
      '前方（紹介・受入）',
      '外来',
      'TEST-01',
      '○○中央病院',
      '内科',
      '佐藤一郎',
      '内科',
      '溝上太郎',
      '返書不要（医師判断）',
      '',
      '',
      '不要',
      '',
    ],
    [
      '203',
      '2026-10-21 09:00:00',
      '2026-10-21', // カットオフ以降だが返書日空の「作成・送付完了」
      'P00003',
      '佐藤健太',
      '前方（紹介・受入）',
      '外来',
      'TEST-01',
      '○○中央病院',
      '内科',
      '佐藤一郎',
      '内科',
      '溝上太郎',
      '作成・送付完了',
      '',
      '',
      '不要',
      '',
    ],
    [
      '204',
      '2026-10-22 09:00:00',
      '2026-10-22', // カットオフ以降 かつ「未作成」→ 抽出対象
      'P00004',
      '高橋美咲',
      '前方（紹介・受入）',
      '外来',
      'TEST-01',
      '○○中央病院',
      '内科',
      '佐藤一郎',
      '内科',
      '溝上太郎',
      '未作成',
      '',
      '',
      '不要',
      '',
    ],
  ]);

  // 全期間（デフォルト REPLY_TRACKING_START_DATE = ''）: 201と204の2件のみ抽出され、202(返書不要)と203(作成・送付完了)は除外
  const fullPeriodReport = sandbox.extractUnrepliedReferrals(
    new Date('2026-10-31T09:00:00+09:00'),
    state.activeSpreadsheet
  );
  assert.strictEqual(
    fullPeriodReport.totalCount,
    2,
    '全期間抽出で「返書不要（医師判断）」と「作成・送付完了（返書日空）」が除外され2件になること'
  );

  // カットオフ指定 ('2026-10-15'): 201(2026-10-01受診)も除外され、204の1件のみになること
  const cutoffReport = sandbox.extractUnrepliedReferrals(
    new Date('2026-10-31T09:00:00+09:00'),
    state.activeSpreadsheet,
    '2026-10-15'
  );
  assert.strictEqual(
    cutoffReport.totalCount,
    1,
    'カットオフ開始日(2026-10-15)指定時、それより前の受診日(2026-10-01)が除外され1件になること'
  );
  assert.strictEqual(cutoffReport.groupedByDoctor[0].items[0].kintoneRecordId, '204');
  recordPass(
    '改修② リマインド抽出・カットオフ',
    'extractUnrepliedReferrals で「返書不要（医師判断）」およびカットオフ日前のレコードが確実に除外されること'
  );

  // 4-3. kintone POST ペイロード整理（ルックアップ時の施設名除外 ＆ 紹介先診療科7択正規化）
  const payloadWithLookup = sandbox.buildKintonePostRecordPayload({
    visitDate: '2026-10-31',
    patientId: 'P00100',
    patientName: '山田太郎',
    phase: '前方（紹介・受入）',
    visitType: '外来',
    lookupKey: 'TEST-01',
    facilityName: '○○中央病院',
    facilityDept: '整形外科',
    referralDept: '整形外科',
    facilityDoctor: '佐藤一郎',
    ourDept: '整形外科',
    ourDoctor: '溝上太郎',
    replyStatus: '未作成',
  });
  assert.strictEqual(payloadWithLookup['更新用キー'].value, 'TEST-01');
  assert.strictEqual(
    payloadWithLookup['連携先施設名'],
    undefined,
    'lookupKey があるときは連携先施設名をペイロードに含めないこと'
  );
  assert.strictEqual(
    payloadWithLookup['紹介先診療科'].value,
    '整形外科',
    '7択に合致する独立項目 referralDept は紹介先診療科フィールドにセットされること'
  );

  const payloadWithoutLookup = sandbox.buildKintonePostRecordPayload({
    visitDate: '2026-10-31',
    patientId: 'P00101',
    patientName: '山田太郎',
    phase: '前方（紹介・受入）',
    visitType: '外来',
    lookupKey: '',
    facilityName: '未登録クリニック',
    facilityDept: '皮膚科', // 7択外
    referralDept: '皮膚科', // 7択外
    facilityDoctor: '佐藤一郎',
    ourDept: '内科',
    ourDoctor: '溝上太郎',
    replyStatus: '未作成',
  });
  assert.strictEqual(
    payloadWithoutLookup['更新用キー'],
    undefined,
    'lookupKey が空のときは更新用キーを含めないこと'
  );
  assert.strictEqual(
    payloadWithoutLookup['連携先施設名'].value,
    '未登録クリニック',
    'lookupKey が空のときは自由入力として連携先施設名をセットすること'
  );
  assert.strictEqual(
    payloadWithoutLookup['連携先診療科'].value,
    '皮膚科',
    '自由テキストの連携先診療科は常にセットされること'
  );
  assert.strictEqual(
    payloadWithoutLookup['紹介先診療科'],
    undefined,
    '5択外の診療科（皮膚科）は紹介先診療科にセットせず GAIA_FO01 を起こさないこと'
  );
  recordPass(
    '改修③ kintone POST整理',
    'lookupKeyあり時の施設名除外、lookupKey空時の施設名送信、および紹介先診療科5択の安全な正規化セットが機能すること'
  );

  // 4-4. 台帳N列のステータス定数・入力規則・条件付き書式検証
  assert.strictEqual(
    santeConfig.REPLY_STATUS.NOT_REQUIRED,
    '返書不要（医師判断）',
    'SANTE_CONFIG.REPLY_STATUS.NOT_REQUIRED が定義されていること'
  );
  const rules = ledgerSheet.getConditionalFormatRules();
  const bgByText = {};
  rules.forEach((r) => {
    bgByText[r.textVal] = r.bgVal;
  });
  assert.strictEqual(bgByText['未作成'], '#F4CCCC');
  assert.strictEqual(bgByText['作成・送付完了'], '#D9EAD3');
  assert.strictEqual(bgByText['返書不要（医師判断）'], '#E6E6E6');
  assert(
    ledgerSheet._lastDataValidation &&
      Array.from(ledgerSheet._lastDataValidation.listValues).includes('返書不要（医師判断）'),
    '台帳N列の入力規則プルダウンに「返書不要（医師判断）」が含まれること'
  );
  recordPass(
    '改修④ ステータス定数と台帳UI',
    'REPLY_STATUS.NOT_REQUIRED 定数、台帳N列プルダウン入力規則、および条件付き書式（#E6E6E6）が設定されること'
  );

  // 4-5. Slack High-1 & High-2: kintone APIエラー時および executeBatchProcess catch 時に本文・PHI・スタックがSlackに出ないこと
  state.httpRequests.length = 0;
  state.logs.length = 0;
  state.kintoneHttpStatus = 400;
  state.kintoneResponseBody = JSON.stringify({
    id: 'ERR-999',
    code: 'GAIA_SV01',
    message: '山田太郎のレコード登録でエラー詳細メッセージ本文が返却されました',
    errors: {
      'records[0].患者氏名.value': {
        messages: ['山田太郎の氏名フィールドエラー詳細'],
      },
    },
  });

  // 入力シートに未連携データを1列用意して executeBatchProcess を実行（kintone POST失敗 → catch）
  const inputSheet = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
  sandbox.expandJsonAndMatchLedger(
    JSON.stringify([
      {
        受診日: '2026-10-31',
        患者ID: 'P00777',
        患者氏名: '山田太郎',
        連携フェーズ: '前方（紹介・受入）',
        受入形態: '外来',
        連携先施設名: '○○中央病院',
        連携先医師名: '佐藤一郎',
        当院担当診療科: '内科',
        担当医師: '溝上太郎',
      },
    ]),
    state.activeSpreadsheet
  );

  let caughtBatchErr = null;
  try {
    sandbox.executeBatchProcess();
  } catch (err) {
    caughtBatchErr = err;
  }

  assert(caughtBatchErr !== null, 'kintoneエラー時に例外がスローされること');
  assert(
    !caughtBatchErr.message.includes('山田太郎'),
    'throw された Error.message にレスポンス本文や患者氏名が含まれないこと'
  );
  assert(
    caughtBatchErr.message.includes('HTTP 400') && caughtBatchErr.message.includes('GAIA_SV01'),
    'throw された Error.message にHTTPステータスとエラーコードが含まれること'
  );

  const kintoneErrSlackReqs = state.httpRequests.filter((r) => r.url.includes('hooks.slack.com'));
  assert(kintoneErrSlackReqs.length >= 2, 'KintoneClient と executeBatchProcess catch のSlack通知が送信されること');
  kintoneErrSlackReqs.forEach((req) => {
    const bodyStr = JSON.stringify(req.parsedPayload);
    assert(!bodyStr.includes('山田太郎'), 'Slack通知ペイロードに患者氏名「山田太郎」やレスポンス本文が含まれないこと');
    assert(!bodyStr.includes('ERR-999'), 'Slack通知ペイロードに生レスポンスJSONが含まれないこと');
    assert(!bodyStr.includes('at sendKintoneRequestWithAutoRecovery'), 'Slack通知ペイロードにスタックトレースが含まれないこと');
  });

  state.kintoneHttpStatus = 200;
  state.kintoneResponseBody = null;
  recordPass(
    'Slack High-1 / High-2',
    'kintone APIエラー時および executeBatchProcess 異常終了時、Slack通知と例外メッセージにレスポンス本文・患者氏名・スタックトレースが一切含まれないこと'
  );
}

// ============================================================================
// 5. 当院担当医11名化・返書不要初期自動判定・自動クリア・過去データ移行検証
// ============================================================================
{
  const santeConfig = vm.runInContext('SANTE_CONFIG', sandbox);

  // 5-1. タスク1: normalizeOurDeptAndDoctor (現役13名通過、退職医2名・選択肢外の備考退避)
  const expected13Doctors = [
    '溝上泰一朗',
    '上床武史',
    '尤郁偉',
    '田中淳',
    '奈田慎一',
    '村山賢一郎',
    '大江健介',
    '吉原智仁',
    '劉軒',
    '泉政寛',
    '佐々木威治',
    '渡部暁夫',
    '矢野勝巳',
  ];
  assert.deepStrictEqual(
    Array.from(santeConfig.KINTONE.OUR_DOCTOR_OPTIONS),
    expected13Doctors,
    'OUR_DOCTOR_OPTIONS が現役13名（常勤7名＋非常勤6名）と完全一致し、退職医2名（野田明生・佐藤恭一）を含まないこと'
  );

  expected13Doctors.forEach((docName) => {
    const res = sandbox.normalizeOurDeptAndDoctor('', docName, '', '');
    assert.strictEqual(res.doctor, docName, `現役医師 ${docName} がそのまま doctor に残ること`);
    assert(
      santeConfig.KINTONE.OUR_DEPT_OPTIONS.includes(res.dept),
      `現役医師 ${docName} から有効な診療科 (${res.dept}) が補完されること`
    );
    assert.strictEqual(res.extraNote, '', `現役医師 ${docName} の extraNote が空であること`);
  });

  // 退職医1: 野田明生 → 診療科「整形外科」、医師空、extraNote に「旧/他担当医:野田明生」
  const nodaRes = sandbox.normalizeOurDeptAndDoctor('', '野田明生', '', '');
  assert.strictEqual(nodaRes.dept, '整形外科');
  assert.strictEqual(nodaRes.doctor, '');
  assert.strictEqual(nodaRes.extraNote, '旧/他担当医:野田明生');

  // 退職医2: 佐藤恭一 → 循環器記載あり・なしにかかわらず「内科」、医師空、extraNote に「旧/他担当医:佐藤恭一」
  const satoGeneralRes = sandbox.normalizeOurDeptAndDoctor('内科', '佐藤恭一', '', '');
  assert.strictEqual(satoGeneralRes.dept, '内科');
  assert.strictEqual(satoGeneralRes.doctor, '');
  assert.strictEqual(satoGeneralRes.extraNote, '旧/他担当医:佐藤恭一');

  const satoCardioRes = sandbox.normalizeOurDeptAndDoctor('循環器内科', '佐藤恭一', '', '');
  assert.strictEqual(satoCardioRes.dept, '内科');
  assert.strictEqual(satoCardioRes.doctor, '');
  assert.strictEqual(satoCardioRes.extraNote, '旧/他担当医:佐藤恭一');

  // buildKintonePostRecordPayload で退職医がドロップダウンに送られず備考へ退避されること
  const retiredPayload = sandbox.buildKintonePostRecordPayload({
    visitDate: '2026-10-31',
    patientId: '12345',
    patientName: '山田太郎',
    phase: '前方（紹介・受入）',
    visitType: '外来',
    lookupKey: 'TEST-01',
    facilityName: '○○中央病院',
    facilityDept: '整形外科',
    facilityDoctor: '佐藤一郎',
    ourDept: '',
    ourDoctor: '野田明生',
    replyStatus: '未作成',
    remarks: '紹介状持参',
  });
  assert.strictEqual(retiredPayload['当院担当診療科'].value, '整形外科');
  assert.strictEqual(
    retiredPayload['担当医師'],
    undefined,
    '退職医の場合、担当医師フィールドがペイロードから省略されること'
  );
  assert(
    retiredPayload['備考・連絡事項'].value.includes('紹介状持参') &&
      retiredPayload['備考・連絡事項'].value.includes('旧/他担当医:野田明生'),
    '既存の備考を消さずに末尾へ旧/他担当医が追記されること'
  );
  recordPass(
    'タスク1 医師11名化・備考退避',
    'normalizeOurDeptAndDoctor で現役11名が通過し、野田明生・佐藤恭一等の退職医は診療科のみ補完して医師フィールド省略＋備考退避されること'
  );

  // 5-1b. 当院担当診療科の現行5択統一（「脳神経内科外科」「内科」統一）＆ 担当医略称正規化補強
  assert.deepStrictEqual(
    Array.from(santeConfig.KINTONE.OUR_DEPT_OPTIONS),
    [
      '脳神経内科外科',
      '内科',
      '血管外科',
      '整形外科',
      'リハビリテーション科',
    ],
    'OUR_DEPT_OPTIONS が「脳神経内科外科」「内科」統一後の現行5択と完全一致すること'
  );
  assert.deepStrictEqual(
    Array.from(santeConfig.KINTONE.REFERRAL_DEPT_OPTIONS),
    [
      '脳神経内科外科',
      '整形外科',
      '内科',
      '血管外科',
      'リハビリテーション科',
      '放射線科・検査',
      '指定なし（担当医・救急等）',
    ],
    '紹介先診療科7択（REFERRAL_DEPT_OPTIONS）が定義通りであること'
  );

  // 脳神経系5名すべてが「脳神経内科外科」に正規化されること
  ['溝上泰一朗', '尤郁偉', '劉軒', '上床武史', '田中淳'].forEach((neuroDoc) => {
    const fromEmpty = sandbox.normalizeOurDeptAndDoctor('', neuroDoc, '', '');
    assert.strictEqual(fromEmpty.dept, '脳神経内科外科', `${neuroDoc}（科空欄）が「脳神経内科外科」になること`);
    assert.strictEqual(fromEmpty.doctor, neuroDoc);
    assert.strictEqual(fromEmpty.extraNote, '');

    ['脳神経外科', '脳神経内科', '脳血管内科'].forEach((oldDept) => {
      const fromOld = sandbox.normalizeOurDeptAndDoctor(oldDept, neuroDoc, '', '');
      assert.strictEqual(
        fromOld.dept,
        '脳神経内科外科',
        `${neuroDoc}（旧科:${oldDept}）が「脳神経内科外科」に統一されること`
      );
      assert.strictEqual(fromOld.doctor, neuroDoc);
      assert.strictEqual(fromOld.extraNote, '');
    });
  });

  // 大江健介（循環器記載あり・なし）・村山賢一郎（消化器・胃カメラ記載あり・なし）がいずれも「内科」に統一されること
  [
    { rawDept: '', rawDoc: '大江健介', remarks: '' },
    { rawDept: '循環器内科', rawDoc: '大江健介', remarks: '' },
    { rawDept: '内科（一般）', rawDoc: '大江健介', remarks: '' },
    { rawDept: '', rawDoc: '村山賢一郎', remarks: '' },
    { rawDept: '消化器内科', rawDoc: '村山賢一郎', remarks: '' },
    { rawDept: '外科', rawDoc: '村山賢一郎', remarks: '胃カメラ希望' },
  ].forEach(({ rawDept, rawDoc, remarks }) => {
    const res = sandbox.normalizeOurDeptAndDoctor(rawDept, rawDoc, '', remarks);
    assert.strictEqual(res.dept, '内科', `${rawDoc}（科:${rawDept || '空'} / 備考:${remarks || '空'}）が「内科」になること`);
    assert.strictEqual(res.doctor, rawDoc);
    assert.strictEqual(res.extraNote, '');
  });

  // 現役11名の姓のみ・略称表記（および既存誤字補正）が正式氏名と診療科へ正規化されること
  const aliasCases = [
    { rawDept: '', rawDoc: '村山', remarks: '', expectedDoc: '村山賢一郎', expectedDept: '内科' },
    { rawDept: '消化器内科', rawDoc: '村山', remarks: '胃カメラ', expectedDoc: '村山賢一郎', expectedDept: '内科' },
    { rawDept: '', rawDoc: '上床Dr', remarks: '', expectedDoc: '上床武史', expectedDept: '脳神経内科外科' },
    { rawDept: '', rawDoc: '田中Dr', remarks: '', expectedDoc: '田中淳', expectedDept: '脳神経内科外科' },
    { rawDept: '', rawDoc: '田中Dr.', remarks: '', expectedDoc: '田中淳', expectedDept: '脳神経内科外科' },
    { rawDept: '', rawDoc: '田中準', remarks: '', expectedDoc: '田中淳', expectedDept: '脳神経内科外科' },
    { rawDept: '', rawDoc: '溝上先生', remarks: '', expectedDoc: '溝上泰一朗', expectedDept: '脳神経内科外科' },
    { rawDept: '', rawDoc: '尤医師', remarks: '', expectedDoc: '尤郁偉', expectedDept: '脳神経内科外科' },
    { rawDept: '', rawDoc: '劉 Ｄｒ', remarks: '', expectedDoc: '劉軒', expectedDept: '脳神経内科外科' },
    { rawDept: '', rawDoc: '奈田', remarks: '', expectedDoc: '奈田慎一', expectedDept: '血管外科' },
    { rawDept: '', rawDoc: '吉原Dr', remarks: '', expectedDoc: '吉原智仁', expectedDept: '整形外科' },
    { rawDept: '', rawDoc: '泉', remarks: '', expectedDoc: '泉政寛', expectedDept: '整形外科' },
    { rawDept: '', rawDoc: '佐々木', remarks: '', expectedDoc: '佐々木威治', expectedDept: '整形外科' },
    { rawDept: '', rawDoc: '佐々木威浩', remarks: '', expectedDoc: '佐々木威治', expectedDept: '整形外科' },
    { rawDept: '', rawDoc: '大江', remarks: '', expectedDoc: '大江健介', expectedDept: '内科' },
    { rawDept: '循環器内科', rawDoc: '大江Dr', remarks: '', expectedDoc: '大江健介', expectedDept: '内科' },
    { rawDept: '', rawDoc: '大江陽介', remarks: '', expectedDoc: '大江健介', expectedDept: '内科' },
    { rawDept: '', rawDoc: '大江健一', remarks: '', expectedDoc: '大江健介', expectedDept: '内科' },
  ];
  aliasCases.forEach(({ rawDept, rawDoc, remarks, expectedDoc, expectedDept }) => {
    const res = sandbox.normalizeOurDeptAndDoctor(rawDept, rawDoc, '', remarks);
    assert.strictEqual(res.doctor, expectedDoc, `略称「${rawDoc}」が「${expectedDoc}」へ正規化されること`);
    assert.strictEqual(res.dept, expectedDept, `略称「${rawDoc}」の診療科が「${expectedDept}」になること`);
    assert.strictEqual(res.extraNote, '', `略称「${rawDoc}」で extraNote が空であること`);
  });

  // 同姓の架空別人名（例: 溝上太郎）は誤って現役医師へ補正されず備考退避されること
  const otherMizogami = sandbox.normalizeOurDeptAndDoctor('内科', '溝上太郎', '', '');
  assert.strictEqual(otherMizogami.doctor, '');
  assert.strictEqual(otherMizogami.dept, '内科');
  assert.strictEqual(otherMizogami.extraNote, '旧/他担当医:溝上太郎');

  // 医師名空欄で旧脳神経3科・略称が「脳神経内科外科」へ、旧内科3科・循環器・消化器・外科が「内科」へ統一され、「血管外科」「血外」は「血管外科」のまま維持されること
  ['脳神経内科外科', '脳神経外科', '脳神経内科', '脳血管内科', '脳外', '脳内', '血管内科'].forEach(
    (rawNeuroDept) => {
      const res = sandbox.normalizeOurDeptAndDoctor(rawNeuroDept, '', '', '');
      assert.strictEqual(
        res.dept,
        '脳神経内科外科',
        `医師空欄の「${rawNeuroDept}」が「脳神経内科外科」に正規化されること`
      );
      assert.strictEqual(res.doctor, '');
      assert.strictEqual(res.extraNote, '');
    }
  );
  ['内科', '内科（一般）', '循環器内科', '消化器内科', '循環器', '消化器', '外科'].forEach(
    (rawInternalDept) => {
      const res = sandbox.normalizeOurDeptAndDoctor(rawInternalDept, '', '', '胃カメラ');
      assert.strictEqual(
        res.dept,
        '内科',
        `医師空欄の「${rawInternalDept}」が「内科」に統一されること`
      );
      assert.strictEqual(res.doctor, '');
      assert.strictEqual(res.extraNote, '');
    }
  );
  ['血管外科', '血外'].forEach((vascDept) => {
    const res = sandbox.normalizeOurDeptAndDoctor(vascDept, '', '', '');
    assert.strictEqual(
      res.dept,
      '血管外科',
      `医師空欄の「${vascDept}」が脳神経内科外科や内科に誤吸収されず「血管外科」のまま維持されること`
    );
    assert.strictEqual(res.doctor, '');
    assert.strictEqual(res.extraNote, '');
  });
  assert.strictEqual(sandbox.normalizeOurDeptAndDoctor('整形外科', '', '', '').dept, '整形外科');
  assert.strictEqual(
    sandbox.normalizeOurDeptAndDoctor('リハビリテーション科', '', '', '').dept,
    'リハビリテーション科'
  );

  // buildKintonePostRecordPayload / transformPastSheetRow でも略称・旧科名が現行5択へ統一正規化されること
  const aliasPayload = sandbox.buildKintonePostRecordPayload({
    visitDate: '2026-10-31',
    patientId: '12345',
    patientName: '山田太郎',
    phase: '前方（紹介・受入）',
    visitType: '外来',
    lookupKey: 'TEST-01',
    facilityName: '○○中央病院',
    facilityDept: '脳神経外科',
    referralDept: '脳神経外科',
    facilityDoctor: '佐藤一郎',
    ourDept: '脳血管内科',
    ourDoctor: '上床Dr',
    replyStatus: '未作成',
    remarks: '',
  });
  assert.strictEqual(aliasPayload['当院担当診療科'].value, '脳神経内科外科');
  assert.strictEqual(aliasPayload['担当医師'].value, '上床武史');
  assert.strictEqual(aliasPayload['連携先診療科'].value, '脳神経外科');
  assert.strictEqual(aliasPayload['紹介先診療科'].value, '脳神経内科外科');

  const pastNeuroRow = sandbox.transformPastSheetRow(
    [
      '2026-04-20',
      '12345',
      '山田太郎',
      '○○中央病院',
      '脳神経内科',
      '佐藤一郎',
      '外来',
      '脳神経内科',
      '田中Dr',
      '',
      '未',
      '',
      '',
      '',
    ],
    [{ lookupKey: 'TEST-01', officialName: '○○中央病院', address: '', faxNumber: '', aliases: [], normalizedCandidates: ['○○中央病院'], coreCandidates: ['○○中央病院'] }]
  );
  assert.strictEqual(pastNeuroRow.rowArray[11], '脳神経内科外科');
  assert.strictEqual(pastNeuroRow.rowArray[12], '田中淳');

  recordPass(
    '当院担当診療科5択統一・担当医略称正規化',
    'OUR_DEPT_OPTIONSが現行5択になり、脳神経系5名・旧脳神経3科が「脳神経内科外科」、内科系（大江・村山・佐藤恭一および旧内科3科）が「内科」へ統一され、現役11名の略称補正・血管外科維持・退職医退避が正常動作すること'
  );

  // 5-2. タスク2: 前方紹介時の「返書不要（医師判断）」初期自動判定
  assert.strictEqual(
    sandbox.decideInitialReplyStatus('前方（紹介・受入）', 'ご本人希望により返書不要'),
    '返書不要（医師判断）'
  );
  assert.strictEqual(
    sandbox.decideInitialReplyStatus('前方（紹介・受入）', '返書は書かない方針'),
    '返書不要（医師判断）'
  );
  assert.strictEqual(
    sandbox.decideInitialReplyStatus('前方（紹介・受入）', '特記事項なし'),
    '未作成'
  );
  assert.strictEqual(
    sandbox.decideInitialReplyStatus('後方（逆紹介・送出）', '返書不要'),
    '対象外'
  );
  recordPass(
    'タスク2 返書不要初期自動判定',
    'decideInitialReplyStatus で前方＋備考「返書不要」「書かない」等が NOT_REQUIRED、通常前方が UNCREATED、後方が NOT_APPLICABLE になること'
  );

  // 5-3. タスク3: 一括実行完了後の入力シート自動クリア
  state.activeSpreadsheet = new MockSpreadsheet();
  sandbox.setupAllSheets();
  const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
  masterSheet.getRange(2, 1, 2, 7).setValues([
    ['TEST-01', '○○中央病院', '東京都千代田区1-1', '03-0000-0001', '', '', ''],
    ['TEST-02', '△△中央病院', '東京都中央区2-2', '03-0000-0002', '', '', ''],
  ]);

  const inputSheet = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
  inputSheet.getRange('C2').setValue('[{"dummy":"json"}]');
  sandbox.expandJsonAndMatchLedger(
    JSON.stringify([
      {
        受診日: '2026-10-31',
        患者ID: '12345',
        患者氏名: '山田太郎',
        連携フェーズ: '前方（紹介・受入）',
        受入形態: '外来',
        連携先施設名: '○○中央病院', // 完全一致 → 同期後自動クリア対象
        連携先医師名: '佐藤一郎',
        当院担当診療科: '脳神経外科',
        担当医師: '溝上泰一朗',
        備考: '返書不要との記載あり',
      },
      {
        受診日: '2026-10-31',
        患者ID: '67890',
        患者氏名: '鈴木花子',
        連携フェーズ: '前方（紹介・受入）',
        受入形態: '外来',
        連携先施設名: '中央病院', // 部分一致保留 → 入力シートに残す
        連携先医師名: '高橋次郎',
        当院担当診療科: '整形外科',
        担当医師: '吉原智仁',
        備考: '',
      },
    ]),
    state.activeSpreadsheet
  );

  const batchRes = sandbox.executeBatchProcess();
  assert.strictEqual(batchRes.kintonePosted, 2, '2件ともkintone POSTされること');
  assert.strictEqual(batchRes.autoClearedCount, 1, '完全一致で同期完了したC列(col 3)の1列のみ自動クリアされること');
  assert.strictEqual(inputSheet.getRange('C2').getValue(), '', 'C2:C3 貼付セルがクリアされること');
  // 完了したC列がクリアされた後、D列にあった部分一致保留（鈴木花子・中央病院）がC列(col 3)へ左詰めされ、D列(col 4)が空になること
  assert.strictEqual(
    inputSheet.getRange(7, 3).getValue(),
    '鈴木花子',
    '部分一致保留だったD列の患者がC列(col 3)へ左詰めされること'
  );
  assert.strictEqual(
    inputSheet.getRange(10, 3).getValue(),
    '中央病院',
    '部分一致保留の施設名がC列(col 3)に保持されること'
  );
  assert.strictEqual(inputSheet.getRange(4, 4).getValue(), '', '左詰め後に空いたD列(col 4)の4行目ステータスがクリアされること');
  assert.strictEqual(inputSheet.getRange(7, 4).getValue(), '', '左詰め後に空いたD列(col 4)の患者氏名がクリアされること');
  assert.strictEqual(inputSheet.getRange(5, 4).getNote(), '', '左詰め後に空いたD列(col 4)のセルNoteがクリアされること');
  assert.strictEqual(inputSheet.getRange(15, 4).getValue(), false, '左詰め後に空いた標準範囲D列(col 4)の15行目チェックボックスが false であること');
  assert.strictEqual(inputSheet.getRange(17, 4).getValue(), false, '左詰め後に空いた標準範囲D列(col 4)の17行目チェックボックスが false であること');
  assert.strictEqual(inputSheet.getRange(15, 4).hasCheckbox(), true, '左詰め後に空いた標準範囲D列(col 4)の15行目に実チェックボックスが維持されていること');
  assert.strictEqual(inputSheet.getRange(17, 4).hasCheckbox(), true, '左詰め後に空いた標準範囲D列(col 4)の17行目に実チェックボックスが維持されていること');
  const lastToast = state.activeSpreadsheet.toasts[state.activeSpreadsheet.toasts.length - 1];
  assert(
    lastToast &&
      lastToast.msg.includes('生成した第一報URLや登録内容は年度別連携台帳タブに記録され、入力シートの完了列をクリアしました'),
    '完了トーストに台帳記録・入力シート完了列クリアの案内が含まれること'
  );

  // 台帳側に1件目（返書不要）が NOT_REQUIRED、かつ旧科表記が「脳神経内科外科」へ正規化されて記録されていることも確認
  const ledgerSheet = state.activeSpreadsheet.getSheetByName(sandbox.getLedgerSheetName());
  assert.strictEqual(
    ledgerSheet.getRange(2, 12).getValue(),
    '脳神経内科外科',
    '旧科表記（脳神経外科）＋溝上泰一朗が台帳L列に「脳神経内科外科」で記録されること'
  );
  assert.strictEqual(
    ledgerSheet.getRange(2, 14).getValue(),
    '返書不要（医師判断）',
    '備考に「返書不要」がある前方紹介が台帳N列に「返書不要（医師判断）」で記録されること'
  );
  recordPass(
    'タスク3 一括実行後の自動クリア',
    'executeBatchProcess 完了後、同期成功列と C2:C3 が自動クリア（チェックボックス false 化・Note消去）され、部分一致保留列は左詰めされて残ること'
  );

  // 5-4. タスク4: 過去データ移行（4段階ステータス判定・シート合体・BOM付CSV・kintone一括POST＆台帳反映）
  // (a) 4段階ステータス純粋関数テスト
  const stBackward = sandbox.classifyPastRecordReplyStatus('', '', '逆紹介送出', '');
  assert.strictEqual(stBackward.phase, '後方（逆紹介・送出）');
  assert.strictEqual(stBackward.replyStatus, '対象外');

  const stCompletedByDate = sandbox.classifyPastRecordReplyStatus('2026-05-10', '', '', '');
  assert.strictEqual(stCompletedByDate.phase, '前方（紹介・受入）');
  assert.strictEqual(stCompletedByDate.replyStatus, '作成・送付完了');

  const stCompletedByDone = sandbox.classifyPastRecordReplyStatus('', '済', '', '');
  assert.strictEqual(stCompletedByDone.replyStatus, '作成・送付完了');

  const stNotRequired = sandbox.classifyPastRecordReplyStatus('', '未', '', '患者キャンセルのため不要');
  assert.strictEqual(stNotRequired.replyStatus, '返書不要（医師判断）');

  const stUncreated = sandbox.classifyPastRecordReplyStatus('', '未', '', '紹介状あり');
  assert.strictEqual(stUncreated.replyStatus, '未作成');

  // (b) 月別シート合体 (buildPastDataMigrationSheet) -> CSV (buildMigrationCsvContent) -> 一括POST (sendPastDataToKintoneAppB)
  const pastMonthSheet = state.activeSpreadsheet.insertSheet('2026年4月');
  const pastRows = [
    [
      '来院日',
      '患者ID',
      '患者氏名',
      '紹介元病院名',
      '紹介元診療科',
      '紹介元医師名',
      '受入・送出形態',
      '当院診療科',
      '担当医師',
      '返書日',
      '済/未',
      '予備',
      '問い合わせ',
      '備考',
    ],
    [
      '2026-04-10',
      '10001',
      '山田太郎',
      '○○中央病院', // マスタ完全一致 -> TEST-01
      '整形外科',     // 5択一致
      '佐藤 一郎',
      '外来',
      '',
      '野田明生',     // 退職医 -> 整形外科 + 備考退避
      '2026-04-15',
      '済',
      '',
      '',
      '',
    ],
    [
      '2026-04-12',
      '10002',
      '鈴木花子',
      '中央病院',     // 部分一致のみ -> lookupKey 空 + 備考退避
      '皮膚科',       // 5択外
      '高橋 次郎',
      '検査',         // EXAM
      '循環器内科',
      '佐藤恭一',     // 退職医 -> 内科 + 備考退避
      '',
      '未',
      '',
      '',
      '返書なし',     // -> 返書不要（医師判断）
    ],
  ];
  pastMonthSheet.getRange(1, 1, pastRows.length, 14).setValues(pastRows);

  const migBuildRes = sandbox.buildPastDataMigrationSheet(state.activeSpreadsheet);
  assert.strictEqual(migBuildRes.totalCount, 2, '月別シートから2件が合体抽出されること');
  assert.strictEqual(migBuildRes.countsByStatus['作成・送付完了'], 1);
  assert.strictEqual(migBuildRes.countsByStatus['返書不要（医師判断）'], 1);

  const csvRes = sandbox.downloadMigrationCsv(state.activeSpreadsheet);
  assert(csvRes.csvContent.startsWith('\uFEFF'), '生成されるCSVがBOM（\\uFEFF）で始まること');
  assert.strictEqual(csvRes.rowCount, 2);

  state.httpRequests.length = 0;
  const migPostRes = sandbox.sendPastDataToKintoneAppB(state.activeSpreadsheet);
  assert.strictEqual(migPostRes.postedCount, 2);
  assert.strictEqual(migPostRes.ledgerAppendedCount, 2);

  const kintonePostReqs = state.httpRequests.filter((r) => r.url.includes('/k/v1/records.json'));
  assert.strictEqual(kintonePostReqs.length, 1);
  const postedRecords = kintonePostReqs[0].parsedPayload.records;
  assert.strictEqual(
    postedRecords[0]['連携先施設名_0'],
    undefined,
    'ルックアップ自動コピー先の連携先施設名_0がPOSTペイロードに含まれないこと'
  );
  assert.strictEqual(
    postedRecords[0]['連携先施設名'],
    undefined,
    '移行POSTペイロードに連携先施設名が含まれないこと'
  );
  assert.strictEqual(postedRecords[0]['更新用キー'].value, 'TEST-01');
  assert.strictEqual(postedRecords[0]['当院担当診療科'].value, '整形外科');
  assert.strictEqual(postedRecords[0]['担当医師'], undefined, '退職医は担当医師フィールドが省略されること');
  assert.strictEqual(postedRecords[1]['更新用キー'], undefined, '部分一致のみの施設は更新用キーが省略されること');
  assert.strictEqual(postedRecords[1]['当院担当診療科'].value, '内科', '循環器内科＋佐藤恭一（退職医）の過去データも「内科」へ統一されること');
  assert.strictEqual(postedRecords[1]['担当医師'], undefined, '退職医（佐藤恭一）は担当医師フィールドが省略されること');
  assert.strictEqual(postedRecords[1]['返書日'], undefined, '空の返書日はPOSTペイロードから省略されること');

  recordPass(
    'タスク4 過去データ移行機能',
    '返書ステータス4段階自動判定・全月タブ合体・BOM付UTF-8 CSV出力・kintone一括POST＆年度別台帳同時反映が正常に動作すること'
  );
}

// ============================================================================
// 6. 連携フェーズ6分類・登録対象外フィルタ・左詰め・過去データ報告/照会/教示除外・再実行防止 (A〜F)
// ============================================================================
{
  const santeConfig = vm.runInContext('SANTE_CONFIG', sandbox);

  // [A] PHASES が6分類・8行目プルダウンに6つ設定されること
  assert.deepStrictEqual(
    Object.keys(santeConfig.PHASES),
    ['FORWARD', 'BACKWARD', 'REPLY', 'REPORT_LETTER', 'INQUIRY', 'OTHER'],
    'SANTE_CONFIG.PHASES が6キーを持つこと'
  );
  assert.strictEqual(santeConfig.PHASES.REPORT_LETTER, '報告書・お手紙');
  assert.strictEqual(santeConfig.PHASES.INQUIRY, '教示依頼（照会）');

  state.activeSpreadsheet = new MockSpreadsheet();
  sandbox.setupAllSheets();
  const inputSheet = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
  sandbox.applyInputColumnValidations(inputSheet, 3, 2);
  const phaseValidation = inputSheet.getRange(8, 3).getDataValidation();
  assert(phaseValidation && Array.isArray(phaseValidation.listValues), '8行目に入力規則が設定されること');
  assert.deepStrictEqual(
    Array.from(phaseValidation.listValues),
    [
      '前方（紹介・受入）',
      '後方（逆紹介・送出）',
      '返書（経過・結果報告）',
      '報告書・お手紙',
      '教示依頼（照会）',
      'その他（介護連携・対診）',
    ],
    '8行目プルダウンに6分類すべてが含まれること'
  );
  recordPass(
    'タスクA 連携フェーズ6分類・入力規則',
    'SANTE_CONFIG.PHASES が6分類定義され、紹介・逆紹介入力シート8行目のプルダウンに6つの選択肢が設定されること'
  );

  // [B] normalizePhaseValue エイリアス・返書との非衝突・空/未知が ''（未分類）になり前方に化けないこと
  ['報告書', 'お手紙', '受診報告', '退院報告', '死亡報告', '報告書・お手紙'].forEach((alias) => {
    assert.strictEqual(
      sandbox.normalizePhaseValue(alias),
      '報告書・お手紙',
      `「${alias}」が「報告書・お手紙」に正規化されること`
    );
  });
  ['教示', '照会', '教示依頼', '教示依頼（照会）'].forEach((alias) => {
    assert.strictEqual(
      sandbox.normalizePhaseValue(alias),
      '教示依頼（照会）',
      `「${alias}」が「教示依頼（照会）」に正規化されること`
    );
  });
  ['返書（経過・結果報告）', '返書', '経過報告', '結果報告'].forEach((alias) => {
    assert.strictEqual(
      sandbox.normalizePhaseValue(alias),
      '返書（経過・結果報告）',
      `「${alias}」が報告書に奪われず「返書（経過・結果報告）」になること`
    );
  });
  assert.strictEqual(sandbox.normalizePhaseValue(''), '', '空文字は空文字（未分類）を返すこと');
  assert.strictEqual(sandbox.normalizePhaseValue('   '), '', '空白のみは空文字（未分類）を返すこと');
  assert.strictEqual(sandbox.normalizePhaseValue('分類不能な文字列'), '', '未知値は空文字（未分類）を返し前方にしないこと');

  // 未分類列の展開時ステータス・第一報チェック・一括実行での保留確認
  state.activeSpreadsheet = new MockSpreadsheet();
  sandbox.setupAllSheets();
  const masterSheetB = state.activeSpreadsheet.getSheetByName('施設マスター');
  masterSheetB.getRange(2, 1, 1, 7).setValues([
    ['TEST-01', '○○中央病院', '東京都千代田区1-1', '03-0000-0001', '', '', ''],
  ]);
  const inputSheetB = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
  sandbox.expandJsonAndMatchLedger(
    JSON.stringify([
      {
        受診日: '2026-10-31',
        患者ID: '12345',
        患者氏名: '山田太郎',
        連携フェーズ: '', // 空欄（未分類）
        受入形態: '入院', // 入院でも未分類なら第一報チェックを TRUE にしない
        連携先施設名: '○○中央病院',
        連携先医師名: '佐藤一郎',
        当院担当診療科: '内科',
        担当医師: '大江健介',
      },
      {
        受診日: '2026-10-31',
        患者ID: '23456',
        患者氏名: '鈴木花子',
        連携フェーズ: '謎の文書区分', // 未知値（未分類）
        受入形態: '外来',
        連携先施設名: '○○中央病院',
        連携先医師名: '佐藤一郎',
        当院担当診療科: '内科',
        担当医師: '大江健介',
      },
    ]),
    state.activeSpreadsheet
  );

  assert.strictEqual(
    inputSheetB.getRange(4, 3).getValue(),
    '⚠ 連携フェーズ未確定のため保留',
    'JSON展開時に未分類列の4行目が保留文言になること'
  );
  assert.strictEqual(
    inputSheetB.getRange(8, 3).getValue(),
    '',
    '未分類列の8行目が勝手に前方にならず空欄であること'
  );
  assert.strictEqual(
    inputSheetB.getRange(15, 3).getValue(),
    false,
    '未分類＋入院のとき15行目（第一報作成）が TRUE にならないこと'
  );

  state.httpRequests.length = 0;
  const unresolvedBatchRes = sandbox.executeBatchProcess();
  assert.strictEqual(unresolvedBatchRes.kintonePosted, 0, '未分類列はkintone POSTされないこと');
  assert.strictEqual(unresolvedBatchRes.kintonePutUpdated, 0, '未分類列はkintone PUTされないこと');
  assert.strictEqual(unresolvedBatchRes.autoClearedCount, 0, '未分類列は自動クリアされないこと');
  assert.strictEqual(
    inputSheetB.getRange(4, 3).getValue(),
    '⚠ 連携フェーズ未確定のため保留',
    '一括実行後も未分類列の4行目が保留文言のままであること'
  );
  assert.strictEqual(
    inputSheetB.getRange(7, 3).getValue(),
    '山田太郎',
    '未分類列がクリアされずにシートに残ること'
  );
  recordPass(
    'タスクB normalizePhaseValueエイリアス・未分類保留',
    '6分類エイリアスが正しく判定され、空・未知のフェーズは前方に化けず「⚠ 連携フェーズ未確定のため保留」としてPOST・台帳追記・クリアから除外されること'
  );

  // [C & D] フェーズ別振り分け（前方・後方のみPOST、報告書・照会・その他は18行目IDがあってもPOST/PUTせずクリア）＋未処理列の左詰め
  state.activeSpreadsheet = new MockSpreadsheet();
  sandbox.setupAllSheets();
  const masterSheetC = state.activeSpreadsheet.getSheetByName('施設マスター');
  masterSheetC.getRange(2, 1, 2, 7).setValues([
    ['TEST-01', '○○中央病院', '東京都千代田区1-1', '03-0000-0001', '', '', ''],
    ['TEST-02', '△△中央病院', '東京都中央区2-2', '03-0000-0002', '', '', ''],
  ]);
  const ledgerSheetC = state.activeSpreadsheet.getSheetByName(sandbox.getLedgerSheetName());
  // 後方消込ターゲット用の未返書前方レコードを台帳2行目に用意
  ledgerSheetC.getRange(2, 1, 1, 18).setValues([
    [
      '501',
      '2026-10-01 09:00:00',
      '2026-10-01',
      '11112',
      '佐藤次郎',
      '前方（紹介・受入）',
      '外来',
      'TEST-01',
      '○○中央病院',
      '内科',
      '佐藤一郎',
      '脳神経内科外科',
      '溝上泰一朗',
      '未作成',
      '',
      '',
      '不要',
      '',
    ],
  ]);

  const inputSheetC = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
  // 7列展開:
  // Col 3 (C): 前方（完全一致） -> POST + 台帳追加 + クリア
  // Col 4 (D): 報告書・お手紙（部分一致施設「中央病院」＋18行目にダミーIDあり） -> POST/PUTせず完了クリア
  // Col 5 (E): 前方（部分一致施設「中央病院」＋17行目FAXチェックTRUE） -> POSTされるが部分一致のため残存 -> 左詰めでC列(col 3)へ移動
  // Col 6 (F): 教示依頼（照会）（18行目にダミーIDあり） -> POST/PUTせず完了クリア
  // Col 7 (G): 未分類（連携フェーズ空欄） -> POST/PUTせず保留残存 -> 左詰めでD列(col 4)へ移動
  // Col 8 (H): その他（介護連携・対診）（18行目にダミーIDあり） -> POST/PUTせず完了クリア
  // Col 9 (I): 後方（完全一致＋5重ロック一致IDあり） -> POST + 台帳追加 + PUT消込 + クリア
  sandbox.expandJsonAndMatchLedger(
    JSON.stringify([
      {
        受診日: '2026-10-31',
        患者ID: '11111',
        患者氏名: '山田太郎',
        連携フェーズ: '前方（紹介・受入）',
        受入形態: '外来',
        連携先施設名: '○○中央病院',
        連携先医師名: '佐藤一郎',
        当院担当診療科: '脳神経外科',
        担当医師: '溝上泰一朗',
      },
      {
        受診日: '2026-10-31',
        患者ID: '11113',
        患者氏名: '高橋三郎',
        連携フェーズ: '退院報告', // -> 報告書・お手紙
        受入形態: '外来',
        連携先施設名: '中央病院', // 部分一致でも登録対象外なのでクリアされる
        連携先医師名: '佐藤一郎',
      },
      {
        受診日: '2026-10-31',
        患者ID: '11114',
        患者氏名: '田中四郎',
        連携フェーズ: '前方（紹介・受入）',
        受入形態: '入院', // -> 15行目チェックボックス TRUE
        連携先施設名: '中央病院', // 部分一致のためシートに残る
        連携先医師名: '佐藤一郎',
        当院担当診療科: '脳神経内科',
        担当医師: '田中淳',
      },
      {
        受診日: '2026-10-31',
        患者ID: '11115',
        患者氏名: '伊藤五郎',
        連携フェーズ: '照会', // -> 教示依頼（照会）
        受入形態: '外来',
        連携先施設名: '○○中央病院',
        連携先医師名: '佐藤一郎',
      },
      {
        受診日: '2026-10-31',
        患者ID: '11116',
        患者氏名: '渡辺六郎',
        連携フェーズ: '', // -> 未分類保留
        受入形態: '外来',
        連携先施設名: '○○中央病院',
        連携先医師名: '佐藤一郎',
      },
      {
        受診日: '2026-10-31',
        患者ID: '11117',
        患者氏名: '中村七郎',
        連携フェーズ: '介護連携', // -> その他（介護連携・対診）
        受入形態: '外来',
        連携先施設名: '○○中央病院',
        連携先医師名: '佐藤一郎',
      },
      {
        受診日: '2026-10-31',
        患者ID: '11112',
        患者氏名: '佐藤次郎',
        連携フェーズ: '後方（逆紹介・送出）',
        受入形態: '外来',
        連携先施設名: '○○中央病院',
        連携先医師名: '佐藤一郎',
        当院担当診療科: '脳神経外科',
        担当医師: '溝上泰一朗',
      },
    ]),
    state.activeSpreadsheet
  );

  // 登録対象外3列（Col 4, Col 6, Col 8）の18行目にあえてダミーの返書消込ターゲットIDを入れる
  inputSheetC.getRange(18, 4).setValue('kintone#501 / 台帳#2 (2026-10-01受診分)');
  inputSheetC.getRange(18, 6).setValue('kintone#501 / 台帳#2 (2026-10-01受診分)');
  inputSheetC.getRange(18, 8).setValue('kintone#501 / 台帳#2 (2026-10-01受診分)');
  // Col 5（田中四郎）の17行目FAX送信完了チェックボックスも true にして左詰め後の保持を確認
  inputSheetC.getRange(17, 5).setValue(true);

  state.httpRequests.length = 0;
  inputSheetC._noteEvents.length = 0;

  const batchResCD = sandbox.executeBatchProcess();
  // POSTされるのは Col 3(山田太郎・前方), Col 5(田中四郎・前方), Col 9(佐藤次郎・後方) の3件のみ
  assert.strictEqual(batchResCD.kintonePosted, 3, '前方2件＋後方1件の計3件のみがkintone POSTされること');
  // PUTされるのは Col 9(佐藤次郎・後方) の1件のみ（登録対象外3列の18行目ダミーIDはPUTされない）
  assert.strictEqual(batchResCD.kintonePutUpdated, 1, '後方の1件のみが返書消込PUTされ、登録対象外列の18行目IDはPUTされないこと');
  // クリアされるのは Col 3(前方完全一致), Col 4(報告書), Col 6(照会), Col 8(その他), Col 9(後方完全一致) の5列
  assert.strictEqual(batchResCD.autoClearedCount, 5, '完了2列＋登録対象外3列の計5列が自動クリアされること');

  // 登録対象外列の18行目に「登録対象外のため返書消込は行いません」のNoteが設定された履歴があること
  const excludedTargetNoteEvents = inputSheetC._noteEvents.filter(
    (e) => e.row === 18 && e.note.includes('登録対象外のため返書消込は行いません')
  );
  assert.strictEqual(
    excludedTargetNoteEvents.length,
    3,
    '登録対象外3列の18行目に「登録対象外のため返書消込は行いません」が記録されること'
  );

  // kintone POST/PUT ペイロードに「報告書・お手紙」「教示依頼（照会）」「その他（介護連携・対診）」が一切含まれないこと
  const kintoneReqsCD = state.httpRequests.filter((r) => r.url.includes('/k/v1/records.json'));
  kintoneReqsCD.forEach((req) => {
    const rawStr = JSON.stringify(req.parsedPayload);
    ['報告書・お手紙', '教示依頼（照会）', 'その他（介護連携・対診）', '高橋三郎', '伊藤五郎', '中村七郎'].forEach(
      (forbidden) => {
        assert(
          !rawStr.includes(forbidden),
          `kintone通信ペイロードに「${forbidden}」が1文字も含まれないこと`
        );
      }
    );
  });

  const kintonePostReqCD = kintoneReqsCD.find(
    (r) => r.options && String(r.options.method || '').toLowerCase() === 'post'
  );
  assert(kintonePostReqCD && Array.isArray(kintonePostReqCD.parsedPayload.records));
  kintonePostReqCD.parsedPayload.records.forEach((rec, idx) => {
    assert.strictEqual(
      rec['当院担当診療科'].value,
      '脳神経内科外科',
      `POSTレコード[${idx}] の当院担当診療科が「脳神経内科外科」に統一されていること`
    );
  });

  // 台帳にも登録対象外3件や未分類1件が追加されていないこと（初期1行＋新規POST 3行＝計4行、つまりデータ3行＋ヘッダ1行＝lastRow 5）
  assert.strictEqual(ledgerSheetC.getLastRow(), 5, '台帳には初期1件＋前方2件＋後方1件の計4件のみが存在すること');

  // [D] 左詰め結果の検証:
  // 残った2列（旧Col 5: 田中四郎[部分一致保留]、旧Col 7: 渡辺六郎[フェーズ未確定]）が C列(col 3) と D列(col 4) に左詰めされていること
  assert.strictEqual(inputSheetC.getRange(7, 3).getValue(), '田中四郎', '1つ目の残存列（部分一致保留）がC列(col 3)へ左詰めされること');
  assert.strictEqual(inputSheetC.getRange(6, 3).getValue(), '11114', 'C列の患者IDが保持されること');
  assert.strictEqual(inputSheetC.getRange(5, 3).getNumberFormat(), '@', '左詰め後のC列5行目（受診日）の書式 @ が保たれること');
  assert.strictEqual(inputSheetC.getRange(6, 3).getNumberFormat(), '@', '左詰め後のC列6行目（患者ID）の書式 @ が保たれること');
  assert(
    inputSheetC.getRange(10, 3).getNote().includes('施設名が部分一致のみ'),
    '左詰め後のC列10行目に部分一致警告Noteが保たれること'
  );
  assert.strictEqual(inputSheetC.getRange(15, 3).hasCheckbox(), true, '左詰め後のC列15行目にチェックボックスが保たれること');
  assert.strictEqual(inputSheetC.getRange(15, 3).getValue(), true, '左詰め後のC列15行目のチェック状態(true)が保たれること');
  assert.strictEqual(inputSheetC.getRange(17, 3).hasCheckbox(), true, '左詰め後のC列17行目にチェックボックスが保たれること');
  assert.strictEqual(inputSheetC.getRange(17, 3).getValue(), true, '左詰め後のC列17行目のチェック状態(true)が保たれること');
  const col3PhaseVal = inputSheetC.getRange(8, 3).getDataValidation();
  assert.strictEqual(col3PhaseVal.listValues.length, 6, '左詰め後のC列8行目に6分類プルダウン入力規則が保たれること');

  assert.strictEqual(inputSheetC.getRange(7, 4).getValue(), '渡辺六郎', '2つ目の残存列（未分類保留）がD列(col 4)へ左詰めされること');
  assert.strictEqual(
    inputSheetC.getRange(4, 4).getValue(),
    '⚠ 連携フェーズ未確定のため保留',
    '左詰め後のD列4行目に未確定保留ステータスが保たれること'
  );
  assert.strictEqual(inputSheetC.getRange(15, 4).getValue(), false, '左詰め後のD列15行目チェックボックスが false で保たれること');

  // E列(col 5)〜I列(col 9)は標準入力範囲（C〜L列）内のため、値が空・実チェックボックスが false で維持されていること
  for (let col = 5; col <= 9; col++) {
    assert.strictEqual(inputSheetC.getRange(4, col).getValue(), '', `左詰め後に空いた列(col ${col})の4行目が空であること`);
    assert.strictEqual(inputSheetC.getRange(7, col).getValue(), '', `左詰め後に空いた列(col ${col})の7行目が空であること`);
    assert.strictEqual(inputSheetC.getRange(15, col).getValue(), false, `左詰め後に空いた標準範囲列(col ${col})の15行目チェックボックスが false であること`);
    assert.strictEqual(inputSheetC.getRange(17, col).getValue(), false, `左詰め後に空いた標準範囲列(col ${col})の17行目チェックボックスが false であること`);
    assert.strictEqual(inputSheetC.getRange(15, col).hasCheckbox(), true, `左詰め後に空いた標準範囲列(col ${col})の15行目に実チェックボックスが維持されていること`);
    assert.strictEqual(inputSheetC.getRange(17, col).hasCheckbox(), true, `左詰め後に空いた標準範囲列(col ${col})の17行目に実チェックボックスが維持されていること`);
  }

  recordPass(
    'タスクC フェーズ別振り分け・対象外除外',
    '前方・後方のみがkintone POST＆台帳追記され、報告書・お手紙／教示依頼（照会）／その他は18行目にIDがあってもPOST/PUTされず完了クリアされること'
  );
  recordPass(
    'タスクD 完了列クリア後の左詰め整理',
    '完了列クリア後、残った未処理列（部分一致保留・フェーズ未確定）がC列開始へ左詰めされ、値・Note・6分類プルダウン・数値書式・チェックボックスが保持されること'
  );

  // [E] 過去データ移行での「報告／照会／教示」除外と「逆紹介」維持
  state.activeSpreadsheet = new MockSpreadsheet();
  sandbox.setupAllSheets();
  const masterSheetE = state.activeSpreadsheet.getSheetByName('施設マスター');
  masterSheetE.getRange(2, 1, 1, 7).setValues([
    ['TEST-01', '○○中央病院', '東京都千代田区1-1', '03-0000-0001', '', '', ''],
  ]);
  const pastSheetE = state.activeSpreadsheet.insertSheet('2026年5月');
  const pastRowsE = [
    [
      '来院日',
      '患者ID',
      '患者氏名',
      '紹介元病院名',
      '紹介元診療科',
      '紹介元医師名',
      '受入・送出形態',
      '当院診療科',
      '担当医師',
      '返書日',
      '済/未',
      '予備',
      '問い合わせ', // M列 (row[12])
      '備考',       // N列 (row[13])
    ],
    ['2026-05-01', '20001', '山田太郎', '○○中央病院', '内科', '佐藤一郎', '外来', '内科', '大江健介', '', '未', '', '受診報告のみ', ''], // スキップ（報告）
    ['2026-05-02', '20002', '鈴木花子', '○○中央病院', '内科', '佐藤一郎', '外来', '内科', '大江健介', '', '未', '', '経過照会あり', ''], // スキップ（照会）
    ['2026-05-03', '20003', '高橋三郎', '○○中央病院', '内科', '佐藤一郎', '外来', '内科', '大江健介', '', '未', '', '治療方針の教示依頼', ''], // スキップ（教示）
    ['2026-05-04', '20004', '田中四郎', '○○中央病院', '内科', '佐藤一郎', '外来', '内科', '大江健介', '', '未', '', '報告・照会・教示すべて含む', ''], // 先に当たった「報告」1理由のみカウント
    ['2026-05-05', '20005', '伊藤五郎', '○○中央病院', '内科', '佐藤一郎', '外来', '内科', '大江健介', '', '未', '', '逆紹介', ''], // 除外されず後方／対象外
    ['2026-05-06', '20006', '渡辺六郎', '○○中央病院', '内科', '佐藤一郎', '外来', '内科', '大江健介', '2026-05-10', '済', '', '', ''], // 通常前方／作成・送付完了
  ];
  pastSheetE.getRange(1, 1, pastRowsE.length, 14).setValues(pastRowsE);

  const migResE = sandbox.buildPastDataMigrationSheet(state.activeSpreadsheet);
  assert.strictEqual(migResE.totalCount, 2, '報告・照会・教示の4行が除外され、逆紹介と通常前方の2行のみ残ること');
  assert.deepStrictEqual(
    { ...migResE.skippedByReason },
    { 報告: 2, 照会: 1, 教示: 1 },
    '理由別のスキップ件数（報告:2, 照会:1, 教示:1）が正確に集計され二重カウントしないこと'
  );
  assert.strictEqual(migResE.skippedCount, 4);
  assert.strictEqual(migResE.countsByStatus['対象外'], 1, '逆紹介の行は除外されず「対象外」として1件カウントされること');
  assert.strictEqual(migResE.countsByStatus['作成・送付完了'], 1);

  const migSheetE = state.activeSpreadsheet.getSheetByName('【kintone一括登録用】紹介・逆紹介');
  const migSheetRowsE = migSheetE.getRange(2, 1, 2, 17).getValues();
  assert.strictEqual(migSheetRowsE[0][1], '20005', '1行目が逆紹介の患者（20005）であること');
  assert.strictEqual(migSheetRowsE[0][4], '後方（逆紹介・送出）', '逆紹介行のフェーズが後方（逆紹介・送出）であること');
  assert.strictEqual(migSheetRowsE[0][14], '対象外', '逆紹介行の返書ステータスが対象外であること');

  const csvResE = sandbox.downloadMigrationCsv(state.activeSpreadsheet);
  assert(!csvResE.csvContent.includes('20001') && !csvResE.csvContent.includes('20002') && !csvResE.csvContent.includes('20003'), '除外行がCSVにも一切含まれないこと');
  assert(csvResE.csvContent.includes('移行済レコードID'), 'CSVヘッダに移行済レコードID列が含まれること');
  recordPass(
    'タスクE 過去データ移行の報告/照会/教示除外',
    'M列（問い合わせ）に報告・照会・教示を含む行が除外されて理由別件数が集計され、逆紹介のみの行は除外されず後方／対象外になること'
  );

  // [F] sendPastDataToKintoneAppB の「移行済レコードID」による再実行防止と途中失敗時のチャンク保存
  state.httpRequests.length = 0;
  // 1回目のPOST（2件送信）
  const firstPostF = sandbox.sendPastDataToKintoneAppB(state.activeSpreadsheet);
  assert.strictEqual(firstPostF.postedCount, 2, '1回目は2件ともPOSTされること');
  assert.strictEqual(firstPostF.skippedCount, 0, '1回目のスキップ件数は0件であること');
  assert.strictEqual(migSheetE.getRange(2, 17).getValue(), '9001', '1行目の17列目（移行済レコードID）に発番ID 9001 が書き込まれること');
  assert.strictEqual(migSheetE.getRange(3, 17).getValue(), '9002', '2行目の17列目（移行済レコードID）に発番ID 9002 が書き込まれること');

  // 2回目の再実行（全件に移行済レコードIDがあるため送信0件・スキップ2件）
  state.httpRequests.length = 0;
  const secondPostF = sandbox.sendPastDataToKintoneAppB(state.activeSpreadsheet);
  assert.strictEqual(secondPostF.postedCount, 0, '2回目の再実行ではPOST件数が0件になること');
  assert.strictEqual(secondPostF.ledgerAppendedCount, 0, '2回目の再実行では台帳追記件数も0件になること');
  assert.strictEqual(secondPostF.skippedCount, 2, '2回目の再実行ではスキップ件数が2件になること');
  assert.strictEqual(
    state.httpRequests.filter((r) => r.url.includes('/k/v1/records.json')).length,
    0,
    '全件移行済みの場合はkintone APIリクエストが1回も発生しないこと'
  );

  // 100件超（120件）で2チャンク目が失敗した場合の途中保存＆再実行テスト
  state.activeSpreadsheet = new MockSpreadsheet();
  sandbox.setupAllSheets();
  const migSheet120 = state.activeSpreadsheet.insertSheet('【kintone一括登録用】紹介・逆紹介');
  const headers16 = [
    '受診日',
    '患者ID',
    '患者氏名',
    '連携方向',
    '連携フェーズ',
    '受入・送出形態',
    '更新用キー',
    '連携先施設名_0',
    '連携先診療科',
    '紹介先診療科',
    '連携先医師名',
    '当院担当診療科',
    '担当医師',
    '返書日',
    '返書ステータス',
    '備考・連絡事項',
  ]; // あえて旧16列ヘッダで作成し、17列目ヘッダ自動追加も検証
  migSheet120.getRange(1, 1, 1, 16).setValues([headers16]);
  const rows120 = Array.from({ length: 120 }, (_, i) => [
    '2026-05-10',
    String(30001 + i),
    '山田太郎',
    '前方（紹介・受入）',
    '前方（紹介・受入）',
    '外来',
    'TEST-01',
    '○○中央病院',
    '内科',
    '内科',
    '佐藤一郎',
    '内科',
    '大江健介',
    '2026-05-15',
    '作成・送付完了',
    '',
  ]);
  migSheet120.getRange(2, 1, 120, 16).setValues(rows120);

  // 1回目の実行: 1チャンク目(100件)は成功し、2チャンク目(20件)でHTTP 500エラーを起こす
  state.kintoneCallCounter = 0;
  state.failOnKintoneCallNumber = 2;
  assert.throws(() => {
    sandbox.sendPastDataToKintoneAppB(state.activeSpreadsheet);
  }, /HTTP 500/);

  assert.strictEqual(
    migSheet120.getRange(1, 17).getValue(),
    '移行済レコードID',
    '旧16列シートの17列目ヘッダに「移行済レコードID」が自動追加されること'
  );
  assert.strictEqual(
    migSheet120.getRange(2, 17).getValue(),
    '9001',
    '途中失敗時でも1チャンク目先頭行（2行目）に移行済レコードIDが保存されていること'
  );
  assert.strictEqual(
    migSheet120.getRange(101, 17).getValue(),
    '9100',
    '途中失敗時でも1チャンク目最終行（101行目）に移行済レコードIDが保存されていること'
  );
  assert.strictEqual(
    migSheet120.getRange(102, 17).getValue(),
    '',
    '失敗した2チャンク目先頭行（102行目）は未記入のままであること'
  );

  // エラー解消後の再実行: 成功済みの100件はスキップされ、残りの20件だけが送信されること
  state.failOnKintoneCallNumber = 0;
  state.httpRequests.length = 0;
  const retryRes120 = sandbox.sendPastDataToKintoneAppB(state.activeSpreadsheet);
  assert.strictEqual(retryRes120.skippedCount, 100, '再実行時に成功済み100件がスキップされること');
  assert.strictEqual(retryRes120.postedCount, 20, '再実行時に未記入の残り20件のみがPOSTされること');
  assert.strictEqual(retryRes120.ledgerAppendedCount, 20, '再実行時に残り20件のみが台帳追記されること');
  assert.strictEqual(
    migSheet120.getRange(121, 17).getValue(),
    '9020',
    '再実行後に最終行（121行目）にも移行済レコードIDが記録されること'
  );

  recordPass(
    'タスクF 移行済レコードIDによる再実行防止・途中失敗保護',
    'sendPastDataToKintoneAppB で移行済レコードID列への記録・再実行スキップ・100件チャンク途中失敗時の成功分ID保持が正常に動作すること'
  );
}

// ============================================================================
// 7. 移行シート／入力シートのリセット・setupAllSheets既存列6択更新・空の受診日の保留 (タスク1〜4)
// ============================================================================
{
  // メニュー定義（onOpen）の文言確認
  state.menuItems = [];
  sandbox.onOpen();
  assert(
    state.menuItems.some(
      (m) =>
        m.menu === '🛠️ 返書管理・過去データ移行' &&
        m.label === '4️⃣ 移行用シートのリセット（登録済み確認後）' &&
        m.fnName === 'resetPastDataMigrationSheet'
    ),
    'onOpen のサブメニュー「🛠️ 返書管理・過去データ移行」に「4️⃣ 移行用シートのリセット（登録済み確認後）」が追加されていること'
  );
  assert(
    state.menuItems.some(
      (m) =>
        m.menu === '⚙️ 初期設定・メンテナンス' &&
        m.label === '🔄 入力シートの全リセット（未処理列も消去）' &&
        m.fnName === 'resetInputSheetAllColumns'
    ),
    'onOpen の「⚙️ 初期設定・メンテナンス」に既存表示名「🔄 入力シートの全リセット（未処理列も消去）」が格納されていること'
  );
  assert(
    state.menuItems.some(
      (m) =>
        m.menu === '⚙️ 初期設定・メンテナンス' &&
        m.label === '📋 3タブ初期構築・フォーマット整備' &&
        m.fnName === 'setupAllSheets'
    ),
    'onOpen の「📋 3タブ初期構築・フォーマット整備」の表示名が変更されていないこと'
  );

  // [タスク1-1] 移行③ (sendPastDataToKintoneAppB) のあと:
  // 全行に移行済レコードIDがあり台帳追記成功なら YES でデータ行だけ消えヘッダが残る / NO なら残る / 未送信行があるときは自動では消えない
  state.activeSpreadsheet = new MockSpreadsheet();
  sandbox.setupAllSheets();
  const pastSheetT1 = state.activeSpreadsheet.insertSheet('2026年6月');
  pastSheetT1.getRange(1, 1, 3, 14).setValues([
    [
      '来院日',
      '患者ID',
      '患者氏名',
      '紹介元病院名',
      '紹介元診療科',
      '紹介元医師名',
      '受入・送出形態',
      '当院診療科',
      '担当医師',
      '返書日',
      '済/未',
      '予備',
      '問い合わせ',
      '備考',
    ],
    ['2026-06-01', '40001', '山田太郎', '○○中央病院', '内科', '佐藤一郎', '外来', '内科', '大江健介', '2026-06-05', '済', '', '', ''],
    ['2026-06-02', '40002', '鈴木花子', '○○中央病院', '内科', '佐藤一郎', '外来', '内科', '大江健介', '', '未', '', '', ''],
  ]);
  sandbox.buildPastDataMigrationSheet(state.activeSpreadsheet);
  const migSheetT1 = state.activeSpreadsheet.getSheetByName('【kintone一括登録用】紹介・逆紹介');

  // (a) NO を選んだ場合: データ行が消えずに残ること
  state.uiAlerts = [];
  state.uiAlertResponse = 'NO';
  const postResNo = sandbox.sendPastDataToKintoneAppB(state.activeSpreadsheet);
  assert.strictEqual(postResNo.postedCount, 2);
  assert.strictEqual(postResNo.clearedAfterPost, false, 'NO選択時は clearedAfterPost が false であること');
  assert.strictEqual(migSheetT1.getLastRow(), 3, 'NO選択時はデータ行（2行目・3行目）がそのまま残ること');
  assert(
    state.uiAlerts.some(
      (a) =>
        a.buttonSet === 'YES_NO' &&
        a.prompt.includes('kintone登録が完了しました。【kintone一括登録用】紹介・逆紹介 シートの展開データをクリアしますか？')
    ),
    '全行登録完了時に YES_NO のクリア確認ダイアログが表示されること'
  );

  // (b) YES を選んだ場合: データ行だけ消え、1行目ヘッダと文字列書式（@）が残り、シート自体は削除されないこと
  sandbox.buildPastDataMigrationSheet(state.activeSpreadsheet);
  state.uiAlerts = [];
  state.uiAlertResponse = 'YES';
  const postResYes = sandbox.sendPastDataToKintoneAppB(state.activeSpreadsheet);
  assert.strictEqual(postResYes.postedCount, 2);
  assert.strictEqual(postResYes.clearedAfterPost, true, 'YES選択時は clearedAfterPost が true であること');
  assert.strictEqual(migSheetT1.getLastRow(), 1, 'YES選択時はデータ行がクリアされ1行目ヘッダのみ残ること');
  assert.strictEqual(migSheetT1.getRange(1, 1).getValue(), '受診日', '1行目ヘッダが消えずに残ること');
  assert.strictEqual(migSheetT1.getRange(1, 17).getValue(), '移行済レコードID', '17列目ヘッダが消えずに残ること');
  assert.strictEqual(migSheetT1.getRange(2, 1).getNumberFormat(), '@', '1列目の文字列書式 @ が維持されること');
  assert.strictEqual(migSheetT1.getRange(2, 2).getNumberFormat(), '@', '2列目の文字列書式 @ が維持されること');
  assert.strictEqual(migSheetT1.getRange(2, 17).getNumberFormat(), '@', '17列目の文字列書式 @ が維持されること');
  assert(
    state.activeSpreadsheet.getSheetByName('【kintone一括登録用】紹介・逆紹介') !== null,
    'シート自体は削除されないこと'
  );

  // (c) 未送信行が1行でも残っている場合: YES_NO ダイアログを出さず、絶対に消さないこと
  sandbox.buildPastDataMigrationSheet(state.activeSpreadsheet);
  // 3行目の受診日を空にして未送信行にする
  migSheetT1.getRange(3, 1).setValue('');
  state.uiAlerts = [];
  state.uiAlertResponse = 'YES';
  const postResPartial = sandbox.sendPastDataToKintoneAppB(state.activeSpreadsheet);
  assert.strictEqual(postResPartial.postedCount, 1, '有効な1行目のみPOSTされること');
  assert.strictEqual(postResPartial.unmigratedCount, 1, '未送信行が1件として検出されること');
  assert.strictEqual(postResPartial.clearedAfterPost, false, '未送信行があるときは自動クリアされないこと');
  assert.strictEqual(
    state.uiAlerts.filter((a) => a.buttonSet === 'YES_NO').length,
    0,
    '未送信行があるときはクリア確認ダイアログを出さないこと'
  );
  assert.strictEqual(migSheetT1.getRange(3, 2).getValue(), '40002', '未送信のデータ行が消えずに残ること');

  // [タスク1-2] メニュー④ (resetPastDataMigrationSheet):
  // 未送信があれば拒否して件数を返し強制クリアできない / 全行登録済みならクリア（ヘッダと書式保持）
  state.uiAlerts = [];
  state.uiAlertResponse = 'YES';
  const menu4Refuse = sandbox.resetPastDataMigrationSheet(state.activeSpreadsheet);
  assert.strictEqual(menu4Refuse.cleared, false, '未送信行があるときはメニュー④でも拒否されること');
  assert.strictEqual(menu4Refuse.unmigratedCount, 1, '未送信件数（1件）が返されること');
  assert.strictEqual(migSheetT1.getRange(3, 2).getValue(), '40002', '強制クリアされずデータが残ること');

  // 3行目にも移行済レコードIDが入って全行登録済みになった状態で NO -> YES を検証
  migSheetT1.getRange(3, 1).setValue('2026-06-02');
  migSheetT1.getRange(3, 17).setValue('9099');
  state.httpRequests.length = 0;

  state.uiAlertResponse = 'NO';
  const menu4No = sandbox.resetPastDataMigrationSheet(state.activeSpreadsheet);
  assert.strictEqual(menu4No.cleared, false, 'メニュー④の確認ダイアログでNOを選ぶとクリアされないこと');
  assert.strictEqual(migSheetT1.getLastRow(), 3, 'NO選択時はデータ行が残ること');

  state.uiAlertResponse = 'YES';
  const menu4Yes = sandbox.resetPastDataMigrationSheet(state.activeSpreadsheet);
  assert.strictEqual(menu4Yes.cleared, true, '全行登録済みでYESを選ぶとメニュー④でクリアされること');
  assert.strictEqual(menu4Yes.clearedRowCount, 2, 'クリアされたデータ行数が2件であること');
  assert.strictEqual(migSheetT1.getLastRow(), 1, 'データ行のみ消去され1行目ヘッダが残ること');
  assert.strictEqual(state.httpRequests.length, 0, 'メニュー④実行時にkintone通信が一切発生しないこと');
  assert.strictEqual(pastSheetT1.getLastRow(), 3, '月別の元タブには一切触れないこと');

  recordPass(
    'タスク1 過去データ移行シートのリセット',
    '移行③完了後およびメニュー④で全対象行に移行済レコードIDがあるときのみデータ行をクリア（ヘッダ・書式保持）し、未送信行があるときは拒否・保護されること'
  );

  // [タスク2] 入力シートの手動フルリセット (resetInputSheetAllColumns)
  state.activeSpreadsheet = new MockSpreadsheet();
  sandbox.setupAllSheets();
  const masterSheetT2 = state.activeSpreadsheet.getSheetByName('施設マスター');
  masterSheetT2.getRange(2, 1, 2, 7).setValues([
    ['TEST-01', '○○中央病院', '東京都千代田区1-1', '03-0000-0001', '', '', ''],
    ['TEST-02', '△△中央病院', '東京都中央区2-2', '03-0000-0002', '', '', ''],
  ]);
  const inputSheetT2 = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
  const ledgerSheetT2 = state.activeSpreadsheet.getSheetByName(sandbox.getLedgerSheetName());
  const ledgerRowsBeforeT2 = ledgerSheetT2.getLastRow();

  // 部分一致保留・フェーズ未確定・受診日未確定の3列を展開し、C2にもテキストを置き、8行目を旧4択に模擬変更
  sandbox.expandJsonAndMatchLedger(
    JSON.stringify([
      {
        受診日: '2026-10-31',
        患者ID: '50001',
        患者氏名: '山田太郎',
        連携フェーズ: '前方（紹介・受入）',
        受入形態: '入院',
        連携先施設名: '中央病院', // 部分一致保留
      },
      {
        受診日: '2026-10-31',
        患者ID: '50002',
        患者氏名: '鈴木花子',
        連携フェーズ: '', // フェーズ未確定保留
        受入形態: '外来',
        連携先施設名: '○○中央病院',
      },
      {
        受診日: '', // 受診日未確定保留
        患者ID: '50003',
        患者氏名: '高橋三郎',
        連携フェーズ: '前方（紹介・受入）',
        受入形態: '外来',
        連携先施設名: '○○中央病院',
      },
    ]),
    state.activeSpreadsheet
  );
  inputSheetT2.getRange('C2').setValue('{"dummy":"paste"}');
  inputSheetT2.getRange(17, 3).setValue(true);
  const old4PhaseRule = sandbox.SpreadsheetApp.newDataValidation()
    .requireValueInList(
      [
        '前方（紹介・受入）',
        '後方（逆紹介・送出）',
        '返書（経過・結果報告）',
        'その他（介護連携・対診）',
      ],
      true
    )
    .setAllowInvalid(true)
    .build();
  inputSheetT2.getRange(8, 3, 1, 3).setDataValidation(old4PhaseRule);

  // (a) NO を選んだ場合: 何も消えないこと
  state.httpRequests.length = 0;
  state.uiAlerts = [];
  state.uiAlertResponse = 'NO';
  const resetNoRes = sandbox.resetInputSheetAllColumns(state.activeSpreadsheet);
  assert.strictEqual(resetNoRes.reset, false, 'NO選択時は reset: false が返ること');
  assert.strictEqual(resetNoRes.unprocessedColumnCount, 3, '未処理列3件が集計されていること');
  assert(
    state.uiAlerts.some(
      (a) => a.buttonSet === 'YES_NO' && a.prompt.includes('3列')
    ),
    '確認ダイアログ本文に消去される未処理列の件数（3列）が含まれること'
  );
  assert.strictEqual(inputSheetT2.getRange('C2').getValue(), '{"dummy":"paste"}', 'NO選択時はC2が消えないこと');
  assert.strictEqual(inputSheetT2.getRange(7, 3).getValue(), '山田太郎', 'NO選択時はデータ列が消えないこと');

  // (b) YES を選んだ場合: C2:C3 と全データ列（未処理列含む）の値・背景色・Noteが消え、標準範囲C〜L列は15/17行目実チェックボックスfalse・8行目6択を維持し、kintone/台帳は呼ばれないこと
  state.uiAlertResponse = 'YES';
  const resetYesRes = sandbox.resetInputSheetAllColumns(state.activeSpreadsheet);
  assert.strictEqual(resetYesRes.reset, true, 'YES選択時は reset: true が返ること');
  assert.strictEqual(resetYesRes.clearedColumnCount, 3, '3列すべて消去されること');
  assert.strictEqual(resetYesRes.validatedColumnCount, 10, '標準範囲C〜L列（10列）の入力規則が維持されること');
  assert.strictEqual(inputSheetT2.getRange('C2').getValue(), '', 'C2がクリアされること');
  for (let col = 3; col <= 12; col++) {
    assert.strictEqual(inputSheetT2.getRange(4, col).getValue(), '', `col ${col} の4行目ステータスが空であること`);
    assert.strictEqual(inputSheetT2.getRange(4, col).getBackground(), '', `col ${col} の4行目背景色がクリアされていること`);
    assert.strictEqual(inputSheetT2.getRange(7, col).getValue(), '', `col ${col} の7行目患者氏名が空であること`);
    assert.strictEqual(inputSheetT2.getRange(10, col).getNote(), '', `col ${col} の10行目Noteがクリアされていること`);
    assert.strictEqual(inputSheetT2.getRange(15, col).getValue(), false, `col ${col} の15行目チェックボックスが false であること`);
    assert.strictEqual(inputSheetT2.getRange(17, col).getValue(), false, `col ${col} の17行目チェックボックスが false であること`);
    assert.strictEqual(inputSheetT2.getRange(15, col).hasCheckbox(), true, `col ${col} の15行目に実チェックボックスが維持されていること`);
    assert.strictEqual(inputSheetT2.getRange(17, col).hasCheckbox(), true, `col ${col} の17行目に実チェックボックスが維持されていること`);
    const vRule = inputSheetT2.getRange(8, col).getDataValidation();
    assert(vRule && vRule.listValues.length === 6, `col ${col} の8行目プルダウンが6択に維持されていること`);
  }
  assert.strictEqual(state.httpRequests.length, 0, 'フルリセット時にkintone通信が一切発生しないこと');
  assert.strictEqual(ledgerSheetT2.getLastRow(), ledgerRowsBeforeT2, 'フルリセット時に年度別台帳が一切変更されないこと');

  recordPass(
    'タスク2 入力シートの手動フルリセット',
    'resetInputSheetAllColumns で確認YES時にC2:C3・未処理列を含む全データ列の値/背景色/Noteを消去し、標準範囲C〜L列は15・17行目実チェックボックスfalse＋プルダウンを維持し、NO時は保持されること'
  );

  // [タスク3] setupAllSheets で既存列の値・Note・チェック状態を消さずに8行目を6択へ更新する
  state.activeSpreadsheet = new MockSpreadsheet();
  sandbox.setupAllSheets();
  const inputSheetT3 = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
  sandbox.expandJsonAndMatchLedger(
    JSON.stringify([
      {
        受診日: '2026-10-31',
        患者ID: '60001',
        患者氏名: '山田太郎',
        連携フェーズ: '前方（紹介・受入）',
        受入形態: '入院',
        連携先施設名: '○○中央病院',
      },
      {
        受診日: '2026-10-31',
        患者ID: '60002',
        患者氏名: '鈴木花子',
        連携フェーズ: '後方（逆紹介・送出）',
        受入形態: '外来',
        連携先施設名: '○○中央病院',
      },
    ]),
    state.activeSpreadsheet
  );
  inputSheetT3.getRange(10, 3).setNote('既存の大切な確認メモ');
  inputSheetT3.getRange(17, 3).setValue(true);
  // 既存列(C列・D列)の8行目をあえて旧4択に戻す
  inputSheetT3.getRange(8, 3, 1, 2).setDataValidation(old4PhaseRule);
  assert.strictEqual(inputSheetT3.getRange(8, 3).getDataValidation().listValues.length, 4);

  // setupAllSheets を再実行
  sandbox.setupAllSheets();
  assert.strictEqual(inputSheetT3.getRange(7, 3).getValue(), '山田太郎', 'setupAllSheets 実行後もC列の患者氏名が消えないこと');
  assert.strictEqual(inputSheetT3.getRange(7, 4).getValue(), '鈴木花子', 'setupAllSheets 実行後もD列の患者氏名が消えないこと');
  assert.strictEqual(inputSheetT3.getRange(10, 3).getNote(), '既存の大切な確認メモ', 'setupAllSheets 実行後も既存Noteが消えないこと');
  assert.strictEqual(inputSheetT3.getRange(15, 3).getValue(), true, 'setupAllSheets 実行後も15行目のチェック状態(true)が保たれること');
  assert.strictEqual(inputSheetT3.getRange(17, 3).getValue(), true, 'setupAllSheets 実行後も17行目のチェック状態(true)が保たれること');
  assert.strictEqual(
    inputSheetT3.getRange(8, 3).getDataValidation().listValues.length,
    6,
    'setupAllSheets 実行後に既存C列の8行目プルダウンが6択へ更新されること'
  );
  assert.strictEqual(
    inputSheetT3.getRange(8, 4).getDataValidation().listValues.length,
    6,
    'setupAllSheets 実行後に既存D列の8行目プルダウンが6択へ更新されること'
  );

  recordPass(
    'タスク3 setupAllSheetsによる既存列6択更新',
    'setupAllSheets 実行時、既存データ列の値・Note・チェックボックス状態を消さずに8行目プルダウンが6択へ更新されること'
  );

  // [タスク4] 空の受診日を「今日」にせず保留する（登録対象外3分類は受診日空でもクリアされる）
  state.activeSpreadsheet = new MockSpreadsheet();
  sandbox.setupAllSheets();
  const masterSheetT4 = state.activeSpreadsheet.getSheetByName('施設マスター');
  masterSheetT4.getRange(2, 1, 1, 7).setValues([
    ['TEST-01', '○○中央病院', '東京都千代田区1-1', '03-0000-0001', '', '', ''],
  ]);
  const ledgerSheetT4 = state.activeSpreadsheet.getSheetByName(sandbox.getLedgerSheetName());
  // 台帳に未返書の前方レコードを1件用意（受診日が空の返書が誤って今日の日付で5重ロック照合・PUT消込されないことを確認するため）
  ledgerSheetT4.getRange(2, 1, 1, 18).setValues([
    [
      '701',
      '2026-10-01 09:00:00',
      '2026-10-01',
      '70002',
      '鈴木花子',
      '前方（紹介・受入）',
      '外来',
      'TEST-01',
      '○○中央病院',
      '内科',
      '佐藤一郎',
      '内科',
      '大江健介',
      '未作成',
      '',
      '',
      '不要',
      '',
    ],
  ]);

  const inputSheetT4 = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
  // 5列展開:
  // Col 3 (C): 前方＋受診日空 ("")＋入院 -> 5行目は空、4行目は「⚠ 受診日未確定のため保留」、15行目はFALSE、POST/第一報/台帳/クリアしない
  // Col 4 (D): 返書＋受診日解析不能 ("受診日不明") -> 5行目は空、4行目は「⚠ 受診日未確定のため保留」、18行目は照合スキップ＆Note「受診日が空のため照合できません」
  // Col 5 (E): フェーズ空 ("")＋受診日空 ("") -> 4行目はフェーズ未確定を優先（「⚠ 連携フェーズ未確定のため保留」）、5行目は空
  // Col 6 (F): 報告書・お手紙＋受診日空 ("") -> 登録対象外のため受診日が空でも完了クリアされる
  // Col 7 (G): 教示依頼（照会）＋受診日空 ("") -> 登録対象外のため受診日が空でも完了クリアされる
  sandbox.expandJsonAndMatchLedger(
    JSON.stringify([
      {
        受診日: '',
        患者ID: '70001',
        患者氏名: '山田太郎',
        連携フェーズ: '前方（紹介・受入）',
        受入形態: '入院',
        連携先施設名: '○○中央病院',
        連携先医師名: '佐藤一郎',
        当院担当診療科: '内科',
        担当医師: '大江健介',
        備考: '受診日不明',
      },
      {
        受診日: '受診日不明',
        患者ID: '70002',
        患者氏名: '鈴木花子',
        連携フェーズ: '返書（経過・結果報告）',
        受入形態: '外来',
        連携先施設名: '○○中央病院',
        連携先医師名: '佐藤一郎',
      },
      {
        受診日: '',
        患者ID: '70003',
        患者氏名: '高橋三郎',
        連携フェーズ: '',
        受入形態: '外来',
        連携先施設名: '○○中央病院',
      },
      {
        受診日: '',
        患者ID: '70004',
        患者氏名: '田中四郎',
        連携フェーズ: '退院報告', // -> 報告書・お手紙
        受入形態: '外来',
        連携先施設名: '○○中央病院',
      },
      {
        受診日: '',
        患者ID: '70005',
        患者氏名: '伊藤五郎',
        連携フェーズ: '照会', // -> 教示依頼（照会）
        受入形態: '外来',
        連携先施設名: '○○中央病院',
      },
    ]),
    state.activeSpreadsheet
  );

  // 展開直後の検証
  assert.strictEqual(inputSheetT4.getRange(5, 3).getValue(), '', '受診日が空のJSONは今日の日付にならず5行目が空文字であること');
  assert.strictEqual(
    inputSheetT4.getRange(4, 3).getValue(),
    '⚠ 受診日未確定のため保留',
    '前方で受診日が空の列は4行目が「⚠ 受診日未確定のため保留」になること'
  );
  assert.strictEqual(
    inputSheetT4.getRange(15, 3).getValue(),
    false,
    '受診日が空の列は入院でも15行目（第一報作成）が自動でTRUEにならないこと'
  );

  assert.strictEqual(inputSheetT4.getRange(5, 4).getValue(), '', '解析不能な受診日文字列も5行目が空文字になること');
  assert.strictEqual(
    inputSheetT4.getRange(4, 4).getValue(),
    '⚠ 受診日未確定のため保留',
    '返書で受診日が空の列も4行目が「⚠ 受診日未確定のため保留」になること'
  );
  assert.strictEqual(inputSheetT4.getRange(18, 4).getValue(), '', '受診日が空の返書は5重ロック照合がスキップされ18行目が空であること');
  assert.strictEqual(
    inputSheetT4.getRange(18, 4).getNote(),
    '受診日が空のため照合できません',
    '受診日が空の返書は18行目のNoteに「受診日が空のため照合できません」と残ること'
  );

  assert.strictEqual(
    inputSheetT4.getRange(4, 5).getValue(),
    '⚠ 連携フェーズ未確定のため保留',
    'フェーズ未確定と受診日未確定が同時のときは4行目はフェーズ未確定が優先されること'
  );
  assert.strictEqual(inputSheetT4.getRange(5, 5).getValue(), '', '同時未確定列の5行目も空のままであること');

  // あえて15行目をTRUE・18行目にターゲットIDを入れても、受診日未確定なら第一報生成・POST・PUTされないことを確認
  inputSheetT4.getRange(15, 3).setValue(true);
  inputSheetT4.getRange(18, 4).setValue('kintone#701 / 台帳#2 (2026-10-01受診分)');

  state.httpRequests.length = 0;
  sandbox.executeFirstReportGenerationOnly();
  assert.strictEqual(inputSheetT4.getRange(16, 3).getValue(), '', '受診日未確定の列では第一報ドキュメントが生成されないこと');

  const batchResT4 = sandbox.executeBatchProcess();
  assert.strictEqual(batchResT4.docsGenerated, 0, '受診日未確定列は一括実行でも第一報生成されないこと');
  assert.strictEqual(batchResT4.kintonePosted, 0, '受診日未確定列はkintone POSTされないこと');
  assert.strictEqual(batchResT4.kintonePutUpdated, 0, '受診日未確定列は返書PUTされないこと');
  assert.strictEqual(batchResT4.autoClearedCount, 2, '受診日が空でも登録対象外3分類の2列（報告書・照会）は完了クリアされること');
  assert.strictEqual(ledgerSheetT4.getLastRow(), 2, '受診日未確定列が台帳に追記されないこと');

  // 残った3列（C:山田太郎[受診日未確定], D:鈴木花子[受診日未確定], E:高橋三郎[フェーズ未確定]）がシートに残っていること
  assert.strictEqual(inputSheetT4.getRange(7, 3).getValue(), '山田太郎');
  assert.strictEqual(inputSheetT4.getRange(4, 3).getValue(), '⚠ 受診日未確定のため保留');
  assert.strictEqual(inputSheetT4.getRange(5, 3).getValue(), '');
  assert.strictEqual(inputSheetT4.getRange(7, 4).getValue(), '鈴木花子');
  assert.strictEqual(inputSheetT4.getRange(4, 4).getValue(), '⚠ 受診日未確定のため保留');
  assert.strictEqual(inputSheetT4.getRange(7, 5).getValue(), '高橋三郎');
  assert.strictEqual(inputSheetT4.getRange(4, 5).getValue(), '⚠ 連携フェーズ未確定のため保留');

  // C列に受診日を入力して再実行すると正常にPOST・台帳追記・クリアされること
  inputSheetT4.getRange(15, 3).setValue(false);
  inputSheetT4.getRange(5, 3).setValue('2026-10-31');
  const retryBatchT4 = sandbox.executeBatchProcess();
  assert.strictEqual(retryBatchT4.kintonePosted, 1, '受診日を入力して再実行するとkintone POSTされること');
  assert.strictEqual(ledgerSheetT4.getLastRow(), 3, '受診日を入力して再実行すると台帳に追記されること');

  recordPass(
    'タスク4 空の受診日の保留',
    '受診日が空または解析不能のとき今日の日付にならず「⚠ 受診日未確定のため保留」としてPOST・PUT・第一報・台帳追記・クリアから除外され、登録対象外3分類のみ受診日空でもクリアされること'
  );
}

// ============================================================================
// 4.5. 施設名正規化（normalizeFacilityName）＆ 名寄せ・5重ロック照合検証
// ============================================================================
{
  // (a) 要件仕様・補正ルール（①否定先読み / ②過剰除去ガード / ③法人格・括弧略称補完 / ④恩賜財団・済生会）の単体検証
  const normCases = [
    // 指定テストケース（実運用表記パターン）
    ['特定医療法人樟風会 早津江病院', '早津江病院'],
    ['医療法人静便堂 白石共立病院', '白石共立病院'],
    ['医療法人社団高邦会 高木病院', '高木病院'],
    ['医療法人ロコメディカル 江口病院', '江口病院'],
    ['佐賀県医療生活協同組合 神野診療所', '神野診療所'],
    ['独立行政法人国立病院機構 佐賀病院', '佐賀病院'],
    ['国立病院機構 佐賀病院', '佐賀病院'],
    ['国立病院機構(NHO)佐賀病院', '佐賀病院'],
    ['独立行政法人地域医療機能推進機構 佐賀中部病院', '佐賀中部病院'],
    ['地域医療機能推進機構(JCHO)佐賀中部病院', '佐賀中部病院'],
    ['社会福祉法人 恩賜財団 済生会唐津病院', '済生会唐津病院'],
    ['済生会唐津病院', '済生会唐津病院'],
    ['地方独立行政法人佐賀県医療センター好生館', '佐賀県医療センター好生館'],
    ['国立大学法人佐賀大学医学部附属病院', '佐賀大学医学部附属病院'],
    ['一般財団法人佐賀病院', '佐賀病院'],
    ['福岡徳洲会病院', '福岡徳洲会病院'],
    ['医療法人社団順天堂病院', '順天堂病院'],
    ['医療法人明和会クリニック', '明和会クリニック'],

    // 追加境界ケース（NFKC・括弧略称・法人格必須条件・過剰除去ガード）
    ['（医）高邦会 高木病院', '高木病院'],
    ['(特医)樟風会 早津江病院', '早津江病院'],
    ['(医)社団高邦会 高木病院', '高木病院'],
    ['医療法人(社団)高邦会 高木病院', '高木病院'],
    ['(医)ﾛｺﾒﾃﾞｨｶﾙ 江口病院', '江口病院'],
    ['独立行政法人地域医療機能推進機構（ＪＣＨＯ）佐賀中部病院', '佐賀中部病院'],
    ['（社福）恩賜財団 済生会唐津病院', '済生会唐津病院'],
    ['（一社）佐賀県医師会 成人病予防センター', '成人病予防センター'],
    ['（公財）佐賀病院', '佐賀病院'],
    ['（独）国立病院機構 佐賀病院', '佐賀病院'],
    ['公立大学法人 〇〇市立大学附属病院', '〇〇市立大学附属病院'],
    ['医療法人サンテ会 溝上病院', '溝上病院'],
    ['学校法人順天堂大学医学部附属順天堂医院', '順天堂大学医学部附属順天堂医院'],
    ['ロコメディカル 江口病院', 'ロコメディカル江口病院'],
    ['医療法人〇〇会中央病院', '〇〇会中央病院'],
    ['医療法人〇〇会総合病院', '〇〇会総合病院'],
    ['医療法人〇〇会記念病院', '〇〇会記念病院'],
    ['医療法人〇〇会市民病院', '〇〇会市民病院'],
    ['医療法人〇〇会県立病院', '〇〇会県立病院'],
    ['医療法人〇〇会医療センター', '〇〇会医療センター'],
    ['医療法人〇〇会医院', '〇〇会医院'],
    ['医療法人〇〇会診療所', '〇〇会診療所'],
    ['一般社団法人〇〇市医師会立病院', '〇〇市医師会立病院'],
    ['〇〇生活協同組合診療所', '〇〇生活協同組合診療所'],
    ['', ''],
    [null, ''],
    [undefined, ''],
  ];

  normCases.forEach(([input, expected]) => {
    assert.strictEqual(
      sandbox.normalizeFacilityName(input),
      expected,
      `normalizeFacilityName(${JSON.stringify(input)}) === ${JSON.stringify(expected)}`
    );
    assert.strictEqual(
      sandbox.normalizeFacilityCoreName(input),
      expected,
      `normalizeFacilityCoreName(${JSON.stringify(input)}) が後方互換エイリアスとして一致すること`
    );
  });

  // (b) 施設マスター照合（resolveFacility）および5重ロック（isLock2FacilityMatched）の統合検証
  state.activeSpreadsheet = new MockSpreadsheet();
  sandbox.setupAllSheets();
  const normMasterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
  normMasterSheet.getRange(2, 1, 13, 7).setValues([
    ['FAC-N01', '特定医療法人樟風会 早津江病院', 'ダミー住所1', '0952-00-0001', '', '', ''],
    ['FAC-N02', '医療法人静便堂 白石共立病院', 'ダミー住所2', '0952-00-0002', '', '', ''],
    ['FAC-N03', '医療法人社団高邦会 高木病院', 'ダミー住所3', '0952-00-0003', '', '', ''],
    ['FAC-N04', '医療法人ロコメディカル 江口病院', 'ダミー住所4', '0952-00-0004', '', '', ''],
    ['FAC-N05', '佐賀県医療生活協同組合 神野診療所', 'ダミー住所5', '0952-00-0005', '', '', ''],
    ['FAC-N06', '独立行政法人国立病院機構 佐賀病院', 'ダミー住所6', '0952-00-0006', '', '', ''],
    ['FAC-N07', '独立行政法人地域医療機能推進機構 佐賀中部病院', 'ダミー住所7', '0952-00-0007', '', '', ''],
    ['FAC-N08', '社会福祉法人 恩賜財団 済生会唐津病院', 'ダミー住所8', '0952-00-0008', '', '', ''],
    ['FAC-N09', '地方独立行政法人佐賀県医療センター好生館', 'ダミー住所9', '0952-00-0009', '', '', ''],
    ['FAC-N10', '国立大学法人佐賀大学医学部附属病院', 'ダミー住所10', '0952-00-0010', '', '', ''],
    ['FAC-N11', '福岡徳洲会病院', 'ダミー住所11', '0952-00-0011', '', '', ''],
    ['FAC-N12', '医療法人社団順天堂病院', 'ダミー住所12', '0952-00-0012', '', '', ''],
    ['FAC-N13', '医療法人明和会クリニック', 'ダミー住所13', '0952-00-0013', '', '', ''],
  ]);
  const normMasterList = sandbox.loadFacilityMasterList(state.activeSpreadsheet);

  const resolveCases = [
    ['早津江病院', 'FAC-N01', 'core'],
    ['白石共立病院', 'FAC-N02', 'core'],
    ['（医）高邦会 高木病院', 'FAC-N03', 'core'],
    ['(医)ﾛｺﾒﾃﾞｨｶﾙ 江口病院', 'FAC-N04', 'core'],
    ['神野診療所', 'FAC-N05', 'core'],
    ['国立病院機構(NHO)佐賀病院', 'FAC-N06', 'core'],
    ['一般財団法人佐賀病院', 'FAC-N06', 'core'],
    ['地域医療機能推進機構(JCHO)佐賀中部病院', 'FAC-N07', 'core'],
    ['済生会唐津病院', 'FAC-N08', 'core'],
    ['佐賀県医療センター好生館', 'FAC-N09', 'core'],
    ['佐賀大学医学部附属病院', 'FAC-N10', 'core'],
    ['順天堂病院', 'FAC-N12', 'core'],
    ['明和会クリニック', 'FAC-N13', 'core'],
  ];
  resolveCases.forEach(([input, expectedKey, expectedType]) => {
    const res = sandbox.resolveFacility(input, normMasterList);
    assert.strictEqual(res.isMatched, true, `resolveFacility(${input}) が一致すること`);
    assert.strictEqual(res.lookupKey, expectedKey, `resolveFacility(${input}) の lookupKey が ${expectedKey} であること`);
    assert.strictEqual(res.matchType, expectedType, `resolveFacility(${input}) の matchType が ${expectedType} であること`);
  });

  // 汎用名称のみ（病院・クリニック）は確定一致せず partial でブロックされること
  ['病院', 'クリニック'].forEach((genericName) => {
    const res = sandbox.resolveFacility(genericName, normMasterList);
    assert.strictEqual(res.isMatched, false, `resolveFacility(${genericName}) が自動確定しないこと`);
    assert.strictEqual(res.matchType, 'partial', `resolveFacility(${genericName}) が partial となること`);
    assert.strictEqual(res.lookupKey, '', `resolveFacility(${genericName}) の lookupKey が空であること`);
  });

  // ロック2（isLock2FacilityMatched）: 同一施設の表記揺れは一致、順天堂病院×福岡徳洲会病院は誤一致しないこと
  assert.strictEqual(
    sandbox.isLock2FacilityMatched(
      { lookupKey: '', officialName: '済生会唐津病院' },
      '',
      '社会福祉法人 恩賜財団 済生会唐津病院',
      []
    ),
    true,
    'マスタ未登録状態でも「済生会唐津病院」と「社会福祉法人 恩賜財団 済生会唐津病院」がロック2一致すること'
  );
  assert.strictEqual(
    sandbox.isLock2FacilityMatched(
      { lookupKey: '', officialName: '国立病院機構(NHO)佐賀病院' },
      '',
      '独立行政法人国立病院機構 佐賀病院',
      []
    ),
    true,
    'マスタ未登録状態でも「国立病院機構(NHO)佐賀病院」と「独立行政法人国立病院機構 佐賀病院」がロック2一致すること'
  );
  assert.strictEqual(
    sandbox.isLock2FacilityMatched(
      { lookupKey: '', officialName: '神野診療所' },
      '',
      '佐賀県医療生活協同組合 神野診療所',
      []
    ),
    true,
    'マスタ未登録状態でも「神野診療所」と「佐賀県医療生活協同組合 神野診療所」がロック2一致すること'
  );
  assert.strictEqual(
    sandbox.isLock2FacilityMatched(
      { lookupKey: '', officialName: '福岡徳洲会病院' },
      '',
      '医療法人社団順天堂病院',
      []
    ),
    false,
    '「福岡徳洲会病院」と「医療法人社団順天堂病院」が過剰除去で誤一致しないこと'
  );

  recordPass(
    '施設名正規化・過剰除去ガード',
    'normalizeFacilityName の全指定ケース・括弧略称・生協・恩賜財団/済生会・過剰除去ガード・resolveFacility・ロック2照合が期待どおり動作すること'
  );
}

// ============================================================================
// 4.6. 施設マスター未一致警告・返書消込補強/前方不在ハンドリング・重複登録ガード・対象外ステータス明示
// ============================================================================
{
  const EXPECTED_UNMATCHED_NOTE =
    '⚠ 施設マスター未一致（手動確認要）。正式名称を入力するかマスター別名へ登録してください';

  // (1) 施設マスター未一致 (matchType: 'none') の警告表示・kintone自由入力POST許可・正式名称修正後の clearNote()
  {
    state.activeSpreadsheet = new MockSpreadsheet();
    sandbox.setupAllSheets();
    const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
    masterSheet.getRange(2, 1, 2, 7).setValues([
      ['FAC-D01', '特定医療法人樟風会 早津江病院', 'ダミー住所1', '0952-00-0101', '', '', ''],
      ['FAC-D02', '○○中央病院', 'ダミー住所2', '03-0000-0001', '', '', ''],
    ]);
    const inputSheet = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');

    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        {
          受診日: '2026-10-31',
          患者ID: '90001',
          患者氏名: 'ダミー患者A',
          連携フェーズ: '前方（紹介・受入）',
          受入形態: '外来',
          連携先施設名: '架空未登録クリニック',
          連携先医師名: 'ダミー医師A',
          当院担当診療科: '内科',
          担当医師: '',
        },
      ]),
      state.activeSpreadsheet
    );

    const cellC10 = inputSheet.getRange(10, 3);
    assert.strictEqual(cellC10.getValue(), '架空未登録クリニック', '未一致時は入力施設名が維持されること');
    assert.strictEqual(
      cellC10.getNote(),
      EXPECTED_UNMATCHED_NOTE,
      'expandJsonAndMatchLedger で matchType: "none" の10行目に未一致警告メモが付くこと'
    );

    // reRunFiveLockMatchingForAllColumns でも未一致メモが付与されること
    cellC10.clearNote();
    sandbox.reRunFiveLockMatchingForAllColumns();
    assert.strictEqual(
      cellC10.getNote(),
      EXPECTED_UNMATCHED_NOTE,
      'reRunFiveLockMatchingForAllColumns で matchType: "none" の10行目に未一致警告メモが付くこと'
    );

    // 正式名称に修正して再照合すると clearNote() されること（exact / core 双方確認）
    cellC10.setValue('早津江病院');
    sandbox.reRunFiveLockMatchingForAllColumns();
    assert.strictEqual(cellC10.getValue(), '特定医療法人樟風会 早津江病院', 'core一致で正式名称へ変換されること');
    assert.strictEqual(cellC10.getNote(), '', 'core一致後の再照合で10行目メモが clearNote() されること');

    // 未一致施設のまま executeBatchProcess を実行した場合、メモ付与の上で lookupKey 空・自由入力で POST され、第一報FAXは要確認表記であること
    cellC10.setValue('架空未登録クリニック');
    cellC10.clearNote();
    inputSheet._noteEvents.length = 0;
    state.httpRequests.length = 0;
    state.docReplacements.length = 0;
    inputSheet.getRange(15, 3).setValue(true);

    const batchNoneRes = sandbox.executeBatchProcess();
    assert.strictEqual(batchNoneRes.kintonePosted, 1, 'matchType: "none" でも kintone POST がブロックされないこと');
    assert(
      inputSheet._noteEvents.some((e) => e.row === 10 && e.col === 3 && e.note === EXPECTED_UNMATCHED_NOTE),
      'executeBatchProcess 実行時に matchType: "none" の10行目へ未一致メモが設定されること'
    );
    const nonePostReq = state.httpRequests.find(
      (r) => r.url.includes('/k/v1/records.json') && String(r.options.method || '').toLowerCase() === 'post'
    );
    assert(nonePostReq && nonePostReq.parsedPayload.records.length === 1);
    assert.strictEqual(nonePostReq.parsedPayload.records[0]['更新用キー'], undefined, '未一致施設は更新用キーが省略されること');
    assert.strictEqual(
      nonePostReq.parsedPayload.records[0]['連携先施設名'].value,
      '架空未登録クリニック',
      '未一致施設は自由入力の連携先施設名として送信されること'
    );
    const noneFaxRep = state.docReplacements.find((r) => r.pat.includes('連携先FAX番号'));
    assert.strictEqual(
      noneFaxRep.val,
      '（要確認: 施設マスター未一致）',
      '未一致施設の第一報FAX番号は引き続き「（要確認: 施設マスター未一致）」であること'
    );

    recordPass(
      '改修① 施設マスター未一致警告',
      'matchType: "none" 時に10行目へ未一致警告メモが付き、修正後の再照合で clearNote() され、未一致でも自由入力POST・FAX要確認仕様が維持されること'
    );
  }

  // (2) 返書消込補強: 法人名表記揺れ跨ぎ一致 ＋ 返書日 >= 前方受診日（同日含む）の優先選択
  {
    state.activeSpreadsheet = new MockSpreadsheet();
    sandbox.setupAllSheets();
    const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
    masterSheet.getRange(2, 1, 1, 7).setValues([
      ['FAC-D01', '特定医療法人樟風会 早津江病院', 'ダミー住所1', '0952-00-0101', '', '', ''],
    ]);
    const ledgerSheet = state.activeSpreadsheet.getSheetByName(sandbox.getLedgerSheetName());
    // まず単一候補での法人名表記揺れ跨ぎ（特定医療法人樟風会 早津江病院 vs 早津江病院）がマスター未登録でも自動一致すること
    const singleLedgerSheet = state.activeSpreadsheet.getSheetByName(sandbox.getLedgerSheetName());
    singleLedgerSheet.getRange(2, 1, 1, 18).setValues([
      [
        '800', '2026-10-01 09:00:00', '2026-10-01', '90009', 'ダミー単一患者B',
        '前方（紹介・受入）', '外来', '', '特定医療法人樟風会 早津江病院',
        '内科', 'ダミー医師B', '内科', '', '未作成', '', '', '不要', '',
      ],
    ]);
    const singleCorpRes = sandbox.findFiveLockTarget(
      {
        visitDate: '2026-10-10',
        patientId: '90009',
        patientName: 'ダミー単一患者B',
        phase: '返書（経過・結果報告）',
        facilityName: '早津江病院',
        facilityDoctor: 'ダミー医師B',
      },
      [],
      state.activeSpreadsheet
    );
    assert.strictEqual(singleCorpRes.matched, true, '単一候補時は法人名表記揺れを跨いで5重ロック自動一致すること');
    assert.strictEqual(singleCorpRes.kintoneRecordId, '800');

    // 同一患者・同一施設・同一医師の未返書前方レコードが複数（3件: 過去・同日・未来）ある場合、
    // PR#16仕様により自動消込を停止（matched: false, unmatchedReason: 'multiple_candidates'）しつつ、
    // 候補一覧の先頭に返書日 >= 前方受診日（同日含む）の優先候補が並ぶこと
    ledgerSheet.getRange(2, 1, 3, 18).setValues([
      [
        '801', '2026-10-01 09:00:00', '2026-10-01', '90010', 'ダミー患者B',
        '前方（紹介・受入）', '外来', '', '特定医療法人樟風会 早津江病院',
        '内科', 'ダミー医師B', '内科', '', '未作成', '', '', '不要', '',
      ],
      [
        '802', '2026-10-10 09:00:00', '2026-10-10', '90010', 'ダミー患者B',
        '前方（紹介・受入）', '外来', '', '特定医療法人樟風会 早津江病院',
        '内科', 'ダミー医師B', '内科', '', '未作成', '', '', '不要', '',
      ],
      [
        '803', '2026-10-20 09:00:00', '2026-10-20', '90010', 'ダミー患者B',
        '前方（紹介・受入）', '外来', '', '特定医療法人樟風会 早津江病院',
        '内科', 'ダミー医師B', '内科', '', '未作成', '', '', '不要', '',
      ],
    ]);

    const sameDayRes = sandbox.findFiveLockTarget(
      {
        visitDate: '2026-10-10',
        patientId: '90010',
        patientName: 'ダミー患者B',
        phase: '返書（経過・結果報告）',
        facilityName: '早津江病院',
        facilityDoctor: 'ダミー医師B',
      },
      [],
      state.activeSpreadsheet
    );
    assert.strictEqual(sameDayRes.matched, false, '複数候補時は誤消込防止のため自動一致させず停止すること');
    assert.strictEqual(sameDayRes.unmatchedReason, 'multiple_candidates', '複数候補時は unmatchedReason が multiple_candidates であること');
    assert.strictEqual(sameDayRes.matchedCandidates.length, 3, '法人名表記揺れを跨いで全3候補が抽出されること');
    assert.strictEqual(sameDayRes.matchedCandidates[0].kintoneRecordId, '802', '候補一覧の先頭に同日(kintone#802)が優先配置されること');

    const earlierRes = sandbox.findFiveLockTarget(
      {
        visitDate: '2026-10-05',
        patientId: '90010',
        patientName: 'ダミー患者B',
        phase: '返書（経過・結果報告）',
        facilityName: '早津江病院',
        facilityDoctor: 'ダミー医師B',
      },
      [],
      state.activeSpreadsheet
    );
    assert.strictEqual(earlierRes.matched, false, '複数候補時は自動一致させず停止すること');
    assert.strictEqual(earlierRes.unmatchedReason, 'multiple_candidates');
    assert.strictEqual(earlierRes.matchedCandidates[0].kintoneRecordId, '801', '返書日 2026-10-05 に対し返書日>=受診日の 2026-10-01 (kintone#801) が候補先頭に優先配置されること');

    recordPass(
      '改修②-1 返書消込補強（表記揺れ跨ぎ・返書日優先・複数候補停止）',
      '単一候補時は法人名表記揺れ（特定医療法人樟風会 早津江病院 vs 早津江病院）を跨いで自動一致し、複数候補時は自動消込を停止したうえで返書日>=前方受診日（同日含む）を候補先頭に優先整列すること'
    );
  }

  // (3) 返書消込パターンA（部分候補あり）＆ パターンB（前方不在・新設クリアメニュー）
  {
    state.activeSpreadsheet = new MockSpreadsheet();
    sandbox.setupAllSheets();

    // onOpen のメンテナンスサブメニューに「📌 消込先なしの返書列を処理済クリア」が登録されていること
    state.menuItems = [];
    sandbox.onOpen();
    assert(
      state.menuItems.some(
        (m) =>
          m.menu === '⚙️ 初期設定・メンテナンス' &&
          m.label === '📌 消込先なしの返書列を処理済クリア' &&
          m.fnName === 'clearUnmatchedNoForwardReplyColumns'
      ),
      'onOpen の「⚙️ 初期設定・メンテナンス」に「📌 消込先なしの返書列を処理済クリア」メニューが登録されていること'
    );

    const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
    masterSheet.getRange(2, 1, 2, 7).setValues([
      ['FAC-D01', '特定医療法人樟風会 早津江病院', 'ダミー住所1', '0952-00-0101', '', '', ''],
      ['FAC-D02', '○○中央病院', 'ダミー住所2', '03-0000-0001', '', '', ''],
    ]);
    const ledgerSheet = state.activeSpreadsheet.getSheetByName(sandbox.getLedgerSheetName());
    ledgerSheet.getRange(2, 1, 1, 18).setValues([
      [
        '811', '2026-10-01 09:00:00', '2026-10-01', '90020', 'ダミー患者C',
        '前方（紹介・受入）', '外来', 'FAC-D01', '特定医療法人樟風会 早津江病院',
        '内科', 'ダミー医師C', '内科', '', '未作成', '', '', '不要', '',
      ],
    ]);

    const inputSheet = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
    // Col 3 (C): 患者ID一致・施設名不一致の返書（パターンA）
    // Col 4 (D): 患者ID一致・医師名空欄の返書（パターンA）
    // Col 5 (E): 台帳に前方レコードが存在しない返書（パターンB）
    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        {
          受診日: '2026-10-15',
          患者ID: '90020',
          患者氏名: 'ダミー患者C',
          連携フェーズ: '返書（経過・結果報告）',
          受入形態: '外来',
          連携先施設名: '○○中央病院', // 施設名不一致
          連携先医師名: 'ダミー医師C',
        },
        {
          受診日: '2026-10-15',
          患者ID: '90020',
          患者氏名: 'ダミー患者C',
          連携フェーズ: '返書（経過・結果報告）',
          受入形態: '外来',
          連携先施設名: '早津江病院',
          連携先医師名: '', // 医師名空欄
        },
        {
          受診日: '2026-10-15',
          患者ID: '99999',
          患者氏名: 'ダミー患者D',
          連携フェーズ: '返書（経過・結果報告）',
          受入形態: '外来',
          連携先施設名: '早津江病院',
          連携先医師名: 'ダミー医師D',
        },
      ]),
      state.activeSpreadsheet
    );

    // パターンA（Col 3: 施設名不一致 / Col 4: 医師名空欄）検証
    [3, 4].forEach((col) => {
      assert.strictEqual(
        inputSheet.getRange(4, col).getValue(),
        '⚠ 候補あり（施設/医師名要確認）',
        `col ${col} の4行目が「⚠ 候補あり（施設/医師名要確認）」であること`
      );
      assert.strictEqual(
        inputSheet.getRange(18, col).getValue(),
        '',
        `col ${col} は自動消込されず18行目が空であること`
      );
      const note18 = inputSheet.getRange(18, col).getNote();
      assert(
        note18.includes('2026-10-01') &&
          note18.includes('特定医療法人樟風会 早津江病院') &&
          note18.includes('ダミー医師C'),
        `col ${col} の18行目メモに候補の受診日・施設名・医師名が記載されること`
      );
    });

    // パターンB（Col 5: 前方不在）検証
    assert.strictEqual(
      inputSheet.getRange(4, 5).getValue(),
      '📌 消込先なし（単独報告／過去分）',
      '前方不在返書の4行目が「📌 消込先なし（単独報告／過去分）」であること'
    );
    assert.strictEqual(inputSheet.getRange(18, 5).getValue(), '', '前方不在返書の18行目が空であること');

    // Col 4 の医師名を修正して再照合すると一致し、4行目が「⏳ 未連携」に戻ること
    inputSheet.getRange(12, 4).setValue('ダミー医師C');
    sandbox.reRunFiveLockMatchingForAllColumns();
    assert.strictEqual(
      inputSheet.getRange(18, 4).getValue(),
      'kintone#811 (2026-10-01受診分)',
      '医師名修正後の再照合で5重ロック一致すること'
    );
    assert.strictEqual(
      inputSheet.getRange(4, 4).getValue(),
      '⏳ 未連携',
      '再照合一致により4行目が「⏳ 未連携」に戻ること'
    );

    // 新設クリアメニュー: NO選択時は何も消えず、YES選択時のみ「📌 消込先なし」列が消去・左詰めされkintone/台帳無変更であること
    inputSheet.getRange(15, 5).setValue(true);
    inputSheet.getRange(17, 5).setValue(true);
    state.httpRequests.length = 0;
    state.uiAlerts = [];
    state.uiAlertResponse = 'NO';
    const clearNoRes = sandbox.clearUnmatchedNoForwardReplyColumns(state.activeSpreadsheet);
    assert.strictEqual(clearNoRes.cleared, false, 'NO選択時は cleared: false であること');
    assert.strictEqual(inputSheet.getRange(7, 5).getValue(), 'ダミー患者D', 'NO選択時は列が消えないこと');

    state.uiAlertResponse = 'YES';
    const ledgerRowsBefore = ledgerSheet.getLastRow();
    const clearYesRes = sandbox.clearUnmatchedNoForwardReplyColumns(state.activeSpreadsheet);
    assert.strictEqual(clearYesRes.cleared, true, 'YES選択時は cleared: true であること');
    assert.strictEqual(clearYesRes.clearedCount, 1, '📌 消込先なし の1列のみクリアされること');
    assert.strictEqual(clearYesRes.remainingCount, 2, '残りの2列が保持されること');
    assert.strictEqual(inputSheet.getRange(4, 3).getValue(), '⚠ 候補あり（施設/医師名要確認）', 'C列の候補あり列が保持されること');
    assert.strictEqual(inputSheet.getRange(4, 4).getValue(), '⏳ 未連携', 'D列の未連携列が保持されること');
    assert.strictEqual(inputSheet.getRange(4, 5).getValue(), '', 'クリアされたE列の4行目が空であること');
    assert.strictEqual(inputSheet.getRange(7, 5).getValue(), '', 'クリアされたE列の患者氏名が空であること');
    assert.strictEqual(inputSheet.getRange(18, 5).getNote(), '', 'クリアされたE列のNoteが消去されていること');
    assert.strictEqual(inputSheet.getRange(15, 5).getValue(), false, 'クリアされた標準範囲E列の15行目チェックボックスが false であること');
    assert.strictEqual(inputSheet.getRange(17, 5).getValue(), false, 'クリアされた標準範囲E列の17行目チェックボックスが false であること');
    assert.strictEqual(inputSheet.getRange(15, 5).hasCheckbox(), true, 'クリアされた標準範囲E列の15行目に実チェックボックスが維持されていること');
    assert.strictEqual(inputSheet.getRange(17, 5).hasCheckbox(), true, 'クリアされた標準範囲E列の17行目に実チェックボックスが維持されていること');
    assert.strictEqual(state.httpRequests.length, 0, '消込先なしクリア時にkintone通信が発生しないこと');
    assert.strictEqual(ledgerSheet.getLastRow(), ledgerRowsBefore, '消込先なしクリア時に台帳が変更されないこと');

    recordPass(
      '改修②-2 返書パターンA/B区別＆消込先なしクリア',
      '部分候補ありは自動消込されず「⚠ 候補あり（施設/医師名要確認）」＋18行目候補メモ表示、前方不在は「📌 消込先なし（単独報告／過去分）」となり確認YESで安全にクリア・左詰めされること'
    );
  }

  // (4) 重複登録ガード（患者ID先頭ゼロ/全角正規化・ID空欄時氏名・施設名正規化・フェーズ違い許可）
  {
    state.activeSpreadsheet = new MockSpreadsheet();
    sandbox.setupAllSheets();
    const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
    masterSheet.getRange(2, 1, 1, 7).setValues([
      ['FAC-D01', '特定医療法人樟風会 早津江病院', 'ダミー住所1', '0952-00-0101', '', '', ''],
    ]);
    const ledgerSheet = state.activeSpreadsheet.getSheetByName(sandbox.getLedgerSheetName());
    ledgerSheet.getRange(2, 1, 2, 18).setValues([
      [
        '821', '2026-10-10 09:00:00', '2026-10-10', '0090030', 'ダミー患者E',
        '前方（紹介・受入）', '入院', 'FAC-D01', '特定医療法人樟風会 早津江病院',
        '内科', 'ダミー医師E', '内科', '', '未作成', '', '', '未送信', '',
      ],
      [
        '822', '2026-10-10 09:05:00', '2026-10-10', '', 'ダミー患者F',
        '前方（紹介・受入）', '外来', 'FAC-D01', '特定医療法人樟風会 早津江病院',
        '内科', 'ダミー医師E', '内科', '', '未作成', '', '', '不要', '',
      ],
    ]);

    const inputSheet = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
    // Col 3 (C): 既存821と重複（全角ID・先頭ゼロなし「９００３０」＋短縮施設名「早津江病院」＋入院第一報TRUE）→ ブロック＆左詰めでC列に残る
    // Col 4 (D): 既存822と重複（患者ID空欄・空白入り氏名「ダミー 患者F」＋「早津江病院」）→ ブロック＆左詰めでD列に残る
    // Col 5 (E): 同一患者・同日・同一施設だが連携フェーズが異なる（後方）→ 重複扱いにならず正常POST＆自動クリア
    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        {
          受診日: '2026-10-10',
          患者ID: '９００３０',
          患者氏名: 'ダミー患者E',
          連携フェーズ: '前方（紹介・受入）',
          受入形態: '入院',
          連携先施設名: '早津江病院',
          連携先医師名: 'ダミー医師E',
          当院担当診療科: '内科',
          担当医師: '',
        },
        {
          受診日: '2026-10-10',
          患者ID: '',
          患者氏名: 'ダミー 患者F',
          連携フェーズ: '前方（紹介・受入）',
          受入形態: '外来',
          連携先施設名: '早津江病院',
          連携先医師名: 'ダミー医師E',
          当院担当診療科: '内科',
          担当医師: '',
        },
        {
          受診日: '2026-10-10',
          患者ID: '90030',
          患者氏名: 'ダミー患者E',
          連携フェーズ: '後方（逆紹介・送出）',
          受入形態: '外来',
          連携先施設名: '早津江病院',
          連携先医師名: 'ダミー医師E',
          当院担当診療科: '内科',
          担当医師: '',
        },
      ]),
      state.activeSpreadsheet
    );

    // 後方列(Col 5)の18行目ターゲットIDは今回の重複テスト単体検証のため空にしてPOSTのみ確認
    inputSheet.getRange(18, 5).setValue('');

    state.httpRequests.length = 0;
    const dupBatchRes = sandbox.executeBatchProcess();
    assert.strictEqual(dupBatchRes.docsGenerated, 0, '重複ブロックされた入院列では第一報ドキュメントが生成されないこと');
    assert.strictEqual(dupBatchRes.kintonePosted, 1, '重複2列はブロックされ、フェーズが異なる後方1列のみkintone POSTされること');
    assert.strictEqual(dupBatchRes.autoClearedCount, 1, '重複2列は自動クリアされず、正常POSTの1列のみクリアされること');
    assert.strictEqual(ledgerSheet.getLastRow(), 4, '台帳には既存2件＋後方1件の計3件（ヘッダ込みlastRow 4）のみとなること');

    assert.strictEqual(
      inputSheet.getRange(4, 3).getValue(),
      '⛔ 重複検出（既存: kintone#821）',
      'C列の4行目が「⛔ 重複検出（既存: kintone#821）」になること'
    );
    assert.strictEqual(inputSheet.getRange(16, 3).getValue(), '', '重複ブロック列の16行目（第一報URL）が空であること');
    assert.strictEqual(
      inputSheet.getRange(4, 4).getValue(),
      '⛔ 重複検出（既存: kintone#822）',
      '患者ID空欄・スペース入り氏名での重複もD列4行目が「⛔ 重複検出（既存: kintone#822）」になること'
    );
    assert.strictEqual(inputSheet.getRange(7, 5).getValue(), '', '完了したE列はクリアされていること');

    recordPass(
      '改修③ 重複登録ガード',
      '同一（患者ID先頭ゼロ/半角正規化・空欄時氏名 × 受診日 × 連携フェーズ × 正規化施設名）の新規登録が「⛔ 重複検出（既存: kintone#...）」でブロックされ、第一報生成・kintone POST・台帳追記・自動クリアが抑止されること'
    );
  }

  // (5) 対象外3フェーズの展開時ステータス明示「⏭ 連携対象外（確認済）」と一括実行クリア
  {
    state.activeSpreadsheet = new MockSpreadsheet();
    sandbox.setupAllSheets();
    const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
    masterSheet.getRange(2, 1, 1, 7).setValues([
      ['FAC-D02', '○○中央病院', 'ダミー住所2', '03-0000-0001', '', '', ''],
    ]);
    const inputSheet = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
    const ledgerSheet = state.activeSpreadsheet.getSheetByName(sandbox.getLedgerSheetName());

    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        {
          受診日: '2026-10-31',
          患者ID: '90041',
          患者氏名: 'ダミー患者G',
          連携フェーズ: '報告書・お手紙',
          受入形態: '外来',
          連携先施設名: '○○中央病院',
        },
        {
          受診日: '2026-10-31',
          患者ID: '90042',
          患者氏名: 'ダミー患者H',
          連携フェーズ: '教示依頼（照会）',
          受入形態: '外来',
          連携先施設名: '○○中央病院',
        },
        {
          受診日: '',
          患者ID: '90043',
          患者氏名: 'ダミー患者I',
          連携フェーズ: 'その他（介護連携・対診）',
          受入形態: '外来',
          連携先施設名: '○○中央病院',
        },
      ]),
      state.activeSpreadsheet
    );

    [3, 4, 5].forEach((col) => {
      assert.strictEqual(
        inputSheet.getRange(4, col).getValue(),
        '⏭ 連携対象外（確認済）',
        `対象外フェーズ col ${col} の展開時4行目ステータスが「⏭ 連携対象外（確認済）」であること`
      );
    });

    state.httpRequests.length = 0;
    const exclBatchRes = sandbox.executeBatchProcess();
    assert.strictEqual(exclBatchRes.kintonePosted, 0, '対象外3フェーズはkintone POSTされないこと');
    assert.strictEqual(exclBatchRes.kintonePutUpdated, 0, '対象外3フェーズはkintone PUTされないこと');
    assert.strictEqual(exclBatchRes.autoClearedCount, 3, '対象外3フェーズが一括実行で3列すべて完了クリアされること');
    assert.strictEqual(ledgerSheet.getLastRow(), 1, '対象外3フェーズは台帳に追記されないこと');
    assert.strictEqual(state.httpRequests.length, 0, '対象外3フェーズのみでkintone通信が発生しないこと');

    recordPass(
      '改修④ 対象外フェーズ展開時ステータス明示',
      '報告書・お手紙／教示依頼（照会）／その他（介護連携・対診）が展開時に「⏭ 連携対象外（確認済）」と表示され、一括実行時にPOST/PUTされず完了クリアされること'
    );
  }
}

// ============================================================================
// 4.7. kintone 施設マスター自動同期（App ID: 175・IDシーク・重複統合・旧称退避・空キー温存・安全ガード）
// ============================================================================
{
  // (1) デフォルトApp ID(175)・トークン未設定エラー・複数ページ(500件超=503件)IDシーク結合検証
  {
    const prevMasterToken = state.props.KINTONE_API_TOKEN_MASTER;
    const prevMasterAppId = state.props.KINTONE_MASTER_APP_ID;
    delete state.props.KINTONE_MASTER_APP_ID;
    delete state.props.KINTONE_API_TOKEN_MASTER;

    // KINTONE_MASTER_APP_ID 未設定時はデフォルト '175' を返却すること
    assert.strictEqual(
      sandbox.getSecretConfig().kintoneMasterAppId,
      '175',
      'KINTONE_MASTER_APP_ID 未設定時はデフォルト "175" が返ること'
    );

    // KINTONE_API_TOKEN_MASTER 未設定時は分かりやすいエラーを投げること
    let missingTokenErr = null;
    try {
      sandbox.fetchAllFacilityMasterRecordsFromKintone();
    } catch (e) {
      missingTokenErr = e;
    }
    assert(
      missingTokenErr && missingTokenErr.message.includes('KINTONE_API_TOKEN_MASTER'),
      'KINTONE_API_TOKEN_MASTER 未設定時は設定を促すエラーが投げられること'
    );

    // 503件（Page 1: 500件, Page 2: 3件）のIDシーク取得検証
    state.props.KINTONE_API_TOKEN_MASTER = 'dummy-master-token-175';
    state.httpRequests.length = 0;

    const makeKintoneRec = (idNum) => ({
      $id: { value: String(idNum) },
      レコード番号: { value: String(idNum) },
      更新用キー: { value: `FAC-${String(idNum).padStart(4, '0')}` },
      施設名: { value: `ダミー医療機関${idNum}` },
      住所: { value: `ダミー住所${idNum}` },
      FAX番号: { value: `0952-00-${String(idNum).padStart(4, '0')}` },
    });

    const page1Records = Array.from({ length: 500 }, (_, i) => makeKintoneRec(i + 1));
    const page2Records = [makeKintoneRec(501), makeKintoneRec(502), makeKintoneRec(503)];
    let pageCalls = 0;

    state.kintoneGetHandler = (url, options) => {
      pageCalls++;
      assert.strictEqual(
        options.headers['X-Cybozu-API-Token'],
        'dummy-master-token-175',
        'KINTONE_API_TOKEN_MASTER が X-Cybozu-API-Token ヘッダーに使われること'
      );
      assert.strictEqual(
        options.contentType,
        undefined,
        'kintone GET リクエストに不要な contentType を付与しないこと'
      );
      const decodedUrl = decodeURIComponent(url);
      assert(decodedUrl.includes('app=175'), 'デフォルトの App ID 175 が指定されること');
      ['$id', '更新用キー', '施設名', '住所', 'FAX番号'].forEach(
        (fieldCode) => {
          assert(decodedUrl.includes(fieldCode), `fields クエリに「${fieldCode}」が含まれること`);
        }
      );
      assert(
        !decodedUrl.includes('法人名・会社名'),
        '使っていない「法人名・会社名」が fields クエリに含まれないこと'
      );

      if (pageCalls === 1) {
        assert(
          decodedUrl.includes('$id > 0 order by $id asc limit 500'),
          '1ページ目は $id > 0 order by $id asc limit 500 であること'
        );
        return {
          getResponseCode: () => 200,
          getContentText: () => JSON.stringify({ records: page1Records }),
        };
      }
      if (pageCalls === 2) {
        assert(
          decodedUrl.includes('$id > 500 order by $id asc limit 500'),
          '2ページ目は $id > 500 order by $id asc limit 500 であること'
        );
        return {
          getResponseCode: () => 200,
          getContentText: () => JSON.stringify({ records: page2Records }),
        };
      }
      return {
        getResponseCode: () => 200,
        getContentText: () => JSON.stringify({ records: [] }),
      };
    };

    const fetchedAll = sandbox.fetchAllFacilityMasterRecordsFromKintone();
    assert.strictEqual(pageCalls, 2, '503件取得時にちょうど2ページ分のリクエストで完了すること');
    assert.strictEqual(fetchedAll.length, 503, '2ページ分（500+3件）がすべて結合されること');
    assert.strictEqual(fetchedAll[0].lookupKey, 'FAC-0001');
    assert.strictEqual(fetchedAll[502].lookupKey, 'FAC-0503');
    assert.strictEqual(fetchedAll[502].officialName, 'ダミー医療機関503');

    state.kintoneGetHandler = null;
    if (prevMasterToken !== undefined) state.props.KINTONE_API_TOKEN_MASTER = prevMasterToken;
    else delete state.props.KINTONE_API_TOKEN_MASTER;
    if (prevMasterAppId !== undefined) state.props.KINTONE_MASTER_APP_ID = prevMasterAppId;
    else delete state.props.KINTONE_MASTER_APP_ID;

    recordPass(
      '施設マスター同期① 複数ページIDシーク取得',
      'KINTONE_MASTER_APP_ID デフォルト175・KINTONE_API_TOKEN_MASTER 認証・必要6項目fields指定・500件超（503件）のIDシーク複数ページ結合が正常動作すること'
    );
  }

  // (2) 重複統合・改称時の旧称自動退避（空き列／G列追記）・空キー手動仮登録行の温存と統合・余剰行クリア・A列重複条件付き書式
  {
    const prevMasterToken = state.props.KINTONE_API_TOKEN_MASTER;
    state.props.KINTONE_API_TOKEN_MASTER = 'dummy-master-token-175';

    state.activeSpreadsheet = new MockSpreadsheet();
    sandbox.setupAllSheets();
    const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');

    // 既存シートに7行投入（同一キー重複2行、改称2パターン[空きあり/3列満杯]、空キー手動仮登録2行[温存1/kintone一致統合1]）
    masterSheet.getRange(2, 1, 7, 7).setValues([
      // Row 2 & Row 3: FAC-001 が重複（Row 2 はFAX空・略称1あり、Row 3 はFAXあり・略称1重複＋略称2あり）
      ['FAC-001', 'ダミー第一病院', 'ダミー旧住所1', '', '第一', '', ''],
      ['FAC-001', 'ダミー第一病院', '', '0952-11-1111', '第一', 'ダミー1', ''],
      // Row 4: FAC-002 は改称対象（空き別名列Fに旧称退避されること）
      ['FAC-002', '旧ダミー第二病院', 'ダミー住所2', '0952-22-2222', '第二', '', ''],
      // Row 5: FAC-003 は改称対象（E〜Gの3列がすべて埋まっているため G列へ「、」区切りで追記されること）
      ['FAC-003', '旧ダミー第三病院', 'ダミー住所3', '0952-33-3333', '第三A', '第三B', '第三C'],
      // Row 6: 更新用キー空欄の手動仮登録行（kintone未登録 → 末尾へ温存されること）
      ['', '手動仮登録クリニック', '手動住所', '0952-99-0001', '手動クリ', '', ''],
      // Row 7: 更新用キー空欄の手動仮登録行（kintone側に同一 normalizeFacilityName あり → 別名だけ引き継いで重複解消されること）
      ['', 'ダミー統合診療所', '仮住所', '0952-99-0002', '統合クリ', '仮称統合', ''],
      // Row 8: FAC-001 の3重目重複（余剰行が sync 後に完全クリアされることも検証）
      ['FAC-001', 'ダミー第一病院', '', '0952-11-1111', '第一extra', '', ''],
    ]);

    const kintoneRecords = [
      // FAC-001: kintone 側の FAX は空 → 既存マージ済 FAX '0952-11-1111' が維持されること
      {
        レコード番号: { value: '10' },
        更新用キー: { value: 'FAC-001' },
        施設名: { value: 'ダミー第一病院' },
        '法人名・会社名': { value: '医療法人ダミー会' },
        住所: { value: 'ダミー新住所1' },
        FAX番号: { value: '' },
      },
      // FAC-002: 同一更新用キーが kintone 側にも重複（レコード番号 20 と 25 → 新しい 25 を採用）＆改称
      {
        レコード番号: { value: '20' },
        更新用キー: { value: 'FAC-002' },
        施設名: { value: '古いレコード側の名称' },
        '法人名・会社名': { value: '' },
        住所: { value: '' },
        FAX番号: { value: '' },
      },
      {
        レコード番号: { value: '25' },
        更新用キー: { value: 'FAC-002' },
        施設名: { value: '新ダミー第二病院' },
        '法人名・会社名': { value: '' },
        住所: { value: '' }, // 空なので既存C列「ダミー住所2」維持
        FAX番号: { value: '0952-22-9999' },
      },
      // FAC-003: 改称（3列満杯なので G列へ「、」区切り追記）
      {
        レコード番号: { value: '30' },
        更新用キー: { value: 'FAC-003' },
        施設名: { value: '新ダミー第三病院' },
        '法人名・会社名': { value: '' },
        住所: { value: 'ダミー住所3' },
        FAX番号: { value: '0952-33-3333' },
      },
      // FAC-004: 新規追加かつ Row 7 の空キー手動仮登録行「ダミー統合診療所」と normalizeFacilityName 一致
      {
        レコード番号: { value: '40' },
        更新用キー: { value: 'FAC-004' },
        施設名: { value: '医療法人社団ダミー会 ダミー統合診療所' },
        '法人名・会社名': { value: '医療法人社団ダミー会' },
        住所: { value: 'ダミー住所4' },
        FAX番号: { value: '0952-44-4444' },
      },
      // 更新用キー空・施設名空レコードはスキップされること
      {
        レコード番号: { value: '41' },
        更新用キー: { value: '' },
        施設名: { value: 'キー欠落病院' },
        '法人名・会社名': { value: '' },
        住所: { value: '' },
        FAX番号: { value: '' },
      },
      {
        レコード番号: { value: '42' },
        更新用キー: { value: 'FAC-999' },
        施設名: { value: '' },
        '法人名・会社名': { value: '' },
        住所: { value: '' },
        FAX番号: { value: '' },
      },
    ];

    state.kintoneGetHandler = () => ({
      getResponseCode: () => 200,
      getContentText: () => JSON.stringify({ records: kintoneRecords }),
    });

    // 定期トリガー実行相当（SpreadsheetApp.getUi() を呼ぶと例外を投げる環境でも完走すること）
    state.throwOnGetUi = true;
    const syncRes = sandbox.runScheduledFacilityMasterSync();
    state.throwOnGetUi = false;

    assert.strictEqual(syncRes.synced, true, '同期が成功すること');
    assert.strictEqual(syncRes.totalCount, 5, 'kintone有効4件＋温存空キー1件＝計5行になること');
    assert.strictEqual(syncRes.addedCount, 1, '新規追加が1件(FAC-004)であること');
    assert.strictEqual(syncRes.updatedCount, 3, '更新が3件(FAC-001〜003)であること');
    assert.strictEqual(syncRes.renamedCount, 2, '改称検知が2件(FAC-002, FAC-003)であること');
    assert.strictEqual(syncRes.archivedOldNameCount, 2, '旧称自動退避が2件であること');
    assert.strictEqual(syncRes.preservedBlankKeyCount, 1, '空キー手動仮登録行の温存が1件であること');
    assert.strictEqual(syncRes.skippedKintoneCount, 2, '空キー/空施設名のスキップが2件であること');
    assert.strictEqual(syncRes.duplicateMergedCount, 4, '重複統合（シート重複2＋kintone重複1＋空キー統合1＝4件）が正しく集計されること');

    // 余剰行（旧Row 7, Row 8）が完全に消去され、シート最終行が6（ヘッダ1＋データ5）であること
    assert.strictEqual(masterSheet.getLastRow(), 6, '重複解消後の余剰行が clearContent() で完全消去され最終行6になること');
    assert.strictEqual(masterSheet.getRange(7, 1).getValue(), '', '旧7行目が空であること');
    assert.strictEqual(masterSheet.getRange(8, 1).getValue(), '', '旧8行目が空であること');

    const syncedRows = masterSheet.getRange(2, 1, 5, 7).getValues();
    // Row 2 (FAC-001): 重複3行の別名・FAXが欠落せず1行へ統合されていること
    assert.deepStrictEqual(syncedRows[0], [
      'FAC-001',
      'ダミー第一病院',
      'ダミー新住所1',
      '0952-11-1111',
      '第一',
      'ダミー1',
      '第一extra',
    ]);
    // Row 3 (FAC-002): 新しいレコード番号25を採用・既存住所維持・旧名称が空きF列へ自動退避
    assert.deepStrictEqual(syncedRows[1], [
      'FAC-002',
      '新ダミー第二病院',
      'ダミー住所2',
      '0952-22-9999',
      '第二',
      '旧ダミー第二病院',
      '',
    ]);
    // Row 4 (FAC-003): 3列満杯のため旧名称が G列へ「、」区切り追記
    assert.deepStrictEqual(syncedRows[2], [
      'FAC-003',
      '新ダミー第三病院',
      'ダミー住所3',
      '0952-33-3333',
      '第三A',
      '第三B',
      '第三C、旧ダミー第三病院',
    ]);
    // Row 5 (FAC-004): 空キー手動行「ダミー統合診療所」の別名を引き継いで統合
    assert.deepStrictEqual(syncedRows[3], [
      'FAC-004',
      '医療法人社団ダミー会 ダミー統合診療所',
      'ダミー住所4',
      '0952-44-4444',
      '統合クリ',
      '仮称統合',
      '',
    ]);
    // Row 6: kintone未登録の空キー手動仮登録行が末尾へ温存
    assert.deepStrictEqual(syncedRows[4], [
      '',
      '手動仮登録クリニック',
      '手動住所',
      '0952-99-0001',
      '手動クリ',
      '',
      '',
    ]);

    // 1行目ヘッダー維持およびA列重複検知条件付き書式（=COUNTIF($A$2:$A, A2)>1）の確認
    assert.strictEqual(masterSheet.getRange(1, 1).getValue(), '更新用キー', '1行目ヘッダーが維持されること');
    const colARules = masterSheet.getConditionalFormatRules().filter((r) =>
      r.getRanges().some((rg) => rg.getColumn() === 1)
    );
    assert.strictEqual(colARules.length, 1, 'A列に重複検知条件付き書式が重複なく1件設定されること');
    assert.strictEqual(
      colARules[0].formulaVal,
      '=COUNTIF($A$2:$A, A2)>1',
      'A列の条件付き書式数式が =COUNTIF($A$2:$A, A2)>1 であること'
    );

    state.kintoneGetHandler = null;
    if (prevMasterToken !== undefined) state.props.KINTONE_API_TOKEN_MASTER = prevMasterToken;
    else delete state.props.KINTONE_API_TOKEN_MASTER;

    recordPass(
      '施設マスター同期② 重複統合・旧称退避・空キー温存/統合・余剰行クリア',
      '重複キー統合・改称時の旧称自動退避（空き列およびG列「、」追記）・空キー手動行の温存とkintone一致時統合・余剰行クリア・A列重複条件付き書式が正常動作すること'
    );
  }

  // (3) 安全ガード（0件取得・APIエラー時の無変更保護・Slack PHI/トークン非漏洩）＆ メニュー・毎週月曜3:00トリガー検証
  {
    const prevMasterToken = state.props.KINTONE_API_TOKEN_MASTER;
    state.props.KINTONE_API_TOKEN_MASTER = 'secret-master-token-never-leak';

    state.activeSpreadsheet = new MockSpreadsheet();
    sandbox.setupAllSheets();
    const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
    const initialRow = ['FAC-KEEP', '保護対象ダミー病院', '保護住所', '0952-77-7777', '保護略称', '', ''];
    masterSheet.getRange(2, 1, 1, 7).setValues([initialRow]);

    // (a) kintone 取得0件時: シートが1セルも書き換わらず synced: false となること
    state.kintoneGetHandler = () => ({
      getResponseCode: () => 200,
      getContentText: () => JSON.stringify({ records: [] }),
    });
    const emptySyncRes = sandbox.syncFacilityMasterFromKintoneManual();
    assert.strictEqual(emptySyncRes.synced, false, '0件取得時は synced: false で中断されること');
    assert.strictEqual(emptySyncRes.reason, 'EMPTY_KINTONE_RESULT');
    assert.deepStrictEqual(
      masterSheet.getRange(2, 1, 1, 7).getValues()[0],
      initialRow,
      '0件取得時に既存施設マスターが1セルも書き換わらないこと'
    );

    // (b) kintone APIエラー時: シート無変更・例外とSlack通知に本文・トークン・スタックを含めないこと
    state.httpRequests.length = 0;
    state.kintoneGetHandler = () => ({
      getResponseCode: () => 403,
      getContentText: () =>
        JSON.stringify({
          code: 'CB_NO02',
          message: '秘密のエラー本文 secret-master-token-never-leak ダミー患者極秘',
        }),
    });

    let apiErr = null;
    try {
      sandbox.runScheduledFacilityMasterSync();
    } catch (e) {
      apiErr = e;
    }
    assert(apiErr, 'APIエラー時は例外が送出されること');
    assert(
      apiErr.message.includes('HTTP 403') && apiErr.message.includes('CB_NO02'),
      '例外メッセージに HTTPステータスとエラーコードが含まれること'
    );
    assert(
      !apiErr.message.includes('秘密のエラー本文') &&
        !apiErr.message.includes('secret-master-token-never-leak'),
      '例外メッセージにレスポンス本文やAPIトークンが含まれないこと'
    );
    assert.deepStrictEqual(
      masterSheet.getRange(2, 1, 1, 7).getValues()[0],
      initialRow,
      'APIエラー時に既存施設マスターが1セルも書き換わらないこと'
    );

    const slackErrReqs = state.httpRequests.filter(
      (r) =>
        r.url.includes('hooks.slack.com') &&
        JSON.stringify(r.parsedPayload).includes('施設マスターkintone自動同期')
    );
    assert.strictEqual(slackErrReqs.length, 1, '同期APIエラー時にSlackエラー通知が1件送信されること');
    const slackStr = JSON.stringify(slackErrReqs[0].parsedPayload);
    assert(
      !slackStr.includes('秘密のエラー本文') &&
        !slackStr.includes('secret-master-token-never-leak') &&
        !slackStr.includes('at fetchAllFacilityMasterRecordsFromKintone'),
      'Slack通知にレスポンス本文・トークン・スタックトレースが一切含まれないこと'
    );

    // (c) メニュー登録および毎週月曜3:00トリガーの重複防止設定検証
    state.menuItems = [];
    sandbox.onOpen();
    assert(
      state.menuItems.some(
        (m) =>
          m.menu === '⚙️ 初期設定・メンテナンス' &&
          m.label === '🔄 施設マスターをkintoneから今すぐ同期' &&
          m.fnName === 'syncFacilityMasterFromKintoneManual'
      ),
      'onOpen のメンテナンスサブメニューに手動同期メニューが追加されていること'
    );
    assert(
      state.menuItems.some(
        (m) =>
          m.menu === '⚙️ 初期設定・メンテナンス' &&
          m.label === '⏰ 施設マスター自動同期トリガー設定（毎週月曜 3:00）' &&
          m.fnName === 'setupFacilityMasterSyncTrigger'
      ),
      'onOpen のメンテナンスサブメニューに毎週月曜3:00トリガー設定メニューが追加されていること'
    );

    // 2回実行しても既存同名トリガーを削除してから作り直すため常に1件のみであること
    state.triggers = [];
    sandbox.setupFacilityMasterSyncTrigger();
    sandbox.setupFacilityMasterSyncTrigger();
    const syncTriggers = state.triggers.filter(
      (t) => t.getHandlerFunction() === 'runScheduledFacilityMasterSync'
    );
    assert.strictEqual(syncTriggers.length, 1, '同名ハンドラのトリガーが重複せず1件のみ登録されること');
    assert.strictEqual(syncTriggers[0].everyWeeksCount, 1, '毎週実行(everyWeeks(1))であること');
    assert.strictEqual(syncTriggers[0].weekDay, 'MONDAY', '月曜実行(WeekDay.MONDAY)であること');
    assert.strictEqual(syncTriggers[0].hour, 3, '午前3時台(atHour(3))であること');
    const triggerToast = state.activeSpreadsheet.toasts[state.activeSpreadsheet.toasts.length - 1];
    assert(
      triggerToast && triggerToast.msg.includes('毎週月曜 3:00'),
      '完了トーストが「毎週月曜 3:00」表記であること'
    );

    state.kintoneGetHandler = null;
    if (prevMasterToken !== undefined) state.props.KINTONE_API_TOKEN_MASTER = prevMasterToken;
    else delete state.props.KINTONE_API_TOKEN_MASTER;

    recordPass(
      '施設マスター同期③ 安全ガード・PHI/トークン保護・メニュー・毎週月曜3:00トリガー',
      '0件取得/APIエラー時の既存シート無変更保護・Slack/例外の本文/トークン非漏洩・メンテナンスメニュー登録・毎週月曜3:00定期トリガーの重複排除設定が正常動作すること'
    );
  }
}

// ============================================================================
// 4-9. 実運用ブラッシュアップ6項目検証（台帳昇順ソート・18行目書式統一・後方×検査禁止・
//      第一報備考非差込・LINE WORKS分離＆FAX未送信アラート・Q列ハイライト＆ダッシュボード）
// ============================================================================
{
  // --------------------------------------------------------------------------
  // ① 台帳受診日昇順自動ソート＆18行目ターゲット表示統一・新旧書式動的ID更新
  // --------------------------------------------------------------------------
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    const ledgerName = sandbox.getLedgerSheetName(2026);
    const ledgerSheet = sandbox.getOrCreateLedgerSheet(2026, ss);

    sandbox.appendRecordsToLedger(
      [
        {
          kintoneRecordId: '910',
          registeredAt: '2026-10-20 09:00:00',
          visitDate: '2026-10-20',
          patientId: '91001',
          patientName: 'ダミーソートD',
          phase: '前方（紹介・受入）',
          visitType: '外来',
          lookupKey: 'KEY-SORT-01',
          facilityName: 'ダミー昇順病院',
          facilityDept: '内科',
          facilityDoctor: 'ダミー医師S',
          ourDept: '内科',
          ourDoctor: '古川陽介',
          replyStatus: '未作成',
          replyDate: '',
          firstReportUrl: '',
          faxStatus: '不要',
          remarks: '',
        },
        {
          kintoneRecordId: '905',
          registeredAt: '2026-10-05 10:00:00',
          visitDate: '2026-10-05',
          patientId: '91002',
          patientName: 'ダミーソートB',
          phase: '前方（紹介・受入）',
          visitType: '外来',
          lookupKey: 'KEY-SORT-01',
          facilityName: 'ダミー昇順病院',
          facilityDept: '内科',
          facilityDoctor: 'ダミー医師S',
          ourDept: '内科',
          ourDoctor: '古川陽介',
          replyStatus: '未作成',
          replyDate: '',
          firstReportUrl: '',
          faxStatus: '不要',
          remarks: '',
        },
        {
          kintoneRecordId: '902',
          registeredAt: '2026-10-05 09:00:00',
          visitDate: '2026-10-05',
          patientId: '91003',
          patientName: 'ダミーソートA',
          phase: '前方（紹介・受入）',
          visitType: '入院',
          lookupKey: 'KEY-SORT-01',
          facilityName: 'ダミー昇順病院',
          facilityDept: '内科',
          facilityDoctor: 'ダミー医師S',
          ourDept: '内科',
          ourDoctor: '古川陽介',
          replyStatus: '未作成',
          replyDate: '',
          firstReportUrl: '',
          faxStatus: '未送信',
          remarks: '',
        },
        {
          kintoneRecordId: '908',
          registeredAt: '2026-10-12 09:00:00',
          visitDate: '2026-10-12',
          patientId: '91004',
          patientName: 'ダミーソートC',
          phase: '前方（紹介・受入）',
          visitType: '検査',
          lookupKey: 'KEY-SORT-01',
          facilityName: 'ダミー昇順病院',
          facilityDept: '内科',
          facilityDoctor: 'ダミー医師S',
          ourDept: '内科',
          ourDoctor: '古川陽介',
          replyStatus: '未作成',
          replyDate: '',
          firstReportUrl: '',
          faxStatus: '不要',
          remarks: '',
        },
      ],
      ss
    );

    const sortedRows = ledgerSheet.getRange(2, 1, 4, 18).getValues();
    assert.deepStrictEqual(
      sortedRows.map((r) => `${r[2]}#${r[0]}`),
      ['2026-10-05#902', '2026-10-05#905', '2026-10-12#908', '2026-10-20#910'],
      'appendRecordsToLedger 直後に C列（受診日）昇順 → A列（kintoneレコードID）昇順へ自動ソートされること'
    );

    // 手動並び替えメニュー関数でも昇順へ復元されること
    const reversed = sortedRows.slice().reverse();
    ledgerSheet.getRange(2, 1, 4, 18).setValues(reversed);
    const manualSorted = sandbox.sortLedgerSheetByVisitDate(ledgerSheet);
    assert.strictEqual(manualSorted, true, 'sortLedgerSheetByVisitDate が true を返すこと');
    assert.deepStrictEqual(
      ledgerSheet.getRange(2, 1, 4, 1).getValues().map((r) => r[0]),
      ['902', '905', '908', '910'],
      '手動並び替え後も C列昇順 → A列昇順へ復元されること'
    );

    // 18行目ターゲット表示が `kintone#<ID> (<受診日>受診分)` に統一され、新旧両書式でA列動的ID更新できること
    const newFormatted = sandbox.formatTargetRecordInfo('905', '2026-10-05');
    assert.strictEqual(
      newFormatted,
      'kintone#905 (2026-10-05受診分)',
      'formatTargetRecordInfo が「kintone#<ID> (<受診日>受診分)」形式で返ること（台帳#なし）'
    );
    const parsedNew = sandbox.parseTargetRecordInfo(newFormatted);
    const parsedLegacy = sandbox.parseTargetRecordInfo('kintone#908 / 台帳#99 (2026-10-12受診分)');
    assert.strictEqual(parsedNew.kintoneRecordId, '905', '新書式から kintoneレコードID を抽出できること');
    assert.strictEqual(parsedNew.fiscalYear, 2026, '新書式から会計年度を抽出できること');
    assert.strictEqual(parsedLegacy.kintoneRecordId, '908', '旧書式から kintoneレコードID を抽出できること');
    assert.strictEqual(parsedLegacy.fiscalYear, 2026, '旧書式から会計年度を抽出できること');

    const updatedCnt = sandbox.updateLedgerReplyRecords(
      [
        {
          kintoneRecordId: parsedNew.kintoneRecordId,
          ledgerRowNumber: parsedNew.ledgerRowNumber,
          fiscalYear: parsedNew.fiscalYear,
          replyDate: '2026-10-18',
        },
        {
          kintoneRecordId: parsedLegacy.kintoneRecordId,
          ledgerRowNumber: parsedLegacy.ledgerRowNumber, // わざとズレた行番号99のままでもA列検索で更新される
          fiscalYear: parsedLegacy.fiscalYear,
          replyDate: '2026-10-25',
        },
      ],
      ss
    );
    assert.strictEqual(updatedCnt, 2, '新旧両書式のターゲット2件がA列動的検索で正しく更新されること');
    assert.strictEqual(ledgerSheet.getRange(3, 14).getValue(), '作成・送付完了', 'ID#905(3行目)の返書ステータスが更新されること');
    assert.strictEqual(ledgerSheet.getRange(3, 15).getValue(), '2026-10-18', 'ID#905(3行目)の返書日が更新されること');
    assert.strictEqual(ledgerSheet.getRange(4, 14).getValue(), '作成・送付完了', 'ID#908(4行目)が旧行番号ズレでもA列動的検索で更新されること');
    assert.strictEqual(ledgerSheet.getRange(4, 15).getValue(), '2026-10-25', 'ID#908(4行目)の返書日が更新されること');

    assert.strictEqual(ledgerSheet.getName(), ledgerName);

    recordPass(
      '実運用ブラッシュアップ① 台帳昇順ソート＆18行目書式統一',
      '台帳追記後にC列(受診日)昇順→A列(kintoneID)昇順へ自動ソートされ、18行目が「kintone#<ID> (<受診日>受診分)」へ統一かつ新旧両書式からA列動的検索で更新できること'
    );
  }

  // --------------------------------------------------------------------------
  // ② 後方（逆紹介・送出）における「検査」の自動禁止（外来補正）
  // --------------------------------------------------------------------------
  {
    assert.strictEqual(
      sandbox.normalizeVisitTypeForPhase('検査', '後方（逆紹介・送出）'),
      '外来',
      '後方×検査は「外来」へ自動補正されること'
    );
    assert.strictEqual(
      sandbox.normalizeVisitTypeForPhase('入院', '後方（逆紹介・送出）'),
      '入院',
      '後方×入院は「入院」のまま維持されること'
    );
    assert.strictEqual(
      sandbox.normalizeVisitTypeForPhase('検査', '前方（紹介・受入）'),
      '検査',
      '前方×検査は「検査」のまま維持されること'
    );

    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    sandbox.setupAllSheets();
    const inputSheet = ss.getSheetByName('紹介・逆紹介入力');
    const masterSheet = ss.getSheetByName('施設マスター');
    masterSheet.getRange(2, 1, 1, 7).setValues([
      ['KEY-VT-01', 'ダミー補正病院', '佐賀県ダミー市', '0952-00-0101', '', '', ''],
    ]);

    const jsonInput = JSON.stringify([
      {
        受診日: '2026-10-15',
        患者ID: '92001',
        患者氏名: 'ダミー後方検査',
        連携フェーズ: '後方（逆紹介・送出）',
        '受入・送出形態': '検査',
        連携先施設名: 'ダミー補正病院',
        連携先医師名: 'ダミー医師V',
        当院担当診療科: '内科',
        担当医師: '古川陽介',
      },
      {
        受診日: '2026-10-16',
        患者ID: '92002',
        患者氏名: 'ダミー前方検査',
        連携フェーズ: '前方（紹介・受入）',
        '受入・送出形態': '検査',
        連携先施設名: 'ダミー補正病院',
        連携先医師名: 'ダミー医師V',
        当院担当診療科: '内科',
        担当医師: '古川陽介',
      },
    ]);
    sandbox.expandJsonAndMatchLedger(jsonInput, ss);

    assert.strictEqual(
      inputSheet.getRange(9, 3).getValue(),
      '外来',
      'JSON展開時に 後方×検査 が9行目で「外来」へ自動補正されること'
    );
    assert.strictEqual(
      inputSheet.getRange(9, 4).getValue(),
      '検査',
      'JSON展開時に 前方×検査 が9行目で「検査」のまま維持されること'
    );

    // ユーザーがシート上で手動で後方列の9行目を「検査」に戻して一括実行しても kintone / 台帳で「外来」へ補正されること
    inputSheet.getRange(9, 3).setValue('検査');
    state.httpRequests.length = 0;
    sandbox.executeBatchProcess();

    const kintonePostReqs = state.httpRequests.filter(
      (r) => r.url.includes('/k/v1/records.json') && String(r.options.method).toLowerCase() === 'post'
    );
    assert.strictEqual(kintonePostReqs.length, 1, 'kintone POST が1回送信されること');
    const postedRecs = kintonePostReqs[0].parsedPayload.records;
    const backwardRec = postedRecs.find((r) => r['患者ID'].value === '92001');
    const forwardRec = postedRecs.find((r) => r['患者ID'].value === '92002');
    assert.strictEqual(backwardRec['受入・送出形態'].value, '外来', 'kintone POST でも後方×検査が「外来」へ補正されること');
    assert.strictEqual(forwardRec['受入・送出形態'].value, '検査', 'kintone POST で前方×検査が「検査」のまま送信されること');

    const ledgerSheet = ss.getSheetByName(sandbox.getLedgerSheetName(2026));
    const ledgerVals = ledgerSheet.getRange(2, 1, 2, 18).getValues();
    const ledgerBackward = ledgerVals.find((r) => r[3] === '92001');
    const ledgerForward = ledgerVals.find((r) => r[3] === '92002');
    assert.strictEqual(ledgerBackward[6], '外来', '台帳G列でも後方×検査が「外来」で記録されること');
    assert.strictEqual(ledgerForward[6], '検査', '台帳G列で前方×検査が「検査」で記録されること');

    // buildKintonePostRecordPayload 単体でも後方×検査が「外来」へ補正されること
    const directPayload = sandbox.buildKintonePostRecordPayload({
      visitDate: '2026-10-15',
      patientId: '92003',
      patientName: 'ダミー単体',
      phase: '後方（逆紹介・送出）',
      visitType: '検査',
    });
    assert.strictEqual(directPayload['受入・送出形態'].value, '外来', 'buildKintonePostRecordPayload でも後方×検査が「外来」へ補正されること');

    // 過去データ移行 (transformPastSheetRow) でも後方×検査が「外来」、前方×検査が「検査」になること
    const pastMasterList = sandbox.loadFacilityMasterList(ss);
    const pastBackward = sandbox.transformPastSheetRow(
      ['2026-10-15', '92004', 'ダミー過去後方', 'ダミー補正病院', '内科', 'ダミー医師V', '検査', '内科', '古川陽介', '', '', '', '逆紹介', ''],
      pastMasterList
    );
    const pastForward = sandbox.transformPastSheetRow(
      ['2026-10-16', '92005', 'ダミー過去前方', 'ダミー補正病院', '内科', 'ダミー医師V', '検査', '内科', '古川陽介', '', '', '', '紹介', ''],
      pastMasterList
    );
    assert.strictEqual(pastBackward.rowArray[5], '外来', '過去移行 transformPastSheetRow で後方×検査が「外来」へ補正されること');
    assert.strictEqual(pastForward.rowArray[5], '検査', '過去移行 transformPastSheetRow で前方×検査が「検査」のまま維持されること');

    recordPass(
      '実運用ブラッシュアップ② 後方×検査の自動禁止（外来補正）',
      '後方（逆紹介・送出）×検査が JSON展開・一括実行・kintoneペイロード・過去移行のすべてで「外来」へ自動補正され、前方×検査は「検査」のまま維持されること'
    );
  }

  // --------------------------------------------------------------------------
  // ③ 第一報ドキュメントへの院内備考（備考・連絡事項）差込停止
  // --------------------------------------------------------------------------
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    sandbox.setupAllSheets();
    ss.getSheetByName('施設マスター').getRange(2, 1, 1, 7).setValues([
      ['KEY-DOC-01', 'ダミー第一報病院', '佐賀県ダミー市', '0952-00-0202', '', '', ''],
    ]);
    const masterList = sandbox.loadFacilityMasterList(ss);

    state.docReplacements.length = 0;
    const internalRemark = '[ID要確認] OCR注記 / 退職医メモ / 返書不要メモ';
    sandbox.generateFirstReportDoc(
      {
        visitDate: '2026-10-18',
        patientId: '93001',
        patientName: 'ダミー備考患者',
        phase: '前方（紹介・受入）',
        visitType: '入院',
        facilityName: 'ダミー第一報病院',
        facilityDept: '内科',
        facilityDoctor: 'ダミー紹介医',
        ourDept: '内科',
        ourDoctor: '古川陽介',
        remarks: internalRemark,
      },
      masterList
    );

    const remarkTagRep = state.docReplacements.find((r) => r.pat.includes('備考'));
    assert(remarkTagRep, '{{備考}} の置換処理が実行されていること');
    assert.strictEqual(remarkTagRep.val, '', '{{備考}} が空文字で置換されていること');
    state.docReplacements.forEach((rep) => {
      assert(
        !String(rep.val).includes('[ID要確認]') &&
          !String(rep.val).includes('OCR注記') &&
          !String(rep.val).includes('退職医メモ') &&
          !String(rep.val).includes('返書不要メモ'),
        `第一報ドキュメントの置換値に院内備考が1文字も含まれないこと (${rep.pat})`
      );
    });

    // 一括実行では第一報への備考差込を止めつつ、kintoneと台帳R列には備考が維持されること
    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        {
          受診日: '2026-10-18',
          患者ID: '93002',
          患者氏名: 'ダミー備考連携',
          連携フェーズ: '前方（紹介・受入）',
          '受入・送出形態': '入院',
          連携先施設名: 'ダミー第一報病院',
          連携先医師名: 'ダミー紹介医',
          当院担当診療科: '内科',
          担当医師: '古川陽介',
          '備考・連絡事項': internalRemark,
        },
      ]),
      ss
    );
    state.docReplacements.length = 0;
    state.httpRequests.length = 0;
    sandbox.executeBatchProcess();

    assert(
      state.docReplacements.every((rep) => !String(rep.val).includes('[ID要確認]')),
      '一括実行での第一報生成でも院内備考が差し込まれないこと'
    );
    const postReq = state.httpRequests.find(
      (r) => r.url.includes('/k/v1/records.json') && String(r.options.method).toLowerCase() === 'post'
    );
    assert(
      postReq.parsedPayload.records[0]['備考・連絡事項'].value.includes('[ID要確認]'),
      'kintone への備考・連絡事項は従来どおり記録されること'
    );
    const ledgerSheet = ss.getSheetByName(sandbox.getLedgerSheetName(2026));
    assert(
      String(ledgerSheet.getRange(2, 18).getValue()).includes('[ID要確認]'),
      '台帳R列への備考・連絡事項は従来どおり記録されること'
    );

    recordPass(
      '実運用ブラッシュアップ③ 第一報ドキュメントへの院内備考差込停止',
      'generateFirstReportDoc で {{備考}} が空文字に置換されて院内備考が露出せず、台帳R列およびkintoneへの記録は従来どおり維持されること'
    );
  }

  // --------------------------------------------------------------------------
  // ④ LINE WORKS 外来・検査／入院分離表示 ＆ FAX未送信アラート ＆ PHI保護
  // --------------------------------------------------------------------------
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    const curLedger = sandbox.getOrCreateLedgerSheet(2026, ss);
    const prevLedger = sandbox.getOrCreateLedgerSheet(2025, ss);

    curLedger.getRange(2, 1, 4, 18).setValues([
      [
        '951',
        '2026-10-20 09:00:00',
        '2026-10-20',
        'P95002',
        'ダミー外来B',
        '前方（紹介・受入）',
        '外来',
        'KEY-R-01',
        'ダミー通知病院A',
        '内科',
        'ダミー紹介医A',
        '内科',
        '古川陽介',
        '未作成',
        '',
        'https://docs.google.com/document/d/dummy1/edit',
        '未送信',
        '',
      ],
      [
        '952',
        '2026-10-10 09:00:00',
        '2026-10-10',
        'P95001',
        'ダミー検査A',
        '前方（紹介・受入）',
        '検査',
        'KEY-R-02',
        'ダミー通知病院B',
        '外科',
        'ダミー紹介医B',
        '外科',
        '田尻良平',
        '未作成',
        '',
        '',
        '不要',
        '',
      ],
      [
        '953',
        '2026-10-25 09:00:00',
        '2026-10-25',
        'P95004',
        'ダミー入院D',
        '前方（紹介・受入）',
        '入院',
        'KEY-R-03',
        'ダミー通知病院C',
        '内科',
        'ダミー紹介医C',
        '内科',
        '溝上雅史',
        '未作成',
        '',
        '',
        '送信完了',
        '',
      ],
      [
        '954',
        '2026-10-15 09:00:00',
        '2026-10-15',
        'P95003',
        'ダミー入院C',
        '前方（紹介・受入）',
        '入院',
        'KEY-R-04',
        'ダミー通知病院D',
        '内科',
        'ダミー紹介医D',
        '内科',
        '溝上雅史',
        '未作成',
        '',
        '',
        '不要',
        '',
      ],
    ]);

    // 前年度台帳にもFAX未送信を1件配置（当年度+前年度で合計2件になること）
    prevLedger.getRange(2, 1, 1, 18).setValues([
      [
        '850',
        '2026-03-20 09:00:00',
        '2026-03-20',
        'P95099',
        'ダミー前年度患者',
        '前方（紹介・受入）',
        '入院',
        'KEY-R-05',
        'ダミー前年度病院',
        '内科',
        'ダミー前年度医',
        '内科',
        '溝上雅史',
        '作成・送付完了',
        '2026-03-28',
        'https://docs.google.com/document/d/dummy2/edit',
        '未送信',
        '',
      ],
    ]);

    const baseDate = new Date('2026-10-31T09:00:00+09:00');
    assert.strictEqual(
      sandbox.countUnsentFirstReportFax(baseDate, ss),
      2,
      'countUnsentFirstReportFax が当年度＋前年度台帳の「未送信」2件を集計すること'
    );
    assert.strictEqual(
      sandbox.countUnsentFirstReportFax([{ faxStatus: '未送信' }, { faxStatus: '送信完了' }]),
      1,
      'countUnsentFirstReportFax がレコード配列入力でも正しく集計すること'
    );

    state.httpRequests.length = 0;
    state.logs.length = 0;
    const remRes = sandbox.sendUnrepliedReminders(baseDate, ss);
    assert.strictEqual(remRes.totalCount, 4);
    assert.strictEqual(remRes.outpatientExamCount, 2);
    assert.strictEqual(remRes.inpatientCount, 2);
    assert.strictEqual(remRes.unsentFaxCount, 2);

    const lwReq = state.httpRequests.find((r) => r.url.includes('worksapis.com'));
    assert(lwReq, 'LINE WORKS へリマインドが送信されること');
    const lwText = lwReq.parsedPayload.content.text;

    const idxOutpatientSec = lwText.indexOf('🚨【要優先】外来・検査の未返書（2件）');
    const idxInpatientSec = lwText.indexOf('🏥【経過フォロー】入院の未返書（2件）');
    assert(idxOutpatientSec >= 0, 'LINE WORKS通知に「🚨【要優先】外来・検査の未返書（2件）」が含まれること');
    assert(idxInpatientSec > idxOutpatientSec, '「🏥【経過フォロー】入院の未返書（2件）」が外来・検査セクションの後に表示されること');

    const outSectionText = lwText.slice(idxOutpatientSec, idxInpatientSec);
    const inSectionText = lwText.slice(idxInpatientSec);
    assert(
      outSectionText.indexOf('ダミー検査A') >= 0 &&
        outSectionText.indexOf('ダミー外来B') > outSectionText.indexOf('ダミー検査A'),
      '外来・検査セクション内が受診日昇順（10/10 検査A → 10/20 外来B）であること'
    );
    assert(
      inSectionText.indexOf('ダミー入院C') >= 0 &&
        inSectionText.indexOf('ダミー入院D') > inSectionText.indexOf('ダミー入院C'),
      '入院セクション内が受診日昇順（10/15 入院C → 10/25 入院D）であること'
    );
    assert(
      lwText.includes('📠 第一報FAX未送信：2件（台帳Q列／📋 未返書・FAX未送信一覧をご確認ください）'),
      'LINE WORKS通知末尾に第一報FAX未送信アラートが付記されること'
    );
    assert(!lwText.includes('*'), 'LINE WORKSプレーンテキストにMarkdown記号「*」が含まれないこと');

    // Slack・Logger.log には件数サマリーのみでPHIが1文字も出ないこと
    const slackReq = state.httpRequests.find((r) => r.url.includes('hooks.slack.com'));
    assert(slackReq, 'Slackへサマリー通知が送信されること');
    const slackPayloadStr = JSON.stringify(slackReq.parsedPayload);
    assert(
      slackPayloadStr.includes('第一報FAX未送信') && slackPayloadStr.includes('2件'),
      'Slack通知に件数サマリーが含まれること'
    );
    [
      'ダミー検査A',
      'ダミー外来B',
      'ダミー入院C',
      'ダミー入院D',
      'P95001',
      'P95002',
      'P95003',
      'P95004',
      'ダミー通知病院A',
      'ダミー通知病院B',
      'ダミー紹介医A',
      '古川陽介',
      '溝上雅史',
    ].forEach((phi) => {
      assert(!slackPayloadStr.includes(phi), `Slack通知にPHI「${phi}」が含まれないこと`);
      state.logs.forEach((line) => {
        assert(!line.includes(phi), `Logger.log にPHI「${phi}」が含まれないこと`);
      });
    });

    // 未返書0件でもFAX未送信が1件以上あればアラートが通知されること
    const ssZero = new MockSpreadsheet();
    state.activeSpreadsheet = ssZero;
    const zeroLedger = sandbox.getOrCreateLedgerSheet(2026, ssZero);
    zeroLedger.getRange(2, 1, 1, 18).setValues([
      [
        '960',
        '2026-10-20 09:00:00',
        '2026-10-20',
        'P96001',
        'ダミー完了済患者',
        '前方（紹介・受入）',
        '入院',
        'KEY-Z-01',
        'ダミー完了病院',
        '内科',
        'ダミー医Z',
        '内科',
        '古川陽介',
        '作成・送付完了',
        '2026-10-22',
        'https://docs.google.com/document/d/dummy3/edit',
        '未送信',
        '',
      ],
    ]);
    state.httpRequests.length = 0;
    const zeroRes = sandbox.sendUnrepliedReminders(baseDate, ssZero);
    assert.strictEqual(zeroRes.totalCount, 0, '未返書は0件であること');
    assert.strictEqual(zeroRes.unsentFaxCount, 1, 'FAX未送信が1件集計されること');
    const lwZeroReq = state.httpRequests.find((r) => r.url.includes('worksapis.com'));
    assert(
      lwZeroReq &&
        lwZeroReq.parsedPayload.content.text.includes(
          '📠 第一報FAX未送信：1件（台帳Q列／📋 未返書・FAX未送信一覧をご確認ください）'
        ),
      '未返書0件時でもFAX未送信アラートがLINE WORKS通知されること'
    );

    recordPass(
      '実運用ブラッシュアップ④ LINE WORKS分離表示・FAX未送信アラート・PHI非出力',
      'LINE WORKS通知が「外来・検査（要優先）」と「入院（経過フォロー）」へ受診日昇順で分離され、FAX未送信アラート（未返書0件時含む）が付記され、Slack/LoggerにPHIが一切含まれないこと'
    );
  }

  // --------------------------------------------------------------------------
  // ⑤ 台帳Q列（FAX送信状況）ハイライト＆📋 未返書・FAX未送信一覧ダッシュボード構築＆メニュー
  // --------------------------------------------------------------------------
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    sandbox.setupAllSheets();

    const ledgerSheetName = sandbox.getLedgerSheetName();
    const ledgerSheet = ss.getSheetByName(ledgerSheetName);
    assert(ledgerSheet, '当年度連携台帳シートが作成されること');

    // Q列（17列目: FAX送信状況）の入力規則と #FFF2CC 条件付き書式、N列（14列目）の既存規則維持を検証
    const faxValidation = ledgerSheet.getRange(2, 17).getDataValidation();
    assert(faxValidation, '台帳Q列に入力規則が設定されていること');
    assert.deepStrictEqual(
      Array.from(faxValidation.listValues),
      ['未送信', '送信完了', '不要'],
      '台帳Q列のドロップダウンが「未送信 / 送信完了 / 不要」であること'
    );
    const replyValidation = ledgerSheet.getRange(2, 14).getDataValidation();
    assert(
      replyValidation && replyValidation.listValues.includes('返書不要（医師判断）'),
      '台帳N列（返書ステータス）の既存入力規則が維持されていること'
    );

    const ledgerRules = ledgerSheet.getConditionalFormatRules();
    const unsentFaxRule = ledgerRules.find(
      (r) => r.textVal === '未送信' && String(r.bgVal).toUpperCase() === '#FFF2CC'
    );
    assert(unsentFaxRule, '台帳Q列に「未送信」を #FFF2CC でハイライトする条件付き書式があること');
    assert(
      ledgerRules.some((r) => r.textVal === '未作成') &&
        ledgerRules.some((r) => r.textVal === '作成・送付完了'),
      '台帳N列の既存条件付き書式が壊れていないこと'
    );

    // ダッシュボードタブ「📋 未返書・FAX未送信一覧」の構成検証
    const santeConfigDash = vm.runInContext('SANTE_CONFIG', sandbox);
    const dashName = santeConfigDash.SHEETS.UNREPLIED_DASHBOARD;
    assert.strictEqual(dashName, '📋 未返書・FAX未送信一覧');
    assert.strictEqual(
      sandbox.isExcludedFromPastMigration(dashName),
      true,
      'ダッシュボードタブが過去データ移行の走査対象から除外されること'
    );

    const dashSheet = ss.getSheetByName(dashName);
    assert(dashSheet, 'setupAllSheets() で「📋 未返書・FAX未送信一覧」シートが自動生成されること');
    assert(
      String(dashSheet.getRange(1, 1).getValue()).includes('未返書・第一報FAX未送信 一覧ダッシュボード'),
      '1行目にダッシュボードタイトルが設定されていること'
    );
    assert(
      String(dashSheet.getRange(1, 11).getValue()).includes(ledgerSheetName),
      '1行目の案内に参照台帳シート名が含まれること'
    );

    // KPI サマリー（D5〜D8）の COUNTIFS 数式検証
    for (let r = 5; r <= 8; r++) {
      const f = dashSheet.getRange(r, 4).getFormula();
      assert(
        f.includes('COUNTIFS') && f.includes(ledgerSheetName),
        `KPI行(${r}行目)のD列に現在年度台帳を参照するCOUNTIFS数式が設定されていること`
      );
    }

    // 担当医師別内訳（現役13名＋未割当（空欄）＋合計）と下段動的レイアウト
    const expectedDoctors = Array.from(santeConfigDash.KINTONE.OUR_DOCTOR_OPTIONS);
    assert.strictEqual(expectedDoctors.length, 13, '現役医師マスタが13名であること');
    expectedDoctors.forEach((doc, idx) => {
      const r = 4 + idx;
      assert.strictEqual(dashSheet.getRange(r, 6).getValue(), doc, `${r}行目F列に医師「${doc}」が設定されていること`);
      assert(dashSheet.getRange(r, 7).getFormula().includes('COUNTIFS'), `${r}行目G列に外来・検査COUNTIFSがあること`);
      assert(dashSheet.getRange(r, 8).getFormula().includes('COUNTIFS'), `${r}行目H列に入院COUNTIFSがあること`);
      assert.strictEqual(dashSheet.getRange(r, 9).getFormula(), `=G${r}+H${r}`, `${r}行目I列に合計数式があること`);
    });
    const unassignedRow = 4 + expectedDoctors.length; // 17
    const totalRow = unassignedRow + 1;               // 18
    const listTitleRow = Math.max(9, totalRow) + 3;   // 21 (19, 20行目が余白)
    const listHeaderRow = listTitleRow + 1;           // 22
    const listDataRow = listHeaderRow + 1;            // 23

    assert.strictEqual(dashSheet.getRange(unassignedRow, 6).getValue(), '未割当（空欄）', `${unassignedRow}行目に「未割当（空欄）」行があること`);
    assert.strictEqual(dashSheet.getRange(totalRow, 6).getValue(), '合計', `${totalRow}行目に「合計」行があること`);
    assert.strictEqual(dashSheet.getRange(totalRow, 7).getFormula(), `=SUM(G4:G${unassignedRow})`, `合計行G${totalRow}がSUM(G4:G${unassignedRow})であること`);

    // 左ブロック（A:M, 13列）＆ N列(14列目)スペーサー ＆ 右ブロック（O:W, 9列）
    assert.deepStrictEqual(
      dashSheet.getRange(listHeaderRow, 1, 1, 13).getValues()[0],
      [
        '区分',
        '経過日数',
        '受診日',
        '形態',
        '患者ID',
        '患者氏名',
        '連携先施設名',
        '連携先医師名',
        '当院担当診療科',
        '担当医師',
        '備考・連絡事項',
        'kintoneレコードID',
        '対象台帳名',
      ],
      `左ブロック${listHeaderRow}行目ヘッダー（A${listHeaderRow}:M${listHeaderRow}）が仕様通りであること`
    );
    assert.strictEqual(dashSheet.getRange(listHeaderRow, 14).getValue(), '', 'N列（14列目）が空きスペーサーであること');
    assert.deepStrictEqual(
      dashSheet.getRange(listHeaderRow, 15, 1, 9).getValues()[0],
      ['受診日', '形態', '患者ID', '患者氏名', '連携先施設名', '担当医師', '第一報URL', 'kintoneレコードID', '対象台帳名'],
      `右ブロック${listHeaderRow}行目ヘッダー（O${listHeaderRow}:W${listHeaderRow}）が仕様通りであること`
    );

    const unrepliedFormula = dashSheet.getRange(listDataRow, 1).getFormula();
    assert(
      unrepliedFormula.includes('FILTER') &&
        unrepliedFormula.includes('SORT') &&
        unrepliedFormula.startsWith('=IF($D$5=0,"🎉 現在、未返書はありません",LET(') &&
        !unrepliedFormula.startsWith('=IFERROR(') &&
        !unrepliedFormula.includes('IFNA') &&
        unrepliedFormula.includes('IF(ISERROR(d),d,IF(d="","",IFERROR(INT(TODAY()-VALUE(d)),"")))') &&
        unrepliedFormula.includes(ledgerSheetName) &&
        unrepliedFormula.includes('🚨 外来・検査') &&
        unrepliedFormula.includes('🏥 入院') &&
        unrepliedFormula.includes('TODAY()') &&
        unrepliedFormula.includes('🎉 現在、未返書はありません'),
      `A${listDataRow}に外側IFERROR/IFNA不使用＋経過日数のみISERROR透過＆不正日付ガード付きLET/FILTER/SORT動的数式と0件時メッセージが設定されていること`
    );

    const unsentFaxFormula = dashSheet.getRange(listDataRow, 15).getFormula();
    assert(
      unsentFaxFormula.includes('FILTER') &&
        unsentFaxFormula.includes('SORT') &&
        unsentFaxFormula.includes('IF($D$8=0,') &&
        !unsentFaxFormula.includes('IFERROR') &&
        !unsentFaxFormula.includes('IFNA') &&
        unsentFaxFormula.includes(ledgerSheetName) &&
        unsentFaxFormula.includes('INDEX(all,0,17)="未送信"') &&
        unsentFaxFormula.includes('✅ 未送信の第一報FAXはありません'),
      `O${listDataRow}にIFERROR/IFNA不使用かつ第一報FAX未送信（Q列="未送信"）のLET/FILTER/SORT数式と0件時メッセージが設定されていること`
    );

    // A<listDataRow>:M の条件付き書式（#FCE8E6 / #FEF7E0 / #E8F0FE）
    const dashRules = dashSheet.getConditionalFormatRules();
    assert.strictEqual(dashRules.length, 3, `A${listDataRow}:Mに3つの条件付き書式が設定されていること`);
    assert(
      dashRules.some((r) => r.formulaVal === `=AND($A${listDataRow}="🚨 外来・検査",$B${listDataRow}>=14)` && r.bgVal === '#FCE8E6'),
      '外来・検査14日以上に薄赤(#FCE8E6)条件付き書式が設定されていること'
    );
    assert(
      dashRules.some((r) => r.formulaVal === `=$A${listDataRow}="🚨 外来・検査"` && r.bgVal === '#FEF7E0'),
      '外来・検査に薄黄(#FEF7E0)条件付き書式が設定されていること'
    );
    assert(
      dashRules.some((r) => r.formulaVal === `=$A${listDataRow}="🏥 入院"` && r.bgVal === '#E8F0FE'),
      '入院に薄青(#E8F0FE)条件付き書式が設定されていること'
    );

    // メンテナンスメニュー登録確認
    state.menuItems = [];
    sandbox.onOpen();
    assert(
      state.menuItems.some(
        (m) =>
          m.menu === '⚙️ 初期設定・メンテナンス' &&
          m.label === '📋 未返書・FAX未送信一覧シートを作成・更新' &&
          m.fnName === 'setupUnrepliedDashboardSheet'
      ),
      'メンテナンスメニューに「📋 未返書・FAX未送信一覧シートを作成・更新」が追加されていること'
    );
    assert(
      state.menuItems.some(
        (m) =>
          m.menu === '⚙️ 初期設定・メンテナンス' &&
          m.label === '↕️ 連携台帳を受診日昇順に並び替え' &&
          m.fnName === 'sortCurrentLedgerSheetManual'
      ),
      'メンテナンスメニューに「↕️ 連携台帳を受診日昇順に並び替え」が追加されていること'
    );

    recordPass(
      '実運用ブラッシュアップ⑤ 台帳Q列ハイライト＆未返書・FAX未送信一覧ダッシュボード構築',
      '台帳Q列に入力規則と未送信ハイライト(#FFF2CC)が設定され、📋 未返書・FAX未送信一覧タブにKPI・医師別13名動的集計・横並びFILTER/SORT数式・3段階条件付き書式・新メニュー2項目が正しく構築されること'
    );
  }
}

// ============================================================================
// 4-10. PR #13 検証（医師13名体制化：渡部暁夫・矢野勝巳追加、未登録医師の事前警告＆
//       kintone/台帳R列退避一貫性、ダッシュボード13名動的レイアウト衝突防止）
// ============================================================================
{
  // --------------------------------------------------------------------------
  // ① 渡部暁夫（内科）・矢野勝巳（整形外科）の正規化・略称・誤字・前方/後方/過去移行
  // --------------------------------------------------------------------------
  {
    const watanabeCases = ['渡部暁夫', '渡部 暁夫', '渡部　暁夫', '渡部', '渡部先生', 'Dr.渡部', '渡部医師'];
    watanabeCases.forEach((rawDoc) => {
      const res = sandbox.normalizeOurDeptAndDoctor('', rawDoc, '', '');
      assert.strictEqual(res.doctor, '渡部暁夫', `「${rawDoc}」が「渡部暁夫」に正規化されること`);
      assert.strictEqual(res.dept, '内科', `「${rawDoc}」の診療科が「内科」に補完されること`);
      assert.strictEqual(res.extraNote, '', `「${rawDoc}」で extraNote が空であること`);
    });

    const yanoCases = ['矢野勝巳', '矢野 勝巳', '矢野', '矢野先生', 'Dr.矢野', '矢野勝己', '矢野 勝己 医師'];
    yanoCases.forEach((rawDoc) => {
      const res = sandbox.normalizeOurDeptAndDoctor('', rawDoc, '', '');
      assert.strictEqual(res.doctor, '矢野勝巳', `「${rawDoc}」が「矢野勝巳」に正規化されること`);
      assert.strictEqual(res.dept, '整形外科', `「${rawDoc}」の診療科が「整形外科」に補完されること`);
      assert.strictEqual(res.extraNote, '', `「${rawDoc}」で extraNote が空であること`);
    });

    // 前方・後方の展開〜一括実行で kintone POST および年度別台帳の両方へ空欄にならず記録されること
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    sandbox.setupAllSheets();
    const inputSheet = ss.getSheetByName('紹介・逆紹介入力');
    ss.getSheetByName('施設マスター').getRange(2, 1, 1, 7).setValues([
      ['KEY-DOC13-01', 'ダミー13名病院', '佐賀県ダミー市', '0952-00-1313', '', '', ''],
    ]);

    const json13 = JSON.stringify([
      {
        受診日: '2026-10-21',
        患者ID: '97001',
        患者氏名: 'ダミー後方渡部',
        連携フェーズ: '後方（逆紹介・送出）',
        '受入・送出形態': '外来',
        連携先施設名: 'ダミー13名病院',
        連携先医師名: 'ダミー紹介医A',
        当院担当診療科: '内科',
        担当医師: '渡部暁夫',
      },
      {
        受診日: '2026-10-22',
        患者ID: '97002',
        患者氏名: 'ダミー前方渡部略称',
        連携フェーズ: '前方（紹介・受入）',
        '受入・送出形態': '外来',
        連携先施設名: 'ダミー13名病院',
        連携先医師名: 'ダミー紹介医A',
        当院担当診療科: '',
        担当医師: '渡部',
      },
      {
        受診日: '2026-10-23',
        患者ID: '97003',
        患者氏名: 'ダミー後方矢野誤字',
        連携フェーズ: '後方（逆紹介・送出）',
        '受入・送出形態': '外来',
        連携先施設名: 'ダミー13名病院',
        連携先医師名: 'ダミー紹介医B',
        当院担当診療科: '',
        担当医師: '矢野勝己',
      },
      {
        受診日: '2026-10-24',
        患者ID: '97004',
        患者氏名: 'ダミー前方矢野略称',
        連携フェーズ: '前方（紹介・受入）',
        '受入・送出形態': '入院',
        連携先施設名: 'ダミー13名病院',
        連携先医師名: 'ダミー紹介医B',
        当院担当診療科: '整形外科',
        担当医師: '矢野',
      },
    ]);
    sandbox.expandJsonAndMatchLedger(json13, ss);

    // 展開時点で4列とも正規医師扱いなので14行目に未登録警告メモ・黄色背景が付かないこと
    [3, 4, 5, 6].forEach((col) => {
      assert.strictEqual(inputSheet.getRange(14, col).getNote(), '', `col ${col} の14行目に不要な警告メモが付かないこと`);
      assert.strictEqual(inputSheet.getRange(14, col).getBackground(), '', `col ${col} の14行目に不要な警告背景色が付かないこと`);
    });

    state.httpRequests.length = 0;
    sandbox.executeBatchProcess();

    const postReq = state.httpRequests.find(
      (r) => r.url.includes('/k/v1/records.json') && String(r.options.method).toLowerCase() === 'post'
    );
    assert(postReq, 'kintone POST が送信されること');
    const posted = postReq.parsedPayload.records;
    assert.strictEqual(posted.length, 4, '4件すべてPOSTされること');

    const findPosted = (pid) => posted.find((r) => r['患者ID'].value === pid);
    ['97001', '97002'].forEach((pid) => {
      assert.strictEqual(findPosted(pid)['当院担当診療科'].value, '内科', `kintone POST ${pid} の診療科が「内科」であること`);
      assert.strictEqual(findPosted(pid)['担当医師'].value, '渡部暁夫', `kintone POST ${pid} の担当医師が「渡部暁夫」であること`);
    });
    ['97003', '97004'].forEach((pid) => {
      assert.strictEqual(findPosted(pid)['当院担当診療科'].value, '整形外科', `kintone POST ${pid} の診療科が「整形外科」であること`);
      assert.strictEqual(findPosted(pid)['担当医師'].value, '矢野勝巳', `kintone POST ${pid} の担当医師が「矢野勝巳」であること`);
    });

    const ledgerSheet = ss.getSheetByName(sandbox.getLedgerSheetName(2026));
    const ledgerVals = ledgerSheet.getRange(2, 1, 4, 18).getValues();
    const findLedger = (pid) => ledgerVals.find((r) => r[3] === pid);
    ['97001', '97002'].forEach((pid) => {
      assert.strictEqual(findLedger(pid)[11], '内科', `台帳L列 ${pid} が「内科」であること`);
      assert.strictEqual(findLedger(pid)[12], '渡部暁夫', `台帳M列 ${pid} が「渡部暁夫」で空欄にならないこと`);
    });
    ['97003', '97004'].forEach((pid) => {
      assert.strictEqual(findLedger(pid)[11], '整形外科', `台帳L列 ${pid} が「整形外科」であること`);
      assert.strictEqual(findLedger(pid)[12], '矢野勝巳', `台帳M列 ${pid} が「矢野勝巳」で空欄にならないこと`);
    });

    // 過去データ移行 transformPastSheetRow でも渡部暁夫・矢野勝巳が正しく変換されること
    const masterList = sandbox.loadFacilityMasterList(ss);
    const pastWatanabe = sandbox.transformPastSheetRow(
      ['2026-10-21', '97011', 'ダミー過去渡部', 'ダミー13名病院', '内科', 'ダミー紹介医A', '外来', '', '渡部 暁夫', '', '', '', '逆紹介', ''],
      masterList
    );
    const pastYano = sandbox.transformPastSheetRow(
      ['2026-10-22', '97012', 'ダミー過去矢野', 'ダミー13名病院', '整形', 'ダミー紹介医B', '外来', '', '矢野勝己', '', '', '', '紹介', ''],
      masterList
    );
    assert.strictEqual(pastWatanabe.rowArray[11], '内科');
    assert.strictEqual(pastWatanabe.rowArray[12], '渡部暁夫');
    assert(!pastWatanabe.rowArray[15].includes('旧/他担当医'), '過去移行で渡部暁夫が退避扱いにならないこと');
    assert.strictEqual(pastYano.rowArray[11], '整形外科');
    assert.strictEqual(pastYano.rowArray[12], '矢野勝巳');
    assert(!pastYano.rowArray[15].includes('旧/他担当医'), '過去移行で矢野勝巳が退避扱いにならないこと');

    recordPass(
      '医師13名化① 渡部暁夫（内科）・矢野勝巳（整形外科）追加＆表記揺れ補正',
      '前方・後方・過去移行のすべてで「渡部暁夫（渡部/渡部 暁夫）」が内科／渡部暁夫、「矢野勝巳（矢野/矢野勝己）」が整形外科／矢野勝巳としてkintoneおよび台帳へ空欄なく登録されること'
    );
  }

  // --------------------------------------------------------------------------
  // ② 未登録医師の入力シート事前警告・解除＆kintone/台帳R列一貫退避
  // --------------------------------------------------------------------------
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    sandbox.setupAllSheets();
    const inputSheet = ss.getSheetByName('紹介・逆紹介入力');
    ss.getSheetByName('施設マスター').getRange(2, 1, 1, 7).setValues([
      ['KEY-DOC13-02', 'ダミー警告病院', '佐賀県ダミー市', '0952-00-1414', '', '', ''],
    ]);

    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        {
          受診日: '2026-10-25',
          患者ID: '98001',
          患者氏名: 'ダミー未登録医A',
          連携フェーズ: '後方（逆紹介・送出）',
          '受入・送出形態': '外来',
          連携先施設名: 'ダミー警告病院',
          連携先医師名: 'ダミー紹介医X',
          当院担当診療科: '内科',
          担当医師: '非常勤太郎',
          '備考・連絡事項': '紹介メモあり',
        },
        {
          受診日: '2026-10-26',
          患者ID: '98002',
          患者氏名: 'ダミー修正対象B',
          連携フェーズ: '前方（紹介・受入）',
          '受入・送出形態': '外来',
          連携先施設名: 'ダミー警告病院',
          連携先医師名: 'ダミー紹介医X',
          当院担当診療科: '内科',
          担当医師: '未登録花子',
        },
      ]),
      ss
    );

    // 展開直後: 14行目に薄黄色(#FFF2CC)背景＋警告メモが付くこと
    const col3Note = inputSheet.getRange(14, 3).getNote();
    const col3Bg = inputSheet.getRange(14, 3).getBackground();
    assert.strictEqual(col3Bg.toUpperCase(), '#FFF2CC', '未登録医師の14行目背景色が #FFF2CC であること');
    assert(
      col3Note.includes('⚠ 登録外の担当医師名（非常勤太郎）です。') &&
        col3Note.includes('kintone・台帳の担当医師は空欄となり、備考欄へ退避されます'),
      '未登録医師の14行目に事前警告メモが付与されること'
    );
    assert.strictEqual(inputSheet.getRange(14, 4).getBackground().toUpperCase(), '#FFF2CC');

    // Col 4 の担当医師を正規医師（渡部暁夫）へ修正して再照合すると14行目の警告メモ＆背景色が自動解除されること
    inputSheet.getRange(14, 4).setValue('渡部暁夫');
    sandbox.reRunFiveLockMatchingForAllColumns();
    assert.strictEqual(inputSheet.getRange(14, 4).getNote(), '', '正規医師修正後の再照合で14行目警告メモがクリアされること');
    assert.strictEqual(inputSheet.getRange(14, 4).getBackground(), '', '正規医師修正後の再照合で14行目背景色が解除されること');
    // Col 3（未修正）の警告は維持されること
    assert.strictEqual(inputSheet.getRange(14, 3).getBackground().toUpperCase(), '#FFF2CC');
    assert(inputSheet.getRange(14, 3).getNote().includes('非常勤太郎'));

    // 一括実行時: 未登録医師（Col 3）は kintone側・台帳R列側の両方に「旧/他担当医:非常勤太郎」が重複なく退避され、M列は空欄であること
    state.httpRequests.length = 0;
    sandbox.executeBatchProcess();

    const postReq = state.httpRequests.find(
      (r) => r.url.includes('/k/v1/records.json') && String(r.options.method).toLowerCase() === 'post'
    );
    const postedUnreg = postReq.parsedPayload.records.find((r) => r['患者ID'].value === '98001');
    assert.strictEqual(postedUnreg['担当医師'], undefined, '未登録医師は kintone 担当医師フィールドを送信しないこと');
    assert.strictEqual(
      postedUnreg['備考・連絡事項'].value,
      '紹介メモあり / 旧/他担当医:非常勤太郎',
      'kintone 備考・連絡事項に退避メモが重複なく記録されること'
    );

    const ledgerSheet = ss.getSheetByName(sandbox.getLedgerSheetName(2026));
    const ledgerVals = ledgerSheet.getRange(2, 1, 2, 18).getValues();
    const ledgerUnreg = ledgerVals.find((r) => r[3] === '98001');
    assert.strictEqual(ledgerUnreg[12], '', '未登録医師の台帳M列は空欄であること');
    assert.strictEqual(
      ledgerUnreg[17],
      '紹介メモあり / 旧/他担当医:非常勤太郎',
      '台帳R列にも kintone と同一の退避メモが重複なく記録されること'
    );

    // 直接 appendRecordsToLedger に未登録医師が渡された経路（過去移行シート手動編集等）でも台帳R列へ退避メモが反映されること
    sandbox.appendRecordsToLedger(
      [
        {
          kintoneRecordId: '9809',
          registeredAt: '2026-10-27 09:00:00',
          visitDate: '2026-10-27',
          patientId: '98009',
          patientName: 'ダミー直接追記',
          phase: '前方（紹介・受入）',
          visitType: '外来',
          lookupKey: 'KEY-DOC13-02',
          facilityName: 'ダミー警告病院',
          facilityDept: '内科',
          facilityDoctor: 'ダミー紹介医X',
          ourDept: '内科',
          ourDoctor: '非常勤次郎',
          replyStatus: '未作成',
          replyDate: '',
          firstReportUrl: '',
          faxStatus: '不要',
          remarks: '移行メモ',
        },
      ],
      ss
    );
    const afterDirectVals = ledgerSheet.getRange(2, 1, 3, 18).getValues();
    const directRow = afterDirectVals.find((r) => r[3] === '98009');
    assert.strictEqual(directRow[12], '', '直接追記経路でも未登録医師はM列空欄へ正規化されること');
    assert.strictEqual(
      directRow[17],
      '移行メモ / 旧/他担当医:非常勤次郎',
      '直接追記経路でも台帳R列へ退避メモが確実に記録されること'
    );

    recordPass(
      '医師13名化② 未登録医師の事前警告・解除＆kintone/台帳R列一貫退避',
      '未登録医師の展開時に14行目へ薄黄色(#FFF2CC)＋警告メモが付き、正規医師修正後の再照合で自動解除され、そのまま一括実行／直接追記した場合はkintone・台帳R列の両方へ退避メモが重複なく記録されること'
    );
  }

  // --------------------------------------------------------------------------
  // ③ ダッシュボード13名展開と上段・下段の余白確保（衝突防止）検証
  // --------------------------------------------------------------------------
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    const dashSheet = sandbox.setupUnrepliedDashboardSheet(ss);

    // 渡部暁夫（15行目）・矢野勝巳（16行目）・未割当（17行目）・合計（18行目）
    assert.strictEqual(dashSheet.getRange(15, 6).getValue(), '渡部暁夫', '15行目F列に「渡部暁夫」が描画されること');
    assert.strictEqual(dashSheet.getRange(16, 6).getValue(), '矢野勝巳', '16行目F列に「矢野勝巳」が描画されること');
    assert.strictEqual(dashSheet.getRange(17, 6).getValue(), '未割当（空欄）', '17行目F列に「未割当（空欄）」が描画されること');
    assert.strictEqual(dashSheet.getRange(18, 6).getValue(), '合計', '18行目F列に「合計」が描画されること');
    assert.strictEqual(dashSheet.getRange(18, 7).getFormula(), '=SUM(G4:G17)', 'G18が13名＋未割当すべてをSUM集計すること');
    assert.strictEqual(dashSheet.getRange(18, 8).getFormula(), '=SUM(H4:H17)', 'H18が13名＋未割当すべてをSUM集計すること');
    assert.strictEqual(dashSheet.getRange(18, 9).getFormula(), '=SUM(I4:I17)', 'I18が13名＋未割当すべてをSUM集計すること');

    // 上段合計行(18行目)と下段見出し行(21行目)の間に2行（19行目・20行目）の空き余白があり衝突しないこと
    [19, 20].forEach((blankRow) => {
      for (let col = 1; col <= 23; col++) {
        assert.strictEqual(
          dashSheet.getRange(blankRow, col).getValue(),
          '',
          `余白行(${blankRow}行目, 列${col})が空であり上段・下段が衝突していないこと`
        );
      }
    });
    assert(
      String(dashSheet.getRange(21, 1).getValue()).includes('🚨 未返書一覧'),
      '下段左ブロック見出しが21行目（2行余白後）に配置されること'
    );
    assert(
      String(dashSheet.getRange(21, 15).getValue()).includes('📠 第一報FAX未送信一覧'),
      '下段右ブロック見出しが21行目O列（余白N列を挟んだ後）に配置されること'
    );
    assert(dashSheet.getRange(23, 1).getFormula().includes('FILTER'), 'A23に未返書FILTER/SORT数式が配置されること');
    assert(dashSheet.getRange(23, 15).getFormula().includes('FILTER'), 'O23にFAX未送信FILTER/SORT数式が配置されること');

    recordPass(
      '医師13名化③ ダッシュボード13名動的レイアウト（余白確保・衝突防止）',
      'setupUnrepliedDashboardSheet で渡部暁夫・矢野勝巳を含む全13名＋未割当＋合計行(18行目)が描画され、2行の余白(19〜20行目)を挟んで21行目以降に下段一覧・数式・条件付き書式が衝突なく配置されること'
    );
  }
}

// ============================================================================
// 4-11. PR #14 検証（紹介先診療科7択・前方限定独立項目・入力20行目・台帳S列非破壊拡張）
// ============================================================================
{
  const santeConfig14 = vm.runInContext('SANTE_CONFIG', sandbox);

  // --------------------------------------------------------------------------
  // ① 定数・7択正規化・前方独立送信・台帳S列記録＆受診日昇順ソート追従
  // --------------------------------------------------------------------------
  {
    assert.strictEqual(santeConfig14.INPUT_ROWS.REFERRAL_DEPT, 20, 'INPUT_ROWS.REFERRAL_DEPT が20行目であること');
    assert.strictEqual(santeConfig14.INPUT_LAYOUT.ROWS.REFERRAL_DEPT, 20, 'INPUT_LAYOUT.ROWS.REFERRAL_DEPT が20行目であること');
    assert.strictEqual(santeConfig14.INPUT_LAYOUT.ROWS.REMARKS, 19, '既存19行目(REMARKS)が維持されていること');
    assert.strictEqual(
      santeConfig14.INPUT_ROW_LABELS[15],
      '紹介先診療科（宛先科）',
      '20行目ラベルが「紹介先診療科（宛先科）」であること'
    );
    assert.strictEqual(santeConfig14.LEDGER_COLUMNS.HEADERS.length, 19, '台帳ヘッダーが19列（A〜S列）であること');
    assert.strictEqual(santeConfig14.LEDGER_COLUMNS.HEADERS[18], '紹介先診療科', 'S列(19列目)ヘッダーが「紹介先診療科」であること');
    assert.strictEqual(santeConfig14.LEDGER_COLUMNS.INDEX.REFERRAL_DEPT, 18);
    assert.strictEqual(santeConfig14.LEDGER_COLUMNS.COL_NUM.REFERRAL_DEPT, 19);

    // 7択正規化ルール網羅検証（前方 / phase省略 / 後方・返書）
    const normCases = [
      ['放射線科・検査', '前方（紹介・受入）', '放射線科・検査'],
      ['頭部MRI検査依頼', '前方（紹介・受入）', '放射線科・検査'],
      ['CT読影', '前方（紹介・受入）', '放射線科・検査'],
      ['腹部エコー', undefined, '放射線科・検査'],
      ['上部内視鏡', '前方（紹介・受入）', '放射線科・検査'],
      ['画像診断科', '前方（紹介・受入）', '放射線科・検査'],
      ['指定なし（担当医・救急等）', '前方（紹介・受入）', '指定なし（担当医・救急等）'],
      ['担当医御侍史', '前方（紹介・受入）', '指定なし（担当医・救急等）'],
      ['救急外来', '前方（紹介・受入）', '指定なし（担当医・救急等）'],
      ['御机下', '前方（紹介・受入）', '指定なし（担当医・救急等）'],
      ['一般外来', '前方（紹介・受入）', '指定なし（担当医・救急等）'],
      ['未指定', '前方（紹介・受入）', '指定なし（担当医・救急等）'],
      ['血管外科', '前方（紹介・受入）', '血管外科'],
      ['血外', '前方（紹介・受入）', '血管外科'],
      ['脳神経外科', '前方（紹介・受入）', '脳神経内科外科'],
      ['脳血管内科', '前方（紹介・受入）', '脳神経内科外科'],
      ['神経内科', '前方（紹介・受入）', '脳神経内科外科'],
      ['脳外', '前方（紹介・受入）', '脳神経内科外科'],
      ['脳内', '前方（紹介・受入）', '脳神経内科外科'],
      ['整形', '前方（紹介・受入）', '整形外科'],
      ['リハ科', '前方（紹介・受入）', 'リハビリテーション科'],
      ['循環器内科', '前方（紹介・受入）', '内科'],
      ['消化器', '前方（紹介・受入）', '内科'],
      ['呼吸器', '前方（紹介・受入）', '内科'],
      ['総合診療科', '前方（紹介・受入）', '内科'],
      ['皮膚科', '前方（紹介・受入）', ''],
      ['', '前方（紹介・受入）', ''],
      // 後方・返書では入力値に関わらず必ず空文字
      ['内科', '後方（逆紹介・送出）', ''],
      ['放射線科・検査', '後方（逆紹介・送出）', ''],
      ['整形外科', '返書（経過・結果報告）', ''],
    ];
    normCases.forEach(([raw, phase, expected]) => {
      assert.strictEqual(
        sandbox.normalizeReferralDeptOption(raw, phase),
        expected,
        `normalizeReferralDeptOption(${JSON.stringify(raw)}, ${JSON.stringify(phase)}) === ${JSON.stringify(expected)}`
      );
    });

    // 前方3件をJSON展開(20行目)→一括実行→kintone独立送信→台帳S列記録＆受診日昇順ソート追従
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    sandbox.setupAllSheets();
    const inputSheet = ss.getSheetByName('紹介・逆紹介入力');
    ss.getSheetByName('施設マスター').getRange(2, 1, 1, 7).setValues([
      ['KEY-REF14-01', 'ダミー宛先分析病院', '佐賀県ダミー市', '0952-00-1401', '', '', ''],
    ]);

    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        {
          受診日: '2026-10-28',
          患者ID: '99103',
          患者氏名: 'ダミー宛先C',
          連携フェーズ: '前方（紹介・受入）',
          '受入・送出形態': '入院',
          連携先施設名: 'ダミー宛先分析病院',
          連携先診療科: '整形外科',
          連携先医師名: 'ダミー相手医C',
          当院担当診療科: '整形外科',
          担当医師: '矢野勝巳',
          紹介先診療科: 'リハビリテーション科',
        },
        {
          受診日: '2026-10-22',
          患者ID: '99101',
          患者氏名: 'ダミー宛先A',
          連携フェーズ: '前方（紹介・受入）',
          '受入・送出形態': '外来',
          連携先施設名: 'ダミー宛先分析病院',
          連携先診療科: '救急科',
          連携先医師名: 'ダミー相手医A',
          当院担当診療科: '内科',
          担当医師: '渡部暁夫',
          紹介先診療科: '担当医御侍史',
        },
        {
          受診日: '2026-10-25',
          患者ID: '99102',
          患者氏名: 'ダミー宛先B',
          連携フェーズ: '前方（紹介・受入）',
          '受入・送出形態': '検査',
          連携先施設名: 'ダミー宛先分析病院',
          連携先診療科: '内科',
          連携先医師名: 'ダミー相手医B',
          当院担当診療科: '脳神経内科外科',
          担当医師: '溝上泰一朗',
          紹介先診療科: '頭部MRI検査依頼',
        },
      ]),
      ss
    );

    assert.strictEqual(inputSheet.getRange(20, 3).getValue(), 'リハビリテーション科', 'Col C 20行目に「リハビリテーション科」が展開されること');
    assert.strictEqual(inputSheet.getRange(20, 4).getValue(), '指定なし（担当医・救急等）', 'Col D 20行目に「指定なし（担当医・救急等）」が展開されること');
    assert.strictEqual(inputSheet.getRange(20, 5).getValue(), '放射線科・検査', 'Col E 20行目に「放射線科・検査」が展開されること');
    const row20Validation = inputSheet.getRange(20, 3).getDataValidation();
    assert.deepStrictEqual(
      Array.from(row20Validation.listValues),
      Array.from(santeConfig14.KINTONE.REFERRAL_DEPT_OPTIONS),
      '入力シート20行目に7択プルダウン入力規則が設定されること'
    );

    state.httpRequests.length = 0;
    sandbox.executeBatchProcess();

    const postReq = state.httpRequests.find(
      (r) => r.url.includes('/k/v1/records.json') && String(r.options.method).toLowerCase() === 'post'
    );
    const posted = postReq.parsedPayload.records;
    const recB = posted.find((r) => r['患者ID'].value === '99102');
    assert.strictEqual(recB['連携先診療科'].value, '内科', '連携先診療科（相手科）が独立送信されること');
    assert.strictEqual(recB['当院担当診療科'].value, '脳神経内科外科', '当院担当診療科（実対応科）が独立送信されること');
    assert.strictEqual(recB['紹介先診療科'].value, '放射線科・検査', '紹介先診療科（宛先科）が独立送信されること');

    const recA = posted.find((r) => r['患者ID'].value === '99101');
    assert.strictEqual(recA['紹介先診療科'].value, '指定なし（担当医・救急等）');
    assert.strictEqual(recA['当院担当診療科'].value, '内科');

    const recC = posted.find((r) => r['患者ID'].value === '99103');
    assert.strictEqual(recC['紹介先診療科'].value, 'リハビリテーション科');
    assert.strictEqual(recC['当院担当診療科'].value, '整形外科');

    // 台帳は受診日昇順(10-22 -> 10-25 -> 10-28)にソートされ、S列(19列目)も各行に正しく追従していること
    const ledgerSheet = ss.getSheetByName(sandbox.getLedgerSheetName(2026));
    const sortedLedgerRows = ledgerSheet.getRange(2, 1, 3, 19).getValues();
    assert.deepStrictEqual(
      sortedLedgerRows.map((r) => `${r[2]}:${r[3]}:${r[18]}`),
      [
        '2026-10-22:99101:指定なし（担当医・救急等）',
        '2026-10-25:99102:放射線科・検査',
        '2026-10-28:99103:リハビリテーション科',
      ],
      '受診日昇順ソート時に台帳S列（紹介先診療科）が置き去りにならず正しく追従すること'
    );

    recordPass(
      '紹介先診療科7択化① 7択正規化・前方独立送信・台帳S列記録＆ソート追従',
      '紹介先診療科（7択・入力20行目・台帳S列）が連携先診療科・当院担当診療科と独立して正規化・kintone送信・S列記録され、受診日昇順ソートにも追従すること'
    );
  }

  // --------------------------------------------------------------------------
  // ② 後方（逆紹介・送出）強制空欄＆連携先診療科からのねじれ流用廃止＆過去移行空欄維持
  // --------------------------------------------------------------------------
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    sandbox.setupAllSheets();
    const inputSheet = ss.getSheetByName('紹介・逆紹介入力');
    ss.getSheetByName('施設マスター').getRange(2, 1, 1, 7).setValues([
      ['KEY-REF14-02', 'ダミー後方送り先病院', '佐賀県ダミー市', '0952-00-1402', '', '', ''],
    ]);

    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        {
          受診日: '2026-10-29',
          患者ID: '99201',
          患者氏名: 'ダミー後方患者',
          連携フェーズ: '後方（逆紹介・送出）',
          '受入・送出形態': '外来',
          連携先施設名: 'ダミー後方送り先病院',
          連携先診療科: '循環器内科',
          連携先医師名: 'ダミー送り先医',
          当院担当診療科: '内科',
          担当医師: '渡部暁夫',
          紹介先診療科: '内科', // 後方に混入していても展開時点で強制空欄になること
        },
      ]),
      ss
    );

    assert.strictEqual(inputSheet.getRange(11, 3).getValue(), '循環器内科', '後方の11行目（連携先診療科）はそのまま展開されること');
    assert.strictEqual(inputSheet.getRange(20, 3).getValue(), '', '後方の20行目（紹介先診療科）は展開時点で強制空欄になること');

    // 仮にユーザーが入力シート20行目へ「内科」を手入力しても一括実行時に強制空欄となること
    inputSheet.getRange(20, 3).setValue('内科');
    state.httpRequests.length = 0;
    sandbox.executeBatchProcess();

    const postReq = state.httpRequests.find(
      (r) => r.url.includes('/k/v1/records.json') && String(r.options.method).toLowerCase() === 'post'
    );
    const postedBack = postReq.parsedPayload.records[0];
    assert.strictEqual(postedBack['連携先診療科'].value, '循環器内科', '後方の送り先科は連携先診療科へ送信されること');
    assert.strictEqual(postedBack['紹介先診療科'], undefined, '後方のkintone POSTペイロードに紹介先診療科が含まれないこと');

    const ledgerSheet = ss.getSheetByName(sandbox.getLedgerSheetName(2026));
    assert.strictEqual(ledgerSheet.getRange(2, 10).getValue(), '循環器内科', '台帳J列（連携先診療科）が「循環器内科」であること');
    assert.strictEqual(ledgerSheet.getRange(2, 19).getValue(), '', '台帳S列（紹介先診療科）が後方で必ず空欄であること');

    // ねじれ解消確認: 前方で referralDept 空・facilityDept='整形外科' のとき facilityDept が流用されないこと
    const noTwistPayload = sandbox.buildKintonePostRecordPayload({
      visitDate: '2026-10-29',
      patientId: '99202',
      patientName: 'ダミー分離確認',
      phase: '前方（紹介・受入）',
      visitType: '外来',
      facilityDept: '整形外科',
      referralDept: '',
    });
    assert.strictEqual(noTwistPayload['連携先診療科'].value, '整形外科');
    assert.strictEqual(
      noTwistPayload['紹介先診療科'],
      undefined,
      'referralDept 空のとき facilityDept（連携先診療科）を紹介先診療科へ流用しないこと'
    );

    // 過去移行 transformPastSheetRow は前方・後方とも referralDept='' を維持すること
    const masterList = sandbox.loadFacilityMasterList(ss);
    const pastFwd = sandbox.transformPastSheetRow(
      ['2026-10-29', '99203', 'ダミー過去前方', 'ダミー後方送り先病院', '整形外科', 'ダミー相手医', '外来', '内科', '渡部暁夫', '', '', '', '紹介', ''],
      masterList
    );
    const pastBwd = sandbox.transformPastSheetRow(
      ['2026-10-29', '99204', 'ダミー過去後方', 'ダミー後方送り先病院', '内科', 'ダミー相手医', '外来', '内科', '渡部暁夫', '', '', '', '逆紹介', ''],
      masterList
    );
    assert.strictEqual(pastFwd.rowArray[9], '', '過去移行の前方で紹介先診療科が空欄維持されること');
    assert.strictEqual(pastBwd.rowArray[9], '', '過去移行の後方で紹介先診療科が空欄維持されること');

    recordPass(
      '紹介先診療科7択化② 後方強制空欄・連携先診療科との分離・過去移行空欄維持',
      '後方（逆紹介・送出）ではJSON・20行目手入力に関わらず紹介先診療科が強制空欄（kintone送信なし・S列空欄）となり、facilityDept流用廃止および過去移行空欄維持が正常動作すること'
    );
  }

  // --------------------------------------------------------------------------
  // ③ 20行目クリア・左詰め保持・手動全リセット＆既存18列台帳へのS列非破壊補完
  // --------------------------------------------------------------------------
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    sandbox.setupAllSheets();
    const inputSheet = ss.getSheetByName('紹介・逆紹介入力');
    ss.getSheetByName('施設マスター').getRange(2, 1, 3, 7).setValues([
      ['KEY-REF14-03', 'ダミー完全一致病院', '佐賀県ダミー市', '0952-00-1403', '', '', ''],
      ['KEY-REF14-04', '○○部分一致病院', '佐賀県ダミー市', '0952-00-1404', '', '', ''],
      ['KEY-REF14-05', '△△部分一致病院', '佐賀県ダミー市', '0952-00-1405', '', '', ''],
    ]);

    // Col C: 完全一致（一括実行で自動クリア対象）、Col D: 部分一致保留（左詰め残存対象）
    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        {
          受診日: '2026-10-30',
          患者ID: '99301',
          患者氏名: 'ダミー自動クリア',
          連携フェーズ: '前方（紹介・受入）',
          '受入・送出形態': '外来',
          連携先施設名: 'ダミー完全一致病院',
          当院担当診療科: '内科',
          担当医師: '渡部暁夫',
          紹介先診療科: '放射線科・検査',
        },
        {
          受診日: '2026-10-30',
          患者ID: '99302',
          患者氏名: 'ダミー左詰め残存',
          連携フェーズ: '前方（紹介・受入）',
          '受入・送出形態': '外来',
          連携先施設名: '部分一致病院', // partial により自動クリア対象外
          当院担当診療科: '内科',
          担当医師: '渡部暁夫',
          紹介先診療科: '指定なし（担当医・救急等）',
        },
      ]),
      ss
    );

    state.httpRequests.length = 0;
    sandbox.executeBatchProcess();

    // Col C がクリアされ、Col D が Col C へ左詰めされ20行目も保持・旧Col D 20行目は空であること
    assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー左詰め残存', '未完了列がC列へ左詰めされること');
    assert.strictEqual(
      inputSheet.getRange(20, 3).getValue(),
      '指定なし（担当医・救急等）',
      '左詰め後も20行目（紹介先診療科）の値が保持されること'
    );
    assert.strictEqual(inputSheet.getRange(20, 4).getValue(), '', '元のD列20行目が漏れなくクリアされること');

    // 手動フルリセット（YES）で20行目の値は消去され、標準範囲C列には7択プルダウンが再適用されること
    state.uiAlertResponse = 'YES';
    const resetRes = sandbox.resetInputSheetAllColumns(ss);
    assert.strictEqual(resetRes.reset, true);
    assert.strictEqual(inputSheet.getRange(20, 3).getValue(), '', '全リセットで20行目の値も消去されること');
    assert.deepStrictEqual(
      Array.from(inputSheet.getRange(20, 3).getDataValidation().listValues),
      Array.from(santeConfig14.KINTONE.REFERRAL_DEPT_OPTIONS),
      '全リセット後に標準範囲C列の20行目へ7択プルダウンが維持されること'
    );

    // 既存18列台帳（S1空・A2:R2に既存データあり）への setupAllSheets 非破壊補完テスト
    const ssLegacy = new MockSpreadsheet();
    state.activeSpreadsheet = ssLegacy;
    const legacyLedgerName = sandbox.getLedgerSheetName();
    const legacyLedger = ssLegacy.insertSheet(legacyLedgerName);
    const headers18 = Array.from(santeConfig14.LEDGER_COLUMNS.HEADERS).slice(0, 18);
    legacyLedger.getRange(1, 1, 1, 18).setValues([headers18]);
    const existingRow18 = [
      '777',
      '2026-09-01 09:00:00',
      '2026-09-01',
      'P77777',
      'ダミー既存91件保護',
      '前方（紹介・受入）',
      '外来',
      'KEY-LEG-01',
      'ダミー既存病院',
      '内科',
      'ダミー既存医',
      '内科',
      '渡部暁夫',
      '未作成',
      '',
      '',
      '不要',
      '既存備考保持',
    ];
    legacyLedger.getRange(2, 1, 1, 18).setValues([existingRow18]);

    sandbox.setupAllSheets();

    assert.strictEqual(legacyLedger.getRange(1, 19).getValue(), '紹介先診療科', '既存18列台帳のS1へ「紹介先診療科」ヘッダーが非破壊補完されること');
    assert.deepStrictEqual(
      legacyLedger.getRange(2, 1, 1, 18).getValues()[0],
      existingRow18,
      '既存台帳のA2:R2データが1セルも破壊されず完全維持されること'
    );
    assert.deepStrictEqual(
      Array.from(legacyLedger.getRange(2, 19).getDataValidation().listValues),
      Array.from(santeConfig14.KINTONE.REFERRAL_DEPT_OPTIONS),
      '既存台帳のS列（19列目）へ7択プルダウン入力規則が設定されること'
    );
    const legacyInput = ssLegacy.getSheetByName('紹介・逆紹介入力');
    assert.strictEqual(legacyInput.getRange(20, 2).getValue(), '紹介先診療科（宛先科）', '入力シートB20へ20行目ラベルが補完されること');
    assert.deepStrictEqual(
      Array.from(legacyInput.getRange(20, 3).getDataValidation().listValues),
      Array.from(santeConfig14.KINTONE.REFERRAL_DEPT_OPTIONS),
      '入力シート20行目へ7択プルダウン入力規則が設定されること'
    );

    recordPass(
      '紹介先診療科7択化③ 20行目クリア・左詰め・全リセット＆既存18列台帳S列非破壊補完',
      '完了列クリア・左詰め・手動フルリセットで20行目が漏れなく処理され、既存18列台帳に対するsetupAllSheetsでA〜R列データ無変更のままS1ヘッダーとS列7択プルダウンが補完されること'
    );
  }
}

// ============================================================================
// 4-12. PR #15 (Phase 1-A) 検証
//   ① 年度跨ぎダッシュボード・IFERROR/IFNA撤廃・4月1日自動生成・年度ズレ自動再構築
//   ② 50行小規模シートでの範囲外エラー防止
//   ③ 左詰めクリア2D配列バッチ復元＆空列・残列0・手動フルリセット完全白紙化
//   ④ 5行目ラベル明確化＆入力・台帳全選択肢プルダウン完備（台帳F列2択限定）
//   ⑤ システム稼働ヘルスチェック（秘匿値・PHI完全非出力）＆カスタムメニュー整理
// ============================================================================
{
  const santeConfig15 = vm.runInContext('SANTE_CONFIG', sandbox);

  // --------------------------------------------------------------------------
  // ① 年度跨ぎダッシュボード（単年度／2年度）・IFERROR/IFNA撤廃・4月1日自動生成・年度ズレ自動追従
  // --------------------------------------------------------------------------
  {
    // (a) 前年度シート不在時（単年度モード）＆ 4月1日に当年度台帳が未存在でも自動作成してエラーにならないこと
    const ssSingle = new MockSpreadsheet();
    state.activeSpreadsheet = ssSingle;
    const april1Fy2027 = new Date('2027-04-01T00:30:00+09:00');
    assert.strictEqual(ssSingle.getSheetByName('2027年度_連携台帳'), null, '初期状態では2027年度台帳が未存在であること');

    // 列数が少ない(10列)ダッシュボードシートでも自動拡張されて左右衝突しないこと
    const narrowDash = ssSingle.insertSheet('📋 未返書・FAX未送信一覧', {
      maxRows: 60,
      maxCols: 10,
      strictBounds: true,
    });
    const dashSingle = sandbox.setupUnrepliedDashboardSheet(ssSingle, april1Fy2027);
    assert.strictEqual(dashSingle, narrowDash);
    assert(ssSingle.getSheetByName('2027年度_連携台帳'), 'setupUnrepliedDashboardSheet が未存在の当年度台帳(2027年度_連携台帳)を自動作成すること');
    assert(narrowDash.getMaxColumns() >= 23, '列数不足ダッシュボードが23列以上（A〜W列）へ自動拡張されること');
    assert.strictEqual(
      dashSingle.getRange(9, 3).getValue(),
      '基準年度: 2027年度（2027年度_連携台帳のみ）',
      '単年度モード時の9行目メタセルに基準年度と当年度のみ構成が記録されること'
    );

    const kpiD5Single = dashSingle.getRange(5, 4).getFormula();
    const kpiD8Single = dashSingle.getRange(8, 4).getFormula();
    assert(
      kpiD5Single.includes("'2027年度_連携台帳'") && !kpiD5Single.includes('2026年度_連携台帳'),
      '前年度不在時のKPI D5が当年度台帳のみを参照し不存在の前年度を参照しないこと'
    );
    assert(
      kpiD8Single.includes("'2027年度_連携台帳'") && !kpiD8Single.includes('2026年度_連携台帳'),
      '前年度不在時のKPI D8が当年度台帳のみを参照すること'
    );

    const unrepliedSingle = dashSingle.getRange(23, 1).getFormula();
    const faxSingle = dashSingle.getRange(23, 15).getFormula();
    assert(
      !unrepliedSingle.startsWith('=IFERROR(') &&
        !unrepliedSingle.includes('IFNA') &&
        (unrepliedSingle.match(/IFERROR\(/g) || []).length === 1 &&
        unrepliedSingle.includes('d,INDEX(f,0,3)') &&
        unrepliedSingle.includes('IF(ISERROR(d),d,IF(d="","",IFERROR(INT(TODAY()-VALUE(d)),"")))'),
      '未返書一覧数式は外側IFERROR/IFNA不使用かつ経過日数のみISERROR透過＋不正日付変換失敗時の内側IFERROR("","")を持つこと'
    );
    assert(!faxSingle.includes('IFERROR') && !faxSingle.includes('IFNA'), 'FAX未送信一覧数式にIFERROR/IFNAが含まれないこと');
    assert(unrepliedSingle.startsWith('=IF($D$5=0,"🎉 現在、未返書はありません",LET(all,'), '未返書一覧がIF($D$5=0,...,LET(...))形式であること');
    assert(faxSingle.startsWith('=IF($D$8=0,"✅ 未送信の第一報FAXはありません",LET(all,'), 'FAX未送信一覧がIF($D$8=0,...,LET(...))形式であること');
    assert(
      unrepliedSingle.includes(`HSTACK('2027年度_連携台帳'!A2:R,ARRAYFORMULA(IF(ROW('2027年度_連携台帳'!A2:A),"2027年度_連携台帳")))`) &&
        !unrepliedSingle.includes('VSTACK('),
      '前年度不在時は行数を揃えた台帳名配列のHSTACKのみでVSTACKを使わないこと'
    );
    assert(
      faxSingle.includes('CHOOSECOLS(f,3,7,4,5,9,13,16,1,19)'),
      'FAX未送信一覧数式がkintoneレコードID(col1)と対象台帳名(col19)を含む9列を抽出すること'
    );

    // (b) 前年度台帳が存在する場合（2年度統合モード）
    sandbox.getOrCreateLedgerSheet(2026, ssSingle);
    const dashTwoFy = sandbox.setupUnrepliedDashboardSheet(ssSingle, april1Fy2027);
    assert.strictEqual(
      dashTwoFy.getRange(9, 3).getValue(),
      '基準年度: 2027年度（2027年度_連携台帳＋2026年度_連携台帳）',
      '前年度存在時の9行目メタセルに2年度構成が記録されること'
    );
    const kpiD5Two = dashTwoFy.getRange(5, 4).getFormula();
    const kpiD8Two = dashTwoFy.getRange(8, 4).getFormula();
    const docG4Two = dashTwoFy.getRange(4, 7).getFormula();
    const docH17Two = dashTwoFy.getRange(17, 8).getFormula();
    assert(
      kpiD5Two.includes("'2027年度_連携台帳'") && kpiD5Two.includes("'2026年度_連携台帳'"),
      '2年度統合時のKPI D5が当年度COUNTIFS＋前年度COUNTIFSを合算すること'
    );
    assert(
      kpiD8Two.includes("'2027年度_連携台帳'") && kpiD8Two.includes("'2026年度_連携台帳'"),
      '2年度統合時のKPI D8が当年度＋前年度を合算すること'
    );
    assert(
      docG4Two.includes("'2027年度_連携台帳'") && docG4Two.includes("'2026年度_連携台帳'"),
      '担当医師別集計（常勤・非常勤13名）が当年度＋前年度COUNTIFSを合算すること'
    );
    assert(
      docH17Two.includes("'2027年度_連携台帳'") && docH17Two.includes("'2026年度_連携台帳'"),
      '担当医師別集計（未割当行）も当年度＋前年度COUNTIFSを合算すること'
    );

    const unrepliedTwo = dashTwoFy.getRange(23, 1).getFormula();
    const faxTwo = dashTwoFy.getRange(23, 15).getFormula();
    const expectedVstack =
      `VSTACK(HSTACK('2027年度_連携台帳'!A2:R,ARRAYFORMULA(IF(ROW('2027年度_連携台帳'!A2:A),"2027年度_連携台帳"))),` +
      `HSTACK('2026年度_連携台帳'!A2:R,ARRAYFORMULA(IF(ROW('2026年度_連携台帳'!A2:A),"2026年度_連携台帳"))))`;
    assert(
      unrepliedTwo.includes(`LET(all,${expectedVstack},f,FILTER(all,`) &&
        unrepliedTwo.match(/FILTER\(/g).length === 1 &&
        !unrepliedTwo.startsWith('=IFERROR(') &&
        !unrepliedTwo.includes('IFNA') &&
        (unrepliedTwo.match(/IFERROR\(/g) || []).length === 1 &&
        unrepliedTwo.includes('IF(ISERROR(d),d,IF(d="","",IFERROR(INT(TODAY()-VALUE(d)),"")))'),
      '2年度未返書一覧がHSTACK(行数一致台帳名配列)→VSTACK先結合→LET＋1回FILTER/SORT構造で、外側IFERROR/IFNAなし＋経過日数のみISERROR透過＆不正日付ガードを持つこと'
    );
    assert(
      faxTwo.includes(`LET(all,${expectedVstack},f,FILTER(all,INDEX(all,0,17)="未送信"),SORT(CHOOSECOLS(f,3,7,4,5,9,13,16,1,19),1,TRUE))`) &&
        faxTwo.match(/FILTER\(/g).length === 1 &&
        !faxTwo.includes('IFERROR') &&
        !faxTwo.includes('IFNA'),
      'FAX未送信一覧がHSTACK(行数一致台帳名配列)→VSTACK先結合→LET＋1回FILTER/SORT構造でkintoneID・台帳名を含みIFERROR/IFNAなしであること'
    );

    // 左右ブロック非衝突検証（左: A..M=1..13, 余白: N=14, 右: O..W=15..23）
    assert.strictEqual(dashTwoFy.getRange(22, 13).getValue(), '対象台帳名', '左ブロック末尾(M22)が「対象台帳名」であること');
    assert.strictEqual(dashTwoFy.getRange(22, 14).getValue(), '', '余白列(N22)が空で左右が衝突しないこと');
    assert.strictEqual(dashTwoFy.getRange(22, 15).getValue(), '受診日', '右ブロック先頭(O22)が「受診日」であること');
    assert.strictEqual(dashTwoFy.getRange(22, 22).getValue(), 'kintoneレコードID', '右ブロックV22が「kintoneレコードID」であること');
    assert.strictEqual(dashTwoFy.getRange(22, 23).getValue(), '対象台帳名', '右ブロック末尾W22が「対象台帳名」であること');
    const condRanges = dashTwoFy.getConditionalFormatRules().map((r) => r.getRanges()[0]);
    assert(
      condRanges.every((rg) => rg.getColumn() === 1 && rg.numCols === 13),
      '未返書一覧の条件付き書式が対象台帳名を含む13列(A〜M)へ連動し余白列Nや右ブロックO〜Wへ侵食しないこと'
    );

    // (c) ensureDashboardMatchesCurrentFiscalYear による年度ズレ検知・自動再構築・例外隔離・各トリガー/本体連携
    const ssAuto = new MockSpreadsheet();
    state.activeSpreadsheet = ssAuto;
    sandbox.setupAllSheets();
    const dashAuto = ssAuto.getSheetByName('📋 未返書・FAX未送信一覧');
    // あえて旧年度メタへ書き換えて年度ズレを模擬
    dashAuto.getRange(9, 3).setValue('基準年度: 2024年度（2024年度_連携台帳のみ）');

    const checkRebuilt = sandbox.ensureDashboardMatchesCurrentFiscalYear(ssAuto);
    assert.strictEqual(checkRebuilt.rebuilt, true, '基準年度ズレ検知時に自動再構築が走ること');
    assert.strictEqual(checkRebuilt.reason, 'FISCAL_META_MISMATCH');
    assert(
      String(dashAuto.getRange(9, 3).getValue()).includes(`基準年度: ${sandbox.getFiscalYear()}年度`),
      '再構築後に現在年度のメタ表示へ最新化されていること'
    );
    const checkUpToDate = sandbox.ensureDashboardMatchesCurrentFiscalYear(ssAuto);
    assert.strictEqual(checkUpToDate.rebuilt, false, '整合済みの場合は不要な再構築を行わないこと');

    // 前年度シート新設による構成ズレを expandJsonAndMatchLedger 経由で自動検知・再構築
    sandbox.getOrCreateLedgerSheet(sandbox.getFiscalYear() - 1, ssAuto);
    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        {
          受診日: '2026-10-31',
          患者ID: '99501',
          患者氏名: 'ダミー年度追従患者',
          連携フェーズ: '前方（紹介・受入）',
          '受入・送出形態': '外来',
          連携先施設名: 'ダミー病院A',
        },
      ]),
      ssAuto
    );
    assert(
      String(dashAuto.getRange(9, 3).getValue()).includes('＋'),
      'expandJsonAndMatchLedger 実行時に前年度シート追加のズレが自動検知され2年度構成へ更新されること'
    );

    // executeBatchProcess 経由でもダッシュボード年度ズレが自動修復されること
    dashAuto.getRange(9, 3).setValue('基準年度: 2022年度（2022年度_連携台帳のみ）');
    state.httpRequests.length = 0;
    sandbox.executeBatchProcess();
    assert(
      String(dashAuto.getRange(9, 3).getValue()).includes(`基準年度: ${sandbox.getFiscalYear()}年度`),
      'executeBatchProcess 経由でもダッシュボード年度ズレが自動修復されること'
    );

    // 定期リマインド runScheduledUnrepliedReminder でも年度ズレが自動修復されること
    dashAuto.getRange(9, 3).setValue('基準年度: 2023年度（2023年度_連携台帳のみ）');
    sandbox.runScheduledUnrepliedReminder();
    assert(
      String(dashAuto.getRange(9, 3).getValue()).includes(`基準年度: ${sandbox.getFiscalYear()}年度`),
      'runScheduledUnrepliedReminder 経由でもダッシュボード年度ズレが自動修復されること'
    );

    // 施設マスター定期同期 runScheduledFacilityMasterSync でも年度ズレが自動修復されること
    const savedMasterToken = state.props.KINTONE_API_TOKEN_MASTER;
    const savedKintoneResp = state.kintoneResponseBody;
    try {
      state.props.KINTONE_API_TOKEN_MASTER = 'dummy-master-token-p15';
      state.kintoneResponseBody = JSON.stringify({
        records: [
          {
            レコード番号: { value: '1' },
            更新用キー: { value: 'KEY-SYNC-P15' },
            施設名: { value: 'ダミー同期病院' },
            '法人名・会社名': { value: '' },
            住所: { value: 'ダミー市' },
            FAX番号: { value: '0952-00-9999' },
          },
        ],
      });
      dashAuto.getRange(9, 3).setValue('基準年度: 2021年度（2021年度_連携台帳のみ）');
      sandbox.runScheduledFacilityMasterSync();
      assert(
        String(dashAuto.getRange(9, 3).getValue()).includes(`基準年度: ${sandbox.getFiscalYear()}年度`),
        'runScheduledFacilityMasterSync 経由でもダッシュボード年度ズレが自動修復されること'
      );
    } finally {
      state.props.KINTONE_API_TOKEN_MASTER = savedMasterToken;
      state.kintoneResponseBody = savedKintoneResp;
    }

    // 万一の例外時でも呼び出し元を止めず try/catch で隔離すること
    const brokenSs = {
      getSheetByName() {
        throw new Error('模擬シート取得障害');
      },
    };
    const isolatedRes = sandbox.ensureDashboardMatchesCurrentFiscalYear(brokenSs);
    assert.strictEqual(isolatedRes.checked, false);
    assert.strictEqual(isolatedRes.reason, 'ERROR_ISOLATED', '例外発生時も呼び出し元へ送出せず安全隔離されること');

    recordPass(
      'PR#15① 年度跨ぎダッシュボード・外側IFERROR/IFNA撤廃＋経過日数ガード・4月1日自動作成・年度ズレ追従',
      '外側IFERROR/IFNA撤去・IF(件数=0,...)化・経過日数のみISERROR透過＆不正日付ガード・単年度/2年度(HSTACK→VSTACK→LET+1回FILTER/SORT+COUNTIFS合算)・左右非衝突(A:M / N余白 / O:W)・当年度自動作成・年度ズレ自動再構築(try/catch隔離)がすべて正常動作すること'
    );
  }

  // --------------------------------------------------------------------------
  // ② シート実最大行数が500未満（50行）でも範囲外エラーが発生しないこと
  // --------------------------------------------------------------------------
  {
    const ssSmall = new MockSpreadsheet();
    state.activeSpreadsheet = ssSmall;
    const fy = sandbox.getFiscalYear();
    const smallLedger = ssSmall.insertSheet(sandbox.getLedgerSheetName(fy), {
      maxRows: 50,
      maxCols: 19,
      strictBounds: true,
    });
    const smallMaster = ssSmall.insertSheet('施設マスター', {
      maxRows: 50,
      maxCols: 7,
      strictBounds: true,
    });
    const smallDash = ssSmall.insertSheet('📋 未返書・FAX未送信一覧', {
      maxRows: 50,
      maxCols: 23,
      strictBounds: true,
    });

    // strictBounds=true (50行上限) のまま例外ゼロで完走すること
    sandbox.applyLedgerSheetFormatting(smallLedger);
    sandbox.applyFacilityMasterFormatting(smallMaster);
    sandbox.setupUnrepliedDashboardSheet(ssSmall);

    assert.strictEqual(smallLedger.getMaxRows(), 50, '50行台帳の実最大行数を超える範囲指定が行われないこと');
    assert.strictEqual(smallMaster.getMaxRows(), 50, '50行施設マスターの実最大行数を超える範囲指定が行われないこと');
    assert.strictEqual(smallDash.getMaxRows(), 50, '50行ダッシュボードの実最大行数を超える範囲指定が行われないこと');
    const dashCondRg = smallDash.getConditionalFormatRules()[0].getRanges()[0];
    assert(
      dashCondRg.row + dashCondRg.numRows - 1 <= 50,
      '50行ダッシュボードの条件付き書式終端行が実最大行数(50)以内に収まっていること'
    );

    recordPass(
      'PR#15② 50行小規模シートでの範囲外バグ防止',
      '実最大行数50行・strictBounds有効の台帳／施設マスター／ダッシュボードに対し、applyLedgerSheetFormatting・applyFacilityMasterFormatting・setupUnrepliedDashboardSheetが範囲外エラーなしで完走すること'
    );
  }

  // --------------------------------------------------------------------------
  // ③ 左詰めクリア2D配列バッチ復元＆空列・残列0・手動フルリセット完全白紙化
  // --------------------------------------------------------------------------
  {
    const ssClear = new MockSpreadsheet();
    state.activeSpreadsheet = ssClear;
    sandbox.setupAllSheets();
    const inputSheet = ssClear.getSheetByName('紹介・逆紹介入力');
    ssClear.getSheetByName('施設マスター').getRange(2, 1, 1, 7).setValues([
      ['KEY-P15-01', 'ダミー完全一致病院', '佐賀県ダミー市', '0952-00-1501', '', '', ''],
    ]);

    // 3列展開: C=完全一致(自動クリア対象), D=未登録医師＋施設未一致＋各種メモ・背景保持対象(左詰め残存), E=完全一致(自動クリア対象)
    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        {
          受診日: '2026-10-31',
          患者ID: '99511',
          患者氏名: 'ダミー完了患者1',
          連携フェーズ: '前方（紹介・受入）',
          '受入・送出形態': '外来',
          連携先施設名: 'ダミー完全一致病院',
          当院担当診療科: '内科',
          担当医師: '渡部暁夫',
        },
        {
          受診日: '', // 受診日未確定により未処理列として左詰め残存
          患者ID: '0099512',
          患者氏名: 'ダミー残存患者2',
          連携フェーズ: '返書（経過・結果報告）',
          '受入・送出形態': '外来',
          連携先施設名: 'マスター未登録ダミー医院',
          当院担当診療科: '内科',
          担当医師: 'ダミー未登録医X',
          紹介先診療科: '',
        },
        {
          受診日: '2026-10-31',
          患者ID: '99513',
          患者氏名: 'ダミー完了患者3',
          連携フェーズ: '報告書・お手紙',
          '受入・送出形態': '外来',
          連携先施設名: 'ダミー完全一致病院',
        },
      ]),
      ssClear
    );

    // D列(col 4)の4行目・10行目・14行目・18行目に背景色・メモ・文字色・太字・水平/垂直配置、15・17行目にチェック状態(true)を設定
    inputSheet
      .getRange(4, 4)
      .setBackground('#FFE599')
      .setFontColor('#7F6000')
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    inputSheet
      .getRange(10, 4)
      .setBackground('#FCE8E6')
      .setFontColor('#CC0000')
      .setFontWeight('bold')
      .setHorizontalAlignment('right')
      .setVerticalAlignment('top');
    inputSheet
      .getRange(18, 4)
      .setBackground('#E8F0FE')
      .setNote('ダミー18行目カスタムメモ')
      .setFontColor('#1A73E8')
      .setVerticalAlignment('middle');
    inputSheet.getRange(15, 4).setValue(true);
    inputSheet.getRange(17, 4).setValue(true);

    inputSheet._batchOps.length = 0;
    state.httpRequests.length = 0;
    sandbox.executeBatchProcess();

    // 2D配列バッチメソッドが呼ばれていること
    assert(inputSheet._batchOps.includes('getBackgrounds'), '左詰めで getBackgrounds による2D一括読取が使われていること');
    assert(inputSheet._batchOps.includes('setBackgrounds'), '左詰めで setBackgrounds による2D一括書込が使われていること');
    assert(inputSheet._batchOps.includes('getNumberFormats'), '左詰めで getNumberFormats が使われていること');
    assert(inputSheet._batchOps.includes('setNumberFormats'), '左詰めで setNumberFormats が使われていること');
    assert(inputSheet._batchOps.includes('getDataValidations'), '左詰めで getDataValidations が使われていること');
    assert(inputSheet._batchOps.includes('setDataValidations'), '左詰めで setDataValidations が使われていること');
    assert(inputSheet._batchOps.includes('getFontColors'), '左詰めで getFontColors が使われていること');
    assert(inputSheet._batchOps.includes('setFontColors'), '左詰めで setFontColors が使われていること');
    assert(inputSheet._batchOps.includes('getFontWeights'), '左詰めで getFontWeights が使われていること');
    assert(inputSheet._batchOps.includes('setFontWeights'), '左詰めで setFontWeights が使われていること');
    assert(inputSheet._batchOps.includes('getHorizontalAlignments'), '左詰めで getHorizontalAlignments が使われていること');
    assert(inputSheet._batchOps.includes('setHorizontalAlignments'), '左詰めで setHorizontalAlignments が使われていること');
    assert(inputSheet._batchOps.includes('getVerticalAlignments'), '左詰めで getVerticalAlignments が使われていること');
    assert(inputSheet._batchOps.includes('setVerticalAlignments'), '左詰めで setVerticalAlignments が使われていること');

    // D列がC列(col 3)へ忠実に左詰め復元されていること（4行目の書式を含む）
    assert.strictEqual(inputSheet.getRange(4, 3).getFontColor(), '#7F6000', '4行目の文字色が左詰めでそのまま保たれること');
    assert.strictEqual(inputSheet.getRange(4, 3).getFontWeight(), 'bold', '4行目の太字が左詰めでそのまま保たれること');
    assert.strictEqual(inputSheet.getRange(4, 3).getHorizontalAlignment(), 'center', '4行目の水平配置が左詰めでそのまま保たれること');
    assert.strictEqual(inputSheet.getRange(4, 3).getVerticalAlignment(), 'middle', '4行目の垂直配置が左詰めでそのまま保たれること');
    assert.strictEqual(inputSheet.getRange(4, 3).getBackground(), '#fff2cc', '4行目のステータス背景色（executeBatchProcess更新後）が左詰めでそのまま保たれること');
    assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー残存患者2', '未処理D列がC列へ左詰めされること');
    assert.strictEqual(inputSheet.getRange(6, 3).getValue(), '0099512', '先頭ゼロ患者IDが維持されること');
    assert.strictEqual(inputSheet.getRange(6, 3).getNumberFormat(), '@', '6行目テキスト書式(@)が移設されること');
    assert.strictEqual(inputSheet.getRange(10, 3).getBackground(), '#FCE8E6', '10行目の背景色が忠実に左詰め移設されること');
    assert.strictEqual(inputSheet.getRange(10, 3).getFontColor(), '#CC0000', '10行目の文字色が忠実に左詰め移設されること');
    assert.strictEqual(inputSheet.getRange(10, 3).getFontWeight(), 'bold', '10行目の太字が忠実に左詰め移設されること');
    assert.strictEqual(inputSheet.getRange(10, 3).getHorizontalAlignment(), 'right', '10行目の水平配置が忠実に左詰め移設されること');
    assert.strictEqual(inputSheet.getRange(10, 3).getVerticalAlignment(), 'top', '10行目の垂直配置が忠実に左詰め移設されること');
    assert(inputSheet.getRange(10, 3).getNote().includes('施設マスター未一致'), '10行目の施設名未一致メモが忠実に左詰め移設されること');
    assert.strictEqual(inputSheet.getRange(14, 3).getBackground(), '#FFF2CC', '14行目の未登録医師警告背景色が忠実に左詰め移設されること');
    assert(inputSheet.getRange(14, 3).getNote().includes('ダミー未登録医X'), '14行目の未登録医師警告メモが忠実に左詰め移設されること');
    assert.strictEqual(inputSheet.getRange(18, 3).getBackground(), '#E8F0FE', '18行目の背景色が忠実に左詰め移設されること');
    assert.strictEqual(inputSheet.getRange(18, 3).getFontColor(), '#1A73E8', '18行目の文字色が忠実に左詰め移設されること');
    assert.strictEqual(inputSheet.getRange(18, 3).getVerticalAlignment(), 'middle', '18行目の垂直配置が忠実に左詰め移設されること');
    assert.strictEqual(inputSheet.getRange(18, 3).getNote(), 'ダミー18行目カスタムメモ', '18行目のメモが忠実に左詰め移設されること');
    assert.strictEqual(inputSheet.getRange(15, 3).hasCheckbox(), true, '残存C列の15行目にチェックボックスが復元されること');
    assert.strictEqual(inputSheet.getRange(15, 3).getValue(), true, '残存C列の15行目のチェック状態(true)が復元されること');
    assert.strictEqual(inputSheet.getRange(17, 3).hasCheckbox(), true, '残存C列の17行目にチェックボックスが復元されること');
    assert.strictEqual(inputSheet.getRange(17, 3).getValue(), true, '残存C列の17行目のチェック状態(true)が復元されること');
    assert.strictEqual(inputSheet.getRange(8, 3).getDataValidation().listValues.length, 6, '残存C列の8行目プルダウンが復元されること');
    assert.strictEqual(inputSheet.getRange(14, 3).getDataValidation().listValues.length, 13, '残存C列の14行目医師プルダウンが復元されること');
    for (let r = 4; r <= 20; r++) {
      assert.strictEqual(inputSheet.getRange(r, 3).hasBorder(), true, `残存データC列の${r}行目に標準枠線が再適用されていること`);
    }

    // さらに clearCompletedColumns 経由で、4行目のカスタム背景色・文字色・空書式（太字/中央補完されないこと）がそのまま保たれることを検証
    inputSheet.getRange(4, 3).setValue('✅ kintone反映済');
    inputSheet.getRange(17, 3).setValue(true); // C列をクリア対象にする
    inputSheet
      .getRange(4, 4)
      .setValue('⏳ 未連携')
      .setBackground('#FFE599')
      .setFontColor('#38761D')
      .setFontWeight('')
      .setHorizontalAlignment('')
      .setVerticalAlignment('bottom');
    inputSheet.getRange(7, 4).setValue('ダミー4行目書式保持患者');
    const clearRow4Res = sandbox.clearCompletedColumns();
    assert.strictEqual(clearRow4Res.clearedCount, 1);
    assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー4行目書式保持患者');
    assert.strictEqual(inputSheet.getRange(4, 3).getBackground(), '#FFE599', '4行目の元背景色(#FFE599)が左詰めでそのまま保たれること');
    assert.strictEqual(inputSheet.getRange(4, 3).getFontColor(), '#38761D', '4行目の元文字色(#38761D)が左詰めでそのまま保たれること');
    assert.strictEqual(inputSheet.getRange(4, 3).getFontWeight(), '', '4行目の太字が空のまま補完されず忠実復元されること');
    assert.strictEqual(inputSheet.getRange(4, 3).getHorizontalAlignment(), '', '4行目の水平配置が空のまま補完されず忠実復元されること');
    assert.strictEqual(inputSheet.getRange(4, 3).getVerticalAlignment(), 'bottom', '4行目の元垂直配置(bottom)が左詰めでそのまま保たれること');

    // 古い配列形式のフォールバック呼び出しでも4行目へ固定の太字・中央揃えが付かず、背景色は従来どおり設定されること
    const legacyValues = Array.from({ length: 17 }, () => ['']);
    const legacyNotes = Array.from({ length: 17 }, () => ['']);
    legacyValues[0][0] = '⏳ 未連携';
    legacyValues[3][0] = 'ダミー旧配列互換患者';
    sandbox.rewriteRemainingInputColumnsLeft(
      inputSheet,
      [{ values: legacyValues, notes: legacyNotes, syncStatus: '⏳ 未連携' }],
      2
    );
    assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー旧配列互換患者');
    assert.strictEqual(
      inputSheet.getRange(4, 3).getBackground(),
      '#fff2cc',
      '旧配列形式フォールバックで4行目の背景色が従来どおりステータス色(#fff2cc)に設定されること'
    );
    assert.strictEqual(
      inputSheet.getRange(4, 3).getBackground(),
      sandbox.getInputStatusCellBackground('⏳ 未連携'),
      '旧配列形式フォールバックの4行目背景色が getInputStatusCellBackground と一致すること'
    );
    assert.strictEqual(inputSheet.getRange(4, 3).getFontWeight(), '', '旧配列形式フォールバックでも4行目へ固定の太字(bold)が付かないこと');
    assert.strictEqual(inputSheet.getRange(4, 3).getHorizontalAlignment(), '', '旧配列形式フォールバックでも4行目へ固定の中央揃え(center)が付かないこと');

    // ヘルパー①: 標準入力範囲（C〜L列: col 3〜12）の空き列がクリーンな手入力テンプレートになっていること
    const assertStandardZoneClean = (sheetObj, colIdx, contextLabel) => {
      for (let r = 4; r <= 20; r++) {
        const cell = sheetObj.getRange(r, colIdx);
        assert.strictEqual(cell.getNote(), '', `${contextLabel} 標準列 col=${colIdx} row=${r} のメモが空であること`);
        assert.strictEqual(cell.getBackground(), '', `${contextLabel} 標準列 col=${colIdx} row=${r} の背景色が空であること`);
        assert.strictEqual(cell.hasBorder(), true, `${contextLabel} 標準列 col=${colIdx} row=${r} の標準枠線が維持されていること`);
        if (r === 15 || r === 17) {
          assert.strictEqual(cell.getValue(), false, `${contextLabel} 標準列 col=${colIdx} row=${r} の実チェックボックス値が false であること`);
          assert.strictEqual(cell.hasCheckbox(), true, `${contextLabel} 標準列 col=${colIdx} row=${r} に実チェックボックスが維持されていること`);
          assert(
            cell.getDataValidation() && cell.getDataValidation().criteriaType === 'CHECKBOX',
            `${contextLabel} 標準列 col=${colIdx} row=${r} に CHECKBOX 検証が維持されていること`
          );
        } else {
          assert.strictEqual(cell.getValue(), '', `${contextLabel} 標準列 col=${colIdx} row=${r} の値が空文字であること`);
        }
      }
      assert.strictEqual(sheetObj.getRange(8, colIdx).getDataValidation().listValues.length, 6, `${contextLabel} 標準列 col=${colIdx} 8行目6択プルダウン維持`);
      assert.strictEqual(sheetObj.getRange(9, colIdx).getDataValidation().listValues.length, 3, `${contextLabel} 標準列 col=${colIdx} 9行目3択プルダウン維持`);
      assert.strictEqual(sheetObj.getRange(13, colIdx).getDataValidation().listValues.length, 5, `${contextLabel} 標準列 col=${colIdx} 13行目5択プルダウン維持`);
      assert.strictEqual(sheetObj.getRange(14, colIdx).getDataValidation().listValues.length, 13, `${contextLabel} 標準列 col=${colIdx} 14行目13名プルダウン維持`);
      assert.strictEqual(sheetObj.getRange(20, colIdx).getDataValidation().listValues.length, 7, `${contextLabel} 標準列 col=${colIdx} 20行目7択プルダウン維持`);
    };

    // ヘルパー②: 拡張列（M列以降: col 13〜）が値・FALSE・背景・罫線・入力規則・メモまで完全白紙であること
    const assertExtendedZoneBlank = (sheetObj, colIdx, contextLabel) => {
      for (let r = 4; r <= 20; r++) {
        const cell = sheetObj.getRange(r, colIdx);
        assert.strictEqual(cell.getValue(), '', `${contextLabel} 拡張列 col=${colIdx} row=${r} の値が空文字（FALSE残骸なし）であること`);
        assert.strictEqual(cell.getNote(), '', `${contextLabel} 拡張列 col=${colIdx} row=${r} のメモが空であること`);
        assert.strictEqual(cell.getBackground(), '', `${contextLabel} 拡張列 col=${colIdx} row=${r} の背景色が空であること`);
        assert.strictEqual(cell.getDataValidation(), null, `${contextLabel} 拡張列 col=${colIdx} row=${r} の入力規則が空であること`);
        assert.strictEqual(cell.hasCheckbox(), false, `${contextLabel} 拡張列 col=${colIdx} row=${r} のチェックボックスが消去されていること`);
        assert.strictEqual(cell.hasBorder(), false, `${contextLabel} 拡張列 col=${colIdx} row=${r} の罫線が消去されていること`);
      }
    };

    // 空いた標準列（D〜L列: col 4〜12）はクリーンな手入力テンプレート維持
    for (let col = 4; col <= 12; col++) {
      assertStandardZoneClean(inputSheet, col, '左詰め後の空き標準列');
    }

    // 残列0件時の2ゾーン確認（M〜N列へ拡張展開してから全クリア）
    inputSheet.getRange(4, 3).setValue('✅ kintone反映済');
    inputSheet.getRange(17, 3).setValue(true);
    sandbox.clearCompletedColumns();
    // 12件展開して C〜N列（col 3〜14: うち M=13, N=14 が拡張列）まで使用した状態を作成
    const bulk12 = Array.from({ length: 12 }, (_, i) => ({
      受診日: '2026-10-31',
      患者ID: `996${String(i + 1).padStart(2, '0')}`,
      患者氏名: `ダミー拡張検証${i + 1}`,
      連携フェーズ: '報告書・お手紙',
      '受入・送出形態': '外来',
      連携先施設名: 'ダミー完全一致病院',
    }));
    sandbox.expandJsonAndMatchLedger(JSON.stringify(bulk12), ssClear);
    assert.strictEqual(inputSheet.getRange(15, 13).hasCheckbox(), true, '展開直後はM列(col 13)にもチェックボックスがあること');
    assert.strictEqual(inputSheet.getRange(15, 14).hasCheckbox(), true, '展開直後はN列(col 14)にもチェックボックスがあること');

    // 一括実行で12列すべて対象外完了クリア（残列0件）→ C〜L列はクリーンテンプレート、M〜N列は完全白紙
    sandbox.executeBatchProcess();
    for (let col = 3; col <= 12; col++) {
      assertStandardZoneClean(inputSheet, col, '12列全クリア(残列0)後の標準列');
    }
    for (let col = 13; col <= 14; col++) {
      assertExtendedZoneBlank(inputSheet, col, '12列全クリア(残列0)後の拡張列');
    }

    // 一部の行だけ入力がある列（備考19行目のみ／メモのみ）が左詰めで消えないこと（指摘③）
    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        {
          受診日: '2026-11-01',
          患者ID: '99701',
          患者氏名: 'ダミー先頭クリア対象',
          連携フェーズ: '報告書・お手紙',
          '受入・送出形態': '外来',
          連携先施設名: 'ダミー完全一致病院',
        },
      ]),
      ssClear
    );
    // D列(col 4)に主要5項目空・19行目(備考)のみ入力、E列(col 5)に主要5項目空・10行目Noteのみ入力
    inputSheet.getRange(19, 4).setValue('ダミー途中入力の備考のみ');
    inputSheet.getRange(10, 5).setNote('ダミー確認メモのみの列');
    sandbox.executeBatchProcess(); // C列のみ自動クリア対象
    assert.strictEqual(
      inputSheet.getRange(19, 3).getValue(),
      'ダミー途中入力の備考のみ',
      '備考(19行目)のみ入力された列が消えずC列へ左詰め保護されること'
    );
    assert.strictEqual(
      inputSheet.getRange(4, 3).getBackground(),
      '',
      '4行目ステータスが空の途中入力列に不要な警告背景色が塗られないこと'
    );
    assert.strictEqual(
      inputSheet.getRange(10, 4).getNote(),
      'ダミー確認メモのみの列',
      'メモ(Note)のみ入力された列も消えずD列へ左詰め保護されること'
    );
    assertStandardZoneClean(inputSheet, 5, '途中入力保護左詰め後の空き標準E列');

    // 手動フルリセット（14列使用状態からYES）→ C〜L列はプルダウン＋実チェックボックスfalse維持、M〜N列は完全白紙化
    state.uiAlertResponse = 'YES';
    sandbox.resetInputSheetAllColumns(ssClear);
    sandbox.expandJsonAndMatchLedger(JSON.stringify(bulk12), ssClear);
    state.uiAlertResponse = 'YES';
    const fullResetRes = sandbox.resetInputSheetAllColumns(ssClear);
    assert.strictEqual(fullResetRes.reset, true);
    assert.strictEqual(fullResetRes.clearedColumnCount, 12);
    assert.strictEqual(fullResetRes.validatedColumnCount, 10, '手動フルリセット後は標準C〜L列(10列)のみ入力規則が維持されること');
    for (let col = 3; col <= 12; col++) {
      assertStandardZoneClean(inputSheet, col, '手動フルリセット後の標準列');
    }
    for (let col = 13; col <= 14; col++) {
      assertExtendedZoneBlank(inputSheet, col, '手動フルリセット後の拡張列');
    }

    recordPass(
      'PR#15③ 2D配列バッチ左詰め（文字色/太さ/配置/標準枠線含む）・一部入力列保護＆2ゾーンクリア/手動フルリセット',
      '左詰め時に10/14/18行目の背景色・メモ・文字色・太字・水平/垂直配置・入力規則・チェックボックス・標準枠線が2D配列バッチで復元され、備考のみ・メモのみの途中列も保護され、空いたC〜L列はプルダウン＋実チェックボックスfalse維持、M列以降は完全白紙化されること'
    );
  }

  // --------------------------------------------------------------------------
  // ④ 5行目ラベル明確化＆入力・台帳の全選択肢プルダウン完備（台帳F列は2択限定）
  // --------------------------------------------------------------------------
  {
    assert.strictEqual(
      santeConfig15.INPUT_ROW_LABELS[0],
      '受診日（返書時は返書日）',
      'SANTE_CONFIG.INPUT_ROW_LABELS[0] が「受診日（返書時は返書日）」であること'
    );
    assert.strictEqual(
      santeConfig15.INPUT_LAYOUT.LABELS[0],
      '受診日（返書時は返書日）',
      'SANTE_CONFIG.INPUT_LAYOUT.LABELS[0] が「受診日（返書時は返書日）」であること'
    );
    assert.strictEqual(santeConfig15.INPUT_ROWS.VISIT_DATE, 5, '5行目の行番号が不変であること');

    const ssVal = new MockSpreadsheet();
    state.activeSpreadsheet = ssVal;
    // 既存シートに旧ラベル「受診日」が入っていても setupAllSheets で安全に更新されること
    const existingInput = ssVal.insertSheet('紹介・逆紹介入力');
    existingInput.getRange(5, 2).setValue('受診日');
    sandbox.setupAllSheets();

    assert.strictEqual(
      existingInput.getRange(5, 2).getValue(),
      '受診日（返書時は返書日）',
      'setupAllSheets 実行で既存入力シートのB5ラベルが「受診日（返書時は返書日）」へ更新されること'
    );

    // 入力シート全5項目のプルダウン検証（8/9/13/14/20行目、すべて allowInvalid: true）
    const inRow8 = existingInput.getRange(8, 3).getDataValidation();
    const inRow9 = existingInput.getRange(9, 3).getDataValidation();
    const inRow13 = existingInput.getRange(13, 3).getDataValidation();
    const inRow14 = existingInput.getRange(14, 3).getDataValidation();
    const inRow20 = existingInput.getRange(20, 3).getDataValidation();

    assert.strictEqual(inRow8.listValues.length, 6, '入力シート8行目(連携フェーズ)が6択であること');
    assert.strictEqual(inRow8.allowInvalid, true, '入力シート8行目が allowInvalid: true であること');
    assert.deepStrictEqual(Array.from(inRow9.listValues), ['外来', '入院', '検査'], '入力シート9行目(受入・送出形態)が3択であること');
    assert.strictEqual(inRow9.allowInvalid, true);
    assert.deepStrictEqual(
      Array.from(inRow13.listValues),
      Array.from(santeConfig15.KINTONE.OUR_DEPT_OPTIONS),
      '入力シート13行目(当院担当診療科)が5択であること'
    );
    assert.strictEqual(inRow13.allowInvalid, true);
    assert.deepStrictEqual(
      Array.from(inRow14.listValues),
      Array.from(santeConfig15.KINTONE.OUR_DOCTOR_OPTIONS),
      '入力シート14行目(担当医師)が13名であること'
    );
    assert.strictEqual(inRow14.allowInvalid, true, '入力シート14行目が未登録医師警告フローを妨げないよう allowInvalid: true であること');
    assert.deepStrictEqual(
      Array.from(inRow20.listValues),
      Array.from(santeConfig15.KINTONE.REFERRAL_DEPT_OPTIONS),
      '入力シート20行目(紹介先診療科)が7択であること'
    );
    assert.strictEqual(inRow20.allowInvalid, true);

    // 台帳シート全7列のプルダウン検証（F列2択限定 / G / L / M / N / Q / S列）
    const ledgerVal = ssVal.getSheetByName(sandbox.getLedgerSheetName());
    const colF = ledgerVal.getRange(2, 6).getDataValidation();
    const colG = ledgerVal.getRange(2, 7).getDataValidation();
    const colL = ledgerVal.getRange(2, 12).getDataValidation();
    const colM = ledgerVal.getRange(2, 13).getDataValidation();
    const colN = ledgerVal.getRange(2, 14).getDataValidation();
    const colQ = ledgerVal.getRange(2, 17).getDataValidation();
    const colS = ledgerVal.getRange(2, 19).getDataValidation();

    assert.deepStrictEqual(
      Array.from(colF.listValues),
      ['前方（紹介・受入）', '後方（逆紹介・送出）'],
      '台帳F列(連携フェーズ)が前方・後方の2択のみに限定され6分類を含まないこと'
    );
    assert.deepStrictEqual(Array.from(colG.listValues), ['外来', '入院', '検査'], '台帳G列が3択であること');
    assert.deepStrictEqual(
      Array.from(colL.listValues),
      Array.from(santeConfig15.KINTONE.OUR_DEPT_OPTIONS),
      '台帳L列(当院担当診療科)が5択であること'
    );
    assert.deepStrictEqual(
      Array.from(colM.listValues),
      Array.from(santeConfig15.KINTONE.OUR_DOCTOR_OPTIONS),
      '台帳M列(担当医師)が13名であること'
    );
    assert.deepStrictEqual(
      Array.from(colN.listValues),
      ['未作成', '作成・送付完了', '返書不要（医師判断）', '対象外'],
      '台帳N列(返書ステータス)が4択であること'
    );
    assert.deepStrictEqual(
      Array.from(colQ.listValues),
      ['未送信', '送信完了', '不要'],
      '台帳Q列(FAX送信状況)が3択であること'
    );
    assert.deepStrictEqual(
      Array.from(colS.listValues),
      Array.from(santeConfig15.KINTONE.REFERRAL_DEPT_OPTIONS),
      '台帳S列(紹介先診療科)が7択であること'
    );

    recordPass(
      'PR#15④ 5行目ラベル明確化＆入力・台帳全選択肢プルダウン完備',
      '入力シート5行目ラベルが「受診日（返書時は返書日）」へ更新され、入力シート（8/9/13/14/20行目）および台帳（F列2択限定/G/L/M/N/Q/S列）の全プルダウンが正しく設定されること'
    );
  }

  // --------------------------------------------------------------------------
  // ⑤ runSystemHealthCheck（秘匿値・PHI完全非出力）＆ onOpen メニュー整理
  // --------------------------------------------------------------------------
  {
    const savedProps = { ...state.props };
    const savedTriggers = state.triggers ? [...state.triggers] : [];

    try {
      const ssHealth = new MockSpreadsheet();
      state.activeSpreadsheet = ssHealth;
      sandbox.setupAllSheets();

      // 不要な別名関数 runUnrepliedReminderBatch が削除されていること
      assert.strictEqual(
        typeof sandbox.runUnrepliedReminderBatch,
        'undefined',
        '不要な別名関数 runUnrepliedReminderBatch が存在しないこと'
      );

      // 秘匿値のセンチネル（仮値パターンに該当しない実運用形式、出力に1文字でも混入したら即FAIL）
      const secretSentinels = {
        KINTONE_DOMAIN: 'sentinel-sante99.cybozu.com',
        KINTONE_APP_ID: '195',
        KINTONE_MASTER_APP_ID: '175',
        KINTONE_API_TOKEN: 'SENTINEL_KINTONE_TOKEN_XYZ987',
        KINTONE_API_TOKEN_MASTER: 'SENTINEL_MASTER_TOKEN_ABC654',
        REPORT_TEMPLATE_DOC_ID: 'SENTINEL_TEMPLATE_DOC_ID_111',
        REPORT_OUTPUT_FOLDER_ID: 'SENTINEL_OUTPUT_FOLDER_ID_222',
        SLACK_WEBHOOK_URL: 'https://hooks.slack.com/services/TSENTINEL/BSENTINEL/SECRET999',
        LW_CLIENT_ID: 'SENTINEL_LW_CLIENT_333',
        LW_CLIENT_SECRET: 'SENTINEL_LW_SECRET_444',
        LW_SERVICE_ACCOUNT: 'sentinel-sa-555@sante-clinic.local',
        LW_PRIVATE_KEY: 'SENTINEL_PRIVATE_KEY_PEM_666',
        LW_BOT_ID: '888777',
        LW_REMINDER_TARGET_ID: 'sentinel-room-777',
      };
      // ダミー患者PHIをシートへ配置（ヘルスチェック出力へ絶対に出ないこと）
      const phiName = 'ダミー秘匿患者太郎';
      const phiId = 'P888777666';
      ssHealth.getSheetByName('紹介・逆紹介入力').getRange(6, 3).setValue(phiId);
      ssHealth.getSheetByName('紹介・逆紹介入力').getRange(7, 3).setValue(phiName);
      ssHealth.getSheetByName(sandbox.getLedgerSheetName()).getRange(2, 4).setValue(phiId);
      ssHealth.getSheetByName(sandbox.getLedgerSheetName()).getRange(2, 5).setValue(phiName);

      // isPlaceholderSecretValue の厳密検証（your-subdomain.cybozu.com 完全一致のみ仮値、my-sample-folder 等の正当値は誤検知しないこと）
      assert.strictEqual(sandbox.isPlaceholderSecretValue('your-subdomain.cybozu.com'), true, 'your-subdomain.cybozu.com が仮値判定されること');
      assert.strictEqual(sandbox.isPlaceholderSecretValue('  YOUR-SUBDOMAIN.CYBOZU.COM  '), true, '前後空白・大文字小文字揺れの your-subdomain.cybozu.com も仮値判定されること');
      assert.strictEqual(sandbox.isPlaceholderSecretValue('my-sample-folder'), false, 'my-sample-folder を仮値と誤検知しないこと');
      assert.strictEqual(sandbox.isPlaceholderSecretValue('example.cybozu.com'), false, 'example.cybozu.com を仮値と誤検知しないこと');
      assert.strictEqual(sandbox.isPlaceholderSecretValue('dummy-folder-id'), false, 'dummy-folder-id を仮値と誤検知しないこと');
      assert.strictEqual(sandbox.isPlaceholderSecretValue('YOUR_API_TOKEN_HERE'), false, 'YOUR_API_TOKEN_HERE を仮値と誤検知しないこと');

      // (a) 未設定・初期仮値（your-subdomain.cybozu.com のみ）・正当値（my-sample-folder / dummy-folder-id / YOUR_API_TOKEN_HERE）・トリガー0件・年度不一致の診断
      state.props = {
        ...secretSentinels,
        KINTONE_DOMAIN: 'your-subdomain.cybozu.com',
        KINTONE_API_TOKEN: 'YOUR_API_TOKEN_HERE',
        KINTONE_API_TOKEN_MASTER: '',
        REPORT_TEMPLATE_DOC_ID: 'my-sample-folder',
        REPORT_OUTPUT_FOLDER_ID: 'dummy-folder-id',
      };
      state.triggers = [];
      ssHealth.getSheetByName('📋 未返書・FAX未送信一覧').getRange(9, 3).setValue('基準年度: 2020年度（2020年度_連携台帳のみ）');
      state.uiAlerts = [];
      const unhealthy = sandbox.runSystemHealthCheck(ssHealth);
      assert.strictEqual(unhealthy.ok, false, '未設定/初期仮値・トリガー未登録・年度不一致がある場合は ok: false であること');
      assert.strictEqual(
        unhealthy.properties.find((p) => p.key === 'KINTONE_DOMAIN').status,
        '未設定（仮値）',
        'テンプレート初期値 your-subdomain.cybozu.com のみが「未設定（仮値）」と判定されること'
      );
      assert.strictEqual(
        unhealthy.properties.find((p) => p.key === 'KINTONE_API_TOKEN').status,
        '設定済',
        'YOUR_API_TOKEN_HERE が仮値と誤検知されず「設定済」と判定されること'
      );
      assert.strictEqual(
        unhealthy.properties.find((p) => p.key === 'REPORT_TEMPLATE_DOC_ID').status,
        '設定済',
        'my-sample-folder が仮値と誤検知されず「設定済」と判定されること'
      );
      assert.strictEqual(
        unhealthy.properties.find((p) => p.key === 'REPORT_OUTPUT_FOLDER_ID').status,
        '設定済',
        'dummy-folder-id が仮値と誤検知されず「設定済」と判定されること'
      );
      assert.strictEqual(
        unhealthy.properties.find((p) => p.key === 'KINTONE_API_TOKEN_MASTER').status,
        '未設定（任意）',
        '任意の空プロパティが「未設定（任意）」と診断されること'
      );
      assert.strictEqual(
        unhealthy.properties.find((p) => p.key === 'SLACK_WEBHOOK_URL').status,
        '設定済',
        '正規設定済プロパティが「設定済」と診断されること'
      );
      assert.strictEqual(unhealthy.triggers.facilityMasterSync.status, '未登録');
      assert.strictEqual(unhealthy.triggers.unrepliedReminder.status, '未登録');
      assert.strictEqual(unhealthy.triggers.unrepliedReminder.count, 0);
      assert.strictEqual(unhealthy.sheets.dashboard.status, '不一致');

      // (b) 未返書リマインドトリガーが1件のみ（2本不足）のとき警告判定されること
      state.props = { ...secretSentinels };
      state.triggers = [
        { getHandlerFunction: () => 'runScheduledFacilityMasterSync' },
        { getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
      ];
      sandbox.setupUnrepliedDashboardSheet(ssHealth);
      const partialTriggers = sandbox.runSystemHealthCheck(ssHealth);
      assert.strictEqual(partialTriggers.ok, false, '未返書リマインドトリガーが1件のみ（2本不足）の場合は ok: false であること');
      assert.strictEqual(partialTriggers.triggers.unrepliedReminder.registered, false);
      assert.strictEqual(partialTriggers.triggers.unrepliedReminder.count, 1);
      assert.strictEqual(
        partialTriggers.triggers.unrepliedReminder.status,
        '要確認（1件のみ・2本不足）',
        '1件のみのとき不足・要確認と明示されること'
      );

      // (b-2) トリガー重複（未返書リマインド3件 / 施設マスター同期2件）のとき重複警告判定されること
      state.triggers = [
        { getHandlerFunction: () => 'runScheduledFacilityMasterSync' },
        { getHandlerFunction: () => 'runScheduledFacilityMasterSync' },
        { getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
        { getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
        { getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
      ];
      const dupTriggers = sandbox.runSystemHealthCheck(ssHealth);
      assert.strictEqual(dupTriggers.ok, false, 'トリガー重複（マスター2件／リマインド3件）の場合は ok: false であること');
      assert.strictEqual(dupTriggers.triggers.facilityMasterSync.registered, false);
      assert.strictEqual(dupTriggers.triggers.facilityMasterSync.count, 2);
      assert.strictEqual(
        dupTriggers.triggers.facilityMasterSync.status,
        '要確認（重複の可能性・2件）',
        '週次同期トリガー2件以上が重複警告されること'
      );
      assert.strictEqual(dupTriggers.triggers.unrepliedReminder.registered, false);
      assert.strictEqual(dupTriggers.triggers.unrepliedReminder.count, 3);
      assert.strictEqual(
        dupTriggers.triggers.unrepliedReminder.status,
        '要確認（重複の可能性・3件）',
        '未返書リマインドトリガー3件以上が重複警告されること'
      );

      // (c) 全項目正常系診断（example.cybozu.com・dummy-folder-id・YOUR_API_TOKEN_HERE もすべて「設定済」、施設マスター同期ちょうど1件＋未返書リマインドちょうど2件）
      state.props = {
        ...secretSentinels,
        KINTONE_DOMAIN: 'example.cybozu.com',
        KINTONE_API_TOKEN: 'YOUR_API_TOKEN_HERE',
        REPORT_OUTPUT_FOLDER_ID: 'dummy-folder-id',
      };
      state.triggers = [
        { getHandlerFunction: () => 'runScheduledFacilityMasterSync' },
        { getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
        { getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
      ];
      state.uiAlerts = [];
      const healthy = sandbox.runSystemHealthCheck(ssHealth);
      assert.strictEqual(healthy.ok, true, '全プロパティ設定済・マスター1件＋リマインド2件登録済・全シート/年度一致時は ok: true であること');
      assert.strictEqual(
        healthy.properties.find((p) => p.key === 'KINTONE_DOMAIN').status,
        '設定済',
        'example.cybozu.com が「設定済」と判定されること'
      );
      assert.strictEqual(
        healthy.properties.find((p) => p.key === 'KINTONE_API_TOKEN').status,
        '設定済',
        'YOUR_API_TOKEN_HERE が「設定済」と判定されること'
      );
      assert.strictEqual(
        healthy.properties.find((p) => p.key === 'REPORT_OUTPUT_FOLDER_ID').status,
        '設定済',
        'dummy-folder-id が「設定済」と判定されること'
      );
      assert.strictEqual(healthy.triggers.facilityMasterSync.status, '登録済（1件）');
      assert.strictEqual(healthy.triggers.unrepliedReminder.registered, true);
      assert.strictEqual(healthy.triggers.unrepliedReminder.count, 2);
      assert.strictEqual(
        healthy.triggers.unrepliedReminder.status,
        '登録済（2件・曜日は未確認）'
      );
      assert.strictEqual(healthy.sheets.input.status, '一致');
      assert.strictEqual(healthy.sheets.currentLedger.status, '一致');
      assert.strictEqual(healthy.sheets.facilityMaster.status, '一致');
      assert.strictEqual(healthy.sheets.dashboard.status, '一致');
      assert(
        state.uiAlerts.some((a) => a.title.includes('ヘルスチェック') && a.buttonSet === 'OK'),
        'ヘルスチェック結果がダイアログ表示されること'
      );

      // 秘匿値・PHI非出力チェック（戻り値JSON・reportText・UIダイアログ全文を走査）
      const combinedOutput = [
        JSON.stringify(unhealthy),
        JSON.stringify(partialTriggers),
        JSON.stringify(dupTriggers),
        JSON.stringify(healthy),
        ...state.uiAlerts.map((a) => a.prompt),
      ].join('\n');
      Object.entries(secretSentinels).forEach(([k, sentinelVal]) => {
        if (k === 'KINTONE_APP_ID' || k === 'KINTONE_MASTER_APP_ID') return; // 短い数字は判定除外
        assert(
          !combinedOutput.includes(sentinelVal),
          `ヘルスチェック結果に秘匿値 (${k}) が1文字も含まれないこと`
        );
      });
      assert(!combinedOutput.includes('your-subdomain.cybozu.com'), '仮値そのものも出力に含まれないこと');
      assert(!combinedOutput.includes('example.cybozu.com'), 'ドメイン設定値が出力に含まれないこと');
      assert(!combinedOutput.includes('dummy-folder-id'), 'フォルダID設定値が出力に含まれないこと');
      assert(!combinedOutput.includes('YOUR_API_TOKEN_HERE'), 'トークン設定値が出力に含まれないこと');
      assert(!combinedOutput.includes('my-sample-folder'), 'テンプレートID設定値が出力に含まれないこと');
      assert(!combinedOutput.includes(phiName), 'ヘルスチェック結果に患者氏名PHIが含まれないこと');
      assert(!combinedOutput.includes(phiId), 'ヘルスチェック結果に患者ID PHIが含まれないこと');

      // (d) onOpen カスタムメニュー整理検証（既存4件の表示名が main 89ec8a1 と完全一致すること）
      state.menuItems = [];
      state.subMenus = [];
      sandbox.onOpen();

      const topItems = state.menuItems.filter((m) => m.menu === '🏥 SANTE-BRIDGE 連携メニュー');
      const topSubMenus = state.subMenus.filter((s) => s.parentMenu === '🏥 SANTE-BRIDGE 連携メニュー');
      assert.deepStrictEqual(
        topItems.map((m) => ({ label: m.label, fnName: m.fnName })),
        [
          { label: '🚀 一括実行（第一報生成・kintone連携・台帳反映）', fnName: 'executeBatchProcess' },
          { label: '🔍 全列の5重ロック再照合', fnName: 'reRunFiveLockMatchingForAllColumns' },
          { label: '🧹 送信完了・処理済列のクリア整理', fnName: 'clearCompletedColumns' },
          { label: '📥 大量JSONを読み込む（月次チェック・100件超対応）', fnName: 'loadBulkJsonFromSheet' },
          { label: '🧹 重複・既消込済・対象外を一括除外（漏れ分のみ残す）', fnName: 'excludeMonthlyNonMissingColumns' },
          { label: '🔓 選択列の重複ガードを解除（登録許可）', fnName: 'unlockDuplicateGuardForSelectedColumns' },
        ],
        'トップレベルメニューに既存3項目が元の表示名・順序のまま維持され、PR#16の3項目が追加されていること'
      );
      assert.deepStrictEqual(
        topSubMenus.map((s) => s.subMenu),
        ['⚙️ 初期設定・メンテナンス'],
        'トップレベル配下のサブメニューが「⚙️ 初期設定・メンテナンス」1項目へ集約されていること'
      );

      const maintItems = state.menuItems.filter((m) => m.menu === '⚙️ 初期設定・メンテナンス');
      const expectedMaintPairs = [
        ['📝 第一報ドキュメントのみ先行生成', 'executeFirstReportGenerationOnly'],
        ['📌 消込先なしの返書列を処理済クリア', 'clearUnmatchedNoForwardReplyColumns'],
        ['🩺 システム稼働ヘルスチェック', 'runSystemHealthCheck'],
        ['📋 3タブ初期構築・フォーマット整備', 'setupAllSheets'],
        ['📋 未返書・FAX未送信一覧シートを作成・更新', 'setupUnrepliedDashboardSheet'],
        ['↕️ 連携台帳を受診日昇順に並び替え', 'sortCurrentLedgerSheetManual'],
        ['🔄 施設マスターをkintoneから今すぐ同期', 'syncFacilityMasterFromKintoneManual'],
        ['⏰ 施設マスター自動同期トリガー設定（毎週月曜 3:00）', 'setupFacilityMasterSyncTrigger'],
        ['⏰ 未返書リマインド定期トリガー設定（毎週月・木 9:00）', 'setupReminderScheduleTrigger'],
        ['📢 未返書リストを今すぐ通知（LINE WORKS / Slack）', 'sendUnrepliedRemindersManual'],
        ['🔄 入力シートの全リセット（未処理列も消去）', 'resetInputSheetAllColumns'],
        ['📄 第一報Googleドキュメント標準テンプレート生成', 'handleCreateDefaultTemplateMenu'],
        ['🔑 スクリプトプロパティ初期化', 'initScriptPropertiesTemplate'],
        ['🔔 Slack疎通テスト通知', 'testSlackWebhookConnection'],
      ];
      expectedMaintPairs.forEach(([label, fnName]) => {
        assert(
          maintItems.some((m) => m.label === label && m.fnName === fnName),
          `メンテナンスサブメニューに「${label}」(${fnName})が格納されていること`
        );
      });
      assert(
        state.subMenus.some(
          (s) =>
            s.parentMenu === '⚙️ 初期設定・メンテナンス' &&
            s.subMenu === '🛠️ 返書管理・過去データ移行'
        ),
        '過去データ移行サブメニューが「⚙️ 初期設定・メンテナンス」配下に格納されていること'
      );
      const migrationItems = state.menuItems.filter((m) => m.menu === '🛠️ 返書管理・過去データ移行');
      assert.strictEqual(migrationItems.length, 4, '過去データ移行系メニュー4項目すべてが維持されていること');

      recordPass(
        'PR#15⑤ 厳密ヘルスチェック（your-subdomain完全一致・重複トリガー検知・秘匿値/PHI非出力）＆既存表示名維持メニュー整理',
        'runSystemHealthCheck が your-subdomain.cybozu.com 完全一致のみを未設定（仮値）として正当IDを誤検知せず、トリガー0件/不足/重複(マスター2件以上・リマインド3件以上)を正確判定し秘匿値/PHIゼロ、runUnrepliedReminderBatch非存在、onOpenの既存4表示名がmainと完全一致すること'
      );
    } finally {
      state.props = savedProps;
      state.triggers = savedTriggers;
    }
  }
}

// ============================================================================
// 4-9. PR #16: 月次大量JSON読込・270秒安全中断＆再開・重複/既消込/複数候補/競合ガード
// ============================================================================
{
  // ① 複数JSONブロック連結解析（[ID要確認]・\"エスケープ保護・不正ブロック原子停止・PHI非露出・C2失敗時案内）
  {
    state.activeSpreadsheet = new MockSpreadsheet();
    sandbox.setupAllSheets();
    const inputSheet = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');

    const multiJsonText = [
      '```json',
      JSON.stringify([
        {
          受診日: '2026-10-01',
          患者ID: '70001',
          患者氏名: 'ダミー複数1',
          連携フェーズ: '前方（紹介・受入）',
          受入形態: '外来',
          連携先施設名: '○○中央病院',
          備考: '[ID要確認] 紹介状に "引用テスト" と [角括弧] あり',
        },
      ]),
      '```',
      '',
      '[{"受診日":"2026-10-02","患者ID":"70002","患者氏名":"ダミー複数2","連携フェーズ":"前方（紹介・受入）","備考":"エスケープ\\"引用\\"と[ID要確認]"}]',
      '```json',
      JSON.stringify({
        records: [
          {
            受診日: '2026-10-03',
            患者ID: '70003',
            患者氏名: 'ダミー複数3',
            連携フェーズ: '後方（逆紹介・送出）',
          },
        ],
      }),
      '```',
      JSON.stringify({
        受診日: '2026-10-04',
        患者ID: '70004',
        患者氏名: 'ダミー複数4',
        連携フェーズ: '前方（紹介・受入）',
      }),
    ].join('\n');

    const parsedArr = sandbox.parseGeminiJsonInput(multiJsonText);
    assert.strictEqual(parsedArr.length, 4, '複数ブロック（フェンス・生配列・recordsラッパー・単一オブジェクト）が1配列4件に結合されること');
    assert.strictEqual(parsedArr[0].患者氏名, 'ダミー複数1');
    assert(parsedArr[0].備考.includes('[ID要確認]'), '文字列内の [ID要確認] で切断されないこと');
    assert(parsedArr[1].備考.includes('"引用"'), 'エスケープされた引用符で切断されないこと');
    assert.strictEqual(parsedArr[2].患者氏名, 'ダミー複数3');
    assert.strictEqual(parsedArr[3].患者氏名, 'ダミー複数4');

    // 2番目のブロックが壊れている場合: 入力シートに何も展開されず、2番目エラーを通知し、患者氏名・ID・JSON本文がエラーに含まれないこと
    const brokenMultiText = [
      '```json',
      '[{"受診日":"2026-10-01","患者ID":"79991","患者氏名":"ダミー機密患者X","連携フェーズ":"前方（紹介・受入）"}]',
      '```',
      '```json',
      '[{"受診日":"2026-10-02","患者ID":"79992","患者氏名":"ダミー機密患者Y", broken_token}]',
      '```',
    ].join('\n');

    let caughtErrMsg = '';
    try {
      sandbox.expandJsonAndMatchLedger(brokenMultiText, state.activeSpreadsheet);
      assert.fail('不正ブロックで例外が投げられるべき');
    } catch (e) {
      caughtErrMsg = String(e.message || '');
    }
    assert(caughtErrMsg.includes('2番目'), `何番目のブロックが読めなかったかがエラーに含まれること: ${caughtErrMsg}`);
    assert(!caughtErrMsg.includes('ダミー機密患者X') && !caughtErrMsg.includes('ダミー機密患者Y'), 'エラーメッセージに患者氏名が含まれないこと');
    assert(!caughtErrMsg.includes('79991') && !caughtErrMsg.includes('79992'), 'エラーメッセージに患者IDが含まれないこと');
    assert(!caughtErrMsg.includes('broken_token'), 'エラーメッセージにJSONの中身が含まれないこと');
    assert.strictEqual(inputSheet.getRange(7, 3).getValue(), '', '不正ブロック時は入力シートに1件も展開されないこと');

    // 途中切れ（閉じ括弧不足）も入力シート未展開＆PHI非露出
    let truncatedErrMsg = '';
    try {
      sandbox.expandJsonAndMatchLedger(
        '[{"患者氏名":"ダミー途中患者Z","患者ID":"79993"}]\n[{"患者氏名":"ダミー途中患者W"',
        state.activeSpreadsheet
      );
      assert.fail('途中切れJSONで例外が投げられるべき');
    } catch (e) {
      truncatedErrMsg = String(e.message || '');
    }
    assert(truncatedErrMsg.includes('2番目'), '途中切れブロック番号(2番目)が通知されること');
    assert(!truncatedErrMsg.includes('ダミー途中患者W') && !truncatedErrMsg.includes('79993'), '途中切れエラーにPHIが含まれないこと');

    // 日常用の C2 貼付で失敗した場合、大量JSON読込メニューが案内され、Slack/ログにPHIが含まれないこと
    state.logs.length = 0;
    state.httpRequests.length = 0;
    state.activeSpreadsheet.toasts.length = 0;
    inputSheet.getRange('C2').setValue(brokenMultiText);
    sandbox.onEdit({ range: inputSheet.getRange('C2') });
    const lastToast = state.activeSpreadsheet.toasts[state.activeSpreadsheet.toasts.length - 1];
    assert(lastToast && lastToast.msg.includes('📥 大量JSONを読み込む（月次チェック・100件超対応）'), 'C2失敗時トーストに大量JSON読込メニューの案内が含まれること');
    assert(!lastToast.msg.includes('ダミー機密患者Y'), 'C2失敗時トーストにPHIが含まれないこと');
    const slackReqs = state.httpRequests.filter((r) => r.url.includes('hooks.slack.com'));
    assert(slackReqs.length >= 1, 'C2失敗時にSlackエラー通知されること');
    assert(!JSON.stringify(slackReqs[slackReqs.length - 1]).includes('ダミー機密患者Y'), 'C2失敗Slack通知にPHIが含まれないこと');
    assert(!state.logs.join('\n').includes('ダミー機密患者Y'), 'C2失敗Logger.logにPHIが含まれないこと');

    recordPass(
      'PR#16① 複数JSON連結解析（括弧/エスケープ安全・不正ブロック原子停止・PHI非露出・C2案内）',
      '複数ブロックの連続貼付（[ID要確認]・\\"エスケープ含む）を1配列で読取でき、不正・途中切れブロック時は未展開停止＋ブロック番号のみ通知（PHI・JSON本文ゼロ）＋C2失敗時の大量JSON読込案内が正常動作すること'
    );
  }

  // ② 300件大量展開・自動列追加・既存未処理列保護・📥 大量JSON貼付複数セル連結＆成功時のみクリア・台帳キャッシュ1回読込
  {
    state.activeSpreadsheet = new MockSpreadsheet();
    // 26列・strictBounds有効の入力シートを用意して300件展開時の列追加(insertColumnsAfter)を検証
    state.activeSpreadsheet.insertSheet('紹介・逆紹介入力', { maxRows: 50, maxCols: 26, strictBounds: true });
    sandbox.setupAllSheets();

    const inputSheet = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
    const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
    const bulkSheet = state.activeSpreadsheet.getSheetByName('📥 大量JSON貼付');
    assert(bulkSheet, 'setupAllSheets により「📥 大量JSON貼付」シートが作成されていること');
    assert(
      String(bulkSheet.getRange(2, 1).getValue()).includes('共有範囲を広げないでください'),
      '「📥 大量JSON貼付」シート上に患者情報(PHI)の共有範囲注意が記載されていること'
    );
    assert.strictEqual(bulkSheet.getRange(3, 2).hasCheckbox(), true, 'B3に展開モード選択チェックボックスがあること');

    masterSheet.getRange(2, 1, 1, 7).setValues([
      ['FAC-B01', '○○中央病院', 'ダミー住所', '03-0000-0001', '', '', ''],
    ]);

    // 既存の未処理データ列をC列(col 3)へ1件配置
    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        {
          受診日: '2026-10-01',
          患者ID: '80000',
          患者氏名: 'ダミー既存未処理患者',
          連携フェーズ: '前方（紹介・受入）',
          受入形態: '外来',
          連携先施設名: '○○中央病院',
        },
      ]),
      state.activeSpreadsheet
    );
    assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー既存未処理患者');

    // 300件のダミーデータを3つのセル（A6, A7, A8）に100件ずつ分割貼付
    const makeBatch = (startIdx, count) =>
      Array.from({ length: count }, (_, i) => ({
        受診日: `2026-10-${String(((startIdx + i) % 28) + 1).padStart(2, '0')}`,
        患者ID: `81${String(startIdx + i).padStart(3, '0')}`,
        患者氏名: `ダミー大量患者_${startIdx + i}`,
        連携フェーズ: '前方（紹介・受入）',
        受入形態: '外来',
        連携先施設名: '○○中央病院',
        当院担当診療科: '内科',
      }));

    bulkSheet.getRange(6, 1).setValue('```json\n' + JSON.stringify(makeBatch(0, 100)) + '\n```');
    bulkSheet.getRange(7, 1).setValue('```json\n' + JSON.stringify(makeBatch(100, 100)) + '\n```');
    bulkSheet.getRange(8, 1).setValue('```json\n' + JSON.stringify(makeBatch(200, 100)) + '\n```');

    // まず B3=false（追加展開OFF）で実行 → 既存未処理列を上書きせず停止し、A6:A8の貼付内容が保持されること
    bulkSheet.getRange(3, 2).setValue(false);
    state.uiDialogs = [];
    let overwriteBlocked = false;
    try {
      sandbox.loadBulkJsonFromSheet(state.activeSpreadsheet);
    } catch (e) {
      overwriteBlocked = String(e.message || '').includes('未処理のデータ列');
    }
    assert.strictEqual(overwriteBlocked, true, 'B3=falseかつ既存未処理列ありのとき上書きせず停止すること');
    assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー既存未処理患者', '既存C列が上書きされていないこと');
    assert.notStrictEqual(String(bulkSheet.getRange(6, 1).getValue()).trim(), '', '失敗時はA6の貼付内容が消されずに残ること');
    assert.strictEqual(state.uiDialogs.length, 0, 'HtmlServiceモーダルダイアログを一切使わないこと');

    // 不正JSON貼付時の失敗でもA6:A8が消えないこと
    bulkSheet.getRange(3, 2).setValue(true);
    const savedA8 = bulkSheet.getRange(8, 1).getValue();
    bulkSheet.getRange(8, 1).setValue('[{"患者氏名":"ダミー破損", broken}]');
    let parseFailedOnBulk = false;
    try {
      sandbox.loadBulkJsonFromSheet(state.activeSpreadsheet);
    } catch (_) {
      parseFailedOnBulk = true;
    }
    assert.strictEqual(parseFailedOnBulk, true, '不正JSON時は例外停止すること');
    assert.notStrictEqual(String(bulkSheet.getRange(6, 1).getValue()).trim(), '', '解析失敗時もA6:A8が保持されること');
    assert.strictEqual(inputSheet.getRange(7, 4).getValue(), '', '解析失敗時はD列以降に何も展開されないこと');

    // 正しい300件に戻し、B3=true（右側に追加展開）で実行 → 列が自動拡張され、既存C列を保護しつつD列〜303列へ300件展開＆A6:A8クリア
    bulkSheet.getRange(8, 1).setValue(savedA8);
    inputSheet._batchOps.length = 0;
    const bulkRes = sandbox.loadBulkJsonFromSheet(state.activeSpreadsheet);
    assert.strictEqual(bulkRes.loaded, true);
    assert.strictEqual(bulkRes.expandedCount, 300, '300件すべてが展開されること');
    assert.strictEqual(bulkRes.startCol, 4, '既存C列の右側（D列=col 4）から追加展開されること');
    assert.strictEqual(bulkRes.clearedPasteArea, true, '展開成功後は貼付エリアがクリアされること');
    assert(inputSheet.getMaxColumns() >= 303, '列不足時に insertColumnsAfter で303列以上へ拡張されること');
    assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー既存未処理患者', '既存未処理C列が上書きされていないこと');
    assert.strictEqual(inputSheet.getRange(7, 4).getValue(), 'ダミー大量患者_0', '先頭展開列(D列)が一致すること');
    assert.strictEqual(inputSheet.getRange(7, 303).getValue(), 'ダミー大量患者_299', '末尾展開列(303列目)まで全300件が展開されること');
    assert.strictEqual(bulkSheet.getRange(6, 1).getValue(), '', '成功後A6がクリアされていること');
    assert.strictEqual(bulkSheet.getRange(7, 1).getValue(), '', '成功後A7がクリアされていること');
    assert.strictEqual(bulkSheet.getRange(8, 1).getValue(), '', '成功後A8がクリアされていること');
    assert(inputSheet._batchOps.includes('setBackgrounds'), '背景色が2次元配列バッチ(setBackgrounds)で書き込まれていること');
    assert.strictEqual(state.uiDialogs.length, 0, 'HtmlServiceモーダルダイアログを一切使わないこと');

    // 台帳キャッシュが300件でも1シート1回しか読まないことを直接確認
    const cacheCheck = sandbox.createLedgerLookupCache(state.activeSpreadsheet, sandbox.loadFacilityMasterList(state.activeSpreadsheet));
    for (let i = 0; i < 300; i++) {
      cacheCheck.getCandidateRowsForVisitDate('2026-10-15', `81${String(i).padStart(3, '0')}`, `ダミー大量患者_${i}`);
    }
    assert(cacheCheck.loadedSheetReads <= 2, `台帳読込回数が最大2シート（当年度+前年度）以下であること: actual=${cacheCheck.loadedSheetReads}`);

    recordPass(
      'PR#16② 300件大量展開・自動列追加・既存列保護・📥 大量JSON貼付分割連結＆成功時のみクリア・台帳キャッシュ',
      '📥 大量JSON貼付のA6〜A8分割連結読込、B3追加展開ON/OFF制御（HtmlService不使用）、失敗時貼付保持・成功時クリア、300件展開時の列自動追加と既存未処理列保護、2D配列バッチ書込、台帳1回読込キャッシュが正常動作すること'
    );
  }

  // ③ 100件チャンク完結・270秒安全境界中断＆再開二重登録防止・送信結果未確認非再送・後方消込前保護・第一報非再作成
  {
    state.activeSpreadsheet = new MockSpreadsheet();
    sandbox.setupAllSheets();
    const inputSheet = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
    const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
    const ledgerSheet = state.activeSpreadsheet.getSheetByName(sandbox.getLedgerSheetName());
    masterSheet.getRange(2, 1, 1, 7).setValues([
      ['FAC-C01', '○○中央病院', 'ダミー住所', '03-0000-0001', '', '', ''],
    ]);

    // 250件のダミー前方データ（先頭1件のみ入院＝第一報作成対象）を展開
    const records250 = Array.from({ length: 250 }, (_, i) => ({
      受診日: '2026-10-15',
      患者ID: `82${String(i).padStart(3, '0')}`,
      患者氏名: `ダミー時間患者_${i}`,
      連携フェーズ: '前方（紹介・受入）',
      受入形態: i === 0 ? '入院' : '外来',
      連携先施設名: '○○中央病院',
      当院担当診療科: '内科',
    }));
    sandbox.expandJsonAndMatchLedger(JSON.stringify(records250), state.activeSpreadsheet);

    // 100件チャンクごとに擬似時計を140秒進める（チャンク1後140s < 270s → チャンク2実行 → チャンク2後280s >= 270s → チャンク3開始前に安全中断）
    let fakeNowMs = 1000000;
    let nextKintoneId = 50001;
    state.docCopyCount = 0;
    state.httpRequests.length = 0;
    state.logs.length = 0;
    state.activeSpreadsheet.toasts.length = 0;
    state.kintoneCustomHandler = (url, options, parsedPayload) => {
      const cnt = parsedPayload && Array.isArray(parsedPayload.records) ? parsedPayload.records.length : 1;
      const ids = Array.from({ length: cnt }, () => String(nextKintoneId++));
      fakeNowMs += 140 * 1000; // チャンク送信ごとに140秒経過
      return {
        getResponseCode: () => 200,
        getContentText: () =>
          JSON.stringify({ ids: ids, revisions: ids.map(() => '1') }),
      };
    };

    try {
      // 1回目実行: 200件（2チャンク）完了直後に270秒超過で安全中断
      const run1 = sandbox.executeBatchProcess({
        ss: state.activeSpreadsheet,
        nowFn: () => fakeNowMs,
        timeBudgetMs: 270 * 1000,
      });
      assert.strictEqual(run1.interrupted, true, '270秒超過時に安全中断(interrupted: true)すること');
      assert.strictEqual(run1.interruptedPhase, 'post');
      assert.strictEqual(run1.kintonePosted, 200, '100件チャンク×2=200件が完了した境界で止まること');
      assert.strictEqual(run1.processedCount, 200);
      assert.strictEqual(run1.remainingCount, 50);
      assert.strictEqual(run1.docsGenerated, 1, '入院1件目の第一報が生成されること');
      assert.strictEqual(state.docCopyCount, 1);
      assert.strictEqual(ledgerSheet.getLastRow(), 201, '台帳へ200件分（ヘッダ込みlastRow 201）がチャンク単位で追記済であること');
      assert.strictEqual(inputSheet.getRange(4, 3).getValue(), '✅ kintone反映済', '処理済み列(C列)が反映済と記録されていること');
      assert.strictEqual(inputSheet.getRange(4, 202).getValue(), '✅ kintone反映済', '200件目(col 202)が反映済と記録されていること');
      assert.strictEqual(inputSheet.getRange(4, 203).getValue(), '⏳ 未連携', '201件目(col 203)は未連携のまま残っていること');
      assert(String(inputSheet.getRange(16, 3).getValue()).startsWith('https://docs.google.com/'), '第一報URLが16行目へ記録されていること');

      // 中断時のトースト・ログ・SlackにPHIが含まれないこと
      const pauseToast = state.activeSpreadsheet.toasts[state.activeSpreadsheet.toasts.length - 1];
      assert(pauseToast && pauseToast.msg.includes('200件') && pauseToast.msg.includes('50件'), '中断トーストに処理済・残り件数が表示されること');
      assert(!pauseToast.msg.includes('ダミー時間患者'), '中断トーストに患者情報が含まれないこと');
      assert(!state.logs.join('\n').includes('ダミー時間患者'), '中断ログに患者情報が含まれないこと');

      // 2回目実行（再開）: 既に反映済みの200件は二重POSTされず、残り50件のみPOSTされ、第一報も再作成されないこと
      fakeNowMs = 2000000;
      const postCallsBeforeResume = state.httpRequests.filter(
        (r) => r.url.includes('/k/v1/records.json') && r.options.method === 'post'
      ).length;
      const run2 = sandbox.executeBatchProcess({
        ss: state.activeSpreadsheet,
        nowFn: () => fakeNowMs,
        timeBudgetMs: 270 * 1000,
      });
      const postCallsAfterResume = state.httpRequests.filter(
        (r) => r.url.includes('/k/v1/records.json') && r.options.method === 'post'
      ).length;
      assert.strictEqual(run2.interrupted, false, '再開後は残り50件を完走すること');
      assert.strictEqual(run2.kintonePosted, 50, '再開時は未反映の50件のみPOSTされ、既反映200件は二重登録されないこと');
      assert.strictEqual(postCallsAfterResume - postCallsBeforeResume, 1, '再開時のPOSTは残り1チャンク(50件)のみであること');
      assert.strictEqual(run2.docsGenerated, 0, '再開時に既存の第一報ドキュメントが作り直されないこと');
      assert.strictEqual(state.docCopyCount, 1, 'DriveApp.makeCopyが追加呼び出しされていないこと');
      assert.strictEqual(ledgerSheet.getLastRow(), 251, '台帳は合計250件（ヘッダ込みlastRow 251・重複なし）であること');
      assert.strictEqual(inputSheet.getRange(7, 3).getValue(), '', '全件完了後は入力列が自動クリアされていること');

      // 後方（消込先あり）列が POST 後に 270秒超過で PUT 前に中断された場合: 消されず「⏳ 返書消込待ち（POST済）」となり、再開で再POSTせずPUTのみ完了してクリアされること
      ledgerSheet.getRange(252, 1, 1, 19).setValues([
        [
          '60001', '2026-10-01 09:00:00', '2026-10-01', '83001', 'ダミー後方消込患者',
          '前方（紹介・受入）', '外来', 'FAC-C01', '○○中央病院',
          '内科', 'ダミー紹介医', '内科', '', '未作成', '', '', '不要', '', '内科',
        ],
      ]);
      sandbox.expandJsonAndMatchLedger(
        JSON.stringify([
          {
            受診日: '2026-10-20',
            患者ID: '83001',
            患者氏名: 'ダミー後方消込患者',
            連携フェーズ: '後方（逆紹介・送出）',
            受入形態: '外来',
            連携先施設名: '○○中央病院',
            連携先医師名: 'ダミー紹介医',
            当院担当診療科: '内科',
          },
        ]),
        state.activeSpreadsheet
      );
      assert.strictEqual(inputSheet.getRange(18, 3).getValue(), 'kintone#60001 (2026-10-01受診分)', '後方列に消込先ターゲットIDが自動設定されること');

      fakeNowMs = 3000000;
      state.kintoneCustomHandler = (url, options, parsedPayload) => {
        const method = String(options.method || '').toLowerCase();
        if (method === 'post') {
          fakeNowMs += 280 * 1000; // POST直後に270秒超過させてPUT前に中断
          return {
            getResponseCode: () => 200,
            getContentText: () => JSON.stringify({ ids: ['60002'], revisions: ['1'] }),
          };
        }
        return {
          getResponseCode: () => 200,
          getContentText: () =>
            JSON.stringify({ records: (parsedPayload.records || []).map((r) => ({ id: String(r.id) })) }),
        };
      };

      const bwRun1 = sandbox.executeBatchProcess({
        ss: state.activeSpreadsheet,
        nowFn: () => fakeNowMs,
        timeBudgetMs: 270 * 1000,
      });
      assert.strictEqual(bwRun1.interrupted, true);
      assert.strictEqual(bwRun1.interruptedPhase, 'put', 'POST完了後・PUT開始前で安全中断すること');
      assert.strictEqual(bwRun1.kintonePosted, 1);
      assert.strictEqual(bwRun1.kintonePutUpdated, 0);
      assert.strictEqual(inputSheet.getRange(4, 3).getValue(), '⏳ 返書消込待ち（POST済）', '消込先あり後方列は消込完了まで完了扱いにしないこと');
      assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー後方消込患者', '消込完了前に入力シートから消されないこと');

      // 再開: POSTはスキップし、PUTのみ実行して台帳更新＆クリア完了すること
      fakeNowMs = 4000000;
      const bwRun2 = sandbox.executeBatchProcess({
        ss: state.activeSpreadsheet,
        nowFn: () => fakeNowMs,
        timeBudgetMs: 270 * 1000,
      });
      assert.strictEqual(bwRun2.interrupted, false);
      assert.strictEqual(bwRun2.kintonePosted, 0, '再開時に後方レコードが二重POSTされないこと');
      assert.strictEqual(bwRun2.kintonePutUpdated, 1, '再開時に返書消込PUTが実行されること');
      assert.strictEqual(bwRun2.ledgerUpdated, 1, '台帳の返書ステータス・返書日が更新されること');
      assert.strictEqual(inputSheet.getRange(7, 3).getValue(), '', '消込完了後に初めて入力シートからクリアされること');

      // 送信結果が分からない通信エラー失敗のあと、自動再送されず「⚠ 送信結果未確認（kintone/台帳要確認）」となり、再実行でも再送されないこと
      sandbox.expandJsonAndMatchLedger(
        JSON.stringify([
          {
            受診日: '2026-10-25',
            患者ID: '84001',
            患者氏名: 'ダミー通信障害患者1',
            連携フェーズ: '前方（紹介・受入）',
            受入形態: '外来',
            連携先施設名: '○○中央病院',
          },
          {
            受診日: '2026-10-25',
            患者ID: '84002',
            患者氏名: 'ダミー通信障害患者2',
            連携フェーズ: '前方（紹介・受入）',
            受入形態: '外来',
            連携先施設名: '○○中央病院',
          },
        ]),
        state.activeSpreadsheet
      );

      let postAttemptOnUncertain = 0;
      state.kintoneCustomHandler = (url, options) => {
        if (String(options.method || '').toLowerCase() === 'post') {
          postAttemptOnUncertain++;
          throw new Error('Socket timeout during kintone POST');
        }
        return { getResponseCode: () => 200, getContentText: () => '{}' };
      };
      let uncertainThrown = false;
      try {
        sandbox.executeBatchProcess({ ss: state.activeSpreadsheet });
      } catch (e) {
        uncertainThrown = Boolean(e && e.isUncertainResult);
      }
      assert.strictEqual(uncertainThrown, true, '通信エラー時に isUncertainResult 付き例外で停止すること');
      assert.strictEqual(postAttemptOnUncertain, 1, '通信エラー時に同一チャンクを自動再送しないこと');
      assert.strictEqual(inputSheet.getRange(4, 3).getValue(), '⚠ 送信結果未確認（kintone/台帳要確認）', '失敗チャンク列に送信結果未確認ステータスが表示されること');
      assert.strictEqual(inputSheet.getRange(4, 4).getValue(), '⚠ 送信結果未確認（kintone/台帳要確認）');
      assert(inputSheet.getRange(4, 3).getNote().includes('kintone'), '4行目メモにkintoneと台帳の確認案内があること');

      // そのまま再実行しても送信結果未確認の列は自動で再送されないこと
      const retryRes = sandbox.executeBatchProcess({ ss: state.activeSpreadsheet });
      assert.strictEqual(postAttemptOnUncertain, 1, '再実行しても送信結果未確認チャンクは自動再送されないこと');
      assert.strictEqual(retryRes.kintonePosted, 0);
    } finally {
      state.kintoneCustomHandler = null;
    }

    recordPass(
      'PR#16③ 100件チャンク完結・270秒安全中断＆再開・送信結果未確認非再送・後方消込前保護・第一報非再作成',
      '100件チャンク単位でPOST→台帳→入力列記録が完結し、270秒超過時はチャンク完了境界で安全中断・再開時二重登録ゼロ、第一報非再作成、消込先あり後方の消込前クリア抑止、通信エラー時の自動再送停止＆未確認表示が正常動作すること'
    );
  }

  // ④ 展開時/再照合時重複・同日別科・バッチ内重複・解除(🔓)/改変無効化/左詰め維持・消込先ID競合解除拒否・片方空欄ID＆前年度照合
  {
    state.activeSpreadsheet = new MockSpreadsheet();
    sandbox.setupAllSheets();
    const inputSheet = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
    const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
    const curLedgerSheet = state.activeSpreadsheet.getSheetByName(sandbox.getLedgerSheetName());
    const prevFy = sandbox.getFiscalYear('2026-10-10') - 1; // 2025年度
    const prevLedgerSheet = sandbox.getOrCreateLedgerSheet(prevFy, state.activeSpreadsheet);

    masterSheet.getRange(2, 1, 1, 7).setValues([
      ['FAC-D10', '○○中央病院', 'ダミー住所', '03-0000-0001', '', '', ''],
    ]);

    // 当年度台帳:
    // #901: 脳神経外科・ダミー医師X・紹介先=脳神経内科外科・当院担当=脳神経内科外科
    // #902: 患者IDあり「0095002」・氏名「ダミー片方ID患者A」
    // #903: 患者ID空欄「」・氏名「ダミー片方ID患者B」
    // #904: 未返書前方（同一消込先ID競合検証用）
    curLedgerSheet.getRange(2, 1, 4, 19).setValues([
      [
        '901', '2026-10-10 09:00:00', '2026-10-10', '95001', 'ダミー重複患者1',
        '前方（紹介・受入）', '外来', 'FAC-D10', '○○中央病院',
        '脳神経外科', 'ダミー医師X', '脳神経内科外科', '溝上泰一朗', '未作成', '', '', '不要', '', '脳神経内科外科',
      ],
      [
        '902', '2026-10-10 09:00:00', '2026-10-10', '0095002', 'ダミー片方ID患者A',
        '前方（紹介・受入）', '外来', 'FAC-D10', '○○中央病院',
        '内科', 'ダミー医師Y', '内科', '大江健介', '未作成', '', '', '不要', '', '内科',
      ],
      [
        '903', '2026-10-10 09:00:00', '2026-10-10', '', 'ダミー片方ID患者B',
        '前方（紹介・受入）', '外来', 'FAC-D10', '○○中央病院',
        '内科', 'ダミー医師Y', '内科', '大江健介', '未作成', '', '', '不要', '', '内科',
      ],
      [
        '904', '2026-10-01 09:00:00', '2026-10-01', '95004', 'ダミー競合返書患者',
        '前方（紹介・受入）', '外来', 'FAC-D10', '○○中央病院',
        '内科', 'ダミー医師Z', '内科', '大江健介', '未作成', '', '', '不要', '', '内科',
      ],
    ]);

    // 前年度台帳（2025年度）: #801（2025-11-15受診）
    prevLedgerSheet.getRange(2, 1, 1, 19).setValues([
      [
        '801', '2025-11-15 09:00:00', '2025-11-15', '95005', 'ダミー前年度患者',
        '前方（紹介・受入）', '外来', 'FAC-D10', '○○中央病院',
        '内科', 'ダミー医師P', '内科', '大江健介', '未作成', '', '', '不要', '', '内科',
      ],
    ]);

    // 展開時点で全ガードを検証:
    // C(3): #901と「脳外」vs「脳神経外科」表記ゆれ統一 → ⛔ 重複検出（既存: kintone#901）
    // D(4): #901と整形外科違い → ⚠ 同日別科の既存あり（kintone#901）
    // E(5): #902に対し入力側患者ID空欄・氏名一致 → ⛔ 重複検出（既存: kintone#902）
    // F(6): #903（台帳側ID空欄）に対し入力側IDあり・氏名一致 → ⛔ 重複検出（既存: kintone#903）
    // G(7): 前年度(2025-11-15)の#801と重複 → ⛔ 重複検出（既存: kintone#801）
    // H(8): 新規前方（バッチ内比較元）
    // I(9): H列と完全重複 → ⛔ バッチ内重複（H列と重複）
    // J(10): H列と同日別科 → ⚠ バッチ内同日別科（H列）
    // K(11): #904 への1件目返書 → 正常照合（⏳ 未連携）
    // L(12): #904 への2件目返書 → ⚠ 同一消込先ID重複（K列と競合）
    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        { 受診日: '2026-10-10', 患者ID: '95001', 患者氏名: 'ダミー重複患者1', 連携フェーズ: '前方（紹介・受入）', 連携先施設名: '○○中央病院', 連携先診療科: '脳外', 連携先医師名: 'ダミー医師X', 当院担当診療科: '脳神経内科外科', 紹介先診療科: '脳神経内科外科' },
        { 受診日: '2026-10-10', 患者ID: '95001', 患者氏名: 'ダミー重複患者1', 連携フェーズ: '前方（紹介・受入）', 連携先施設名: '○○中央病院', 連携先診療科: '整形外科', 連携先医師名: 'ダミー医師X', 当院担当診療科: '整形外科', 紹介先診療科: '整形外科' },
        { 受診日: '2026-10-10', 患者ID: '', 患者氏名: 'ダミー片方ID患者A', 連携フェーズ: '前方（紹介・受入）', 連携先施設名: '○○中央病院', 連携先診療科: '内科', 連携先医師名: 'ダミー医師Y', 当院担当診療科: '内科', 紹介先診療科: '内科' },
        { 受診日: '2026-10-10', 患者ID: '95003', 患者氏名: 'ダミー片方ID患者B', 連携フェーズ: '前方（紹介・受入）', 連携先施設名: '○○中央病院', 連携先診療科: '内科', 連携先医師名: 'ダミー医師Y', 当院担当診療科: '内科', 紹介先診療科: '内科' },
        { 受診日: '2025-11-15', 患者ID: '95005', 患者氏名: 'ダミー前年度患者', 連携フェーズ: '前方（紹介・受入）', 連携先施設名: '○○中央病院', 連携先診療科: '内科', 連携先医師名: 'ダミー医師P', 当院担当診療科: '内科', 紹介先診療科: '内科' },
        { 受診日: '2026-10-18', 患者ID: '95008', 患者氏名: 'ダミーバッチ患者', 連携フェーズ: '前方（紹介・受入）', 連携先施設名: '○○中央病院', 連携先診療科: '脳神経外科', 連携先医師名: 'ダミー医師M', 当院担当診療科: '脳神経内科外科', 紹介先診療科: '脳神経内科外科' },
        { 受診日: '2026-10-18', 患者ID: '95008', 患者氏名: 'ダミーバッチ患者', 連携フェーズ: '前方（紹介・受入）', 連携先施設名: '○○中央病院', 連携先診療科: '脳外', 連携先医師名: 'ダミー医師M', 当院担当診療科: '脳神経内科外科', 紹介先診療科: '脳神経内科外科' },
        { 受診日: '2026-10-18', 患者ID: '95008', 患者氏名: 'ダミーバッチ患者', 連携フェーズ: '前方（紹介・受入）', 連携先施設名: '○○中央病院', 連携先診療科: '整形外科', 連携先医師名: 'ダミー医師M', 当院担当診療科: '整形外科', 紹介先診療科: '整形外科' },
        { 受診日: '2026-10-19', 患者ID: '95004', 患者氏名: 'ダミー競合返書患者', 連携フェーズ: '返書（経過・結果報告）', 連携先施設名: '○○中央病院', 連携先医師名: 'ダミー医師Z' },
        { 受診日: '2026-10-20', 患者ID: '95004', 患者氏名: 'ダミー競合返書患者', 連携フェーズ: '返書（経過・結果報告）', 連携先施設名: '○○中央病院', 連携先医師名: 'ダミー医師Z' },
      ]),
      state.activeSpreadsheet
    );

    assert.strictEqual(inputSheet.getRange(4, 3).getValue(), '⛔ 重複検出（既存: kintone#901）', '脳外 vs 脳神経外科が展開時に重複検出されること');
    assert.strictEqual(inputSheet.getRange(4, 4).getValue(), '⚠ 同日別科の既存あり（kintone#901）', '展開時に同日別科が検出されること');
    assert.strictEqual(inputSheet.getRange(4, 5).getValue(), '⛔ 重複検出（既存: kintone#902）', '入力側ID空欄・台帳側IDありでも氏名一致で重複検出されること');
    assert.strictEqual(inputSheet.getRange(4, 6).getValue(), '⛔ 重複検出（既存: kintone#903）', '台帳側ID空欄・入力側IDありでも氏名一致で重複検出されること');
    assert.strictEqual(inputSheet.getRange(4, 7).getValue(), '⛔ 重複検出（既存: kintone#801）', '前年度受診日も前年度台帳と照合して重複検出されること');
    assert.strictEqual(inputSheet.getRange(4, 8).getValue(), '⏳ 未連携');
    assert.strictEqual(inputSheet.getRange(4, 9).getValue(), '⛔ バッチ内重複（H列と重複）', 'バッチ内重複が表示されること');
    assert.strictEqual(inputSheet.getRange(4, 10).getValue(), '⚠ バッチ内同日別科（H列）', 'バッチ内同日別科が表示されること');
    assert.strictEqual(inputSheet.getRange(4, 11).getValue(), '⏳ 未連携');
    assert.strictEqual(inputSheet.getRange(4, 12).getValue(), '⚠ 同一消込先ID重複（K列と競合）', '同じ消込先IDの2列目が競合停止すること');

    // L列（⚠ 同一消込先ID重複）は 🔓 で解除できないこと
    inputSheet.setActiveRange(inputSheet.getRange(4, 12, 1, 1));
    const rejectUnlockRes = sandbox.unlockDuplicateGuardForSelectedColumns(state.activeSpreadsheet);
    assert.strictEqual(rejectUnlockRes.unlockedCount, 0, '⚠ 同一消込先ID重複は解除されないこと');
    assert.deepStrictEqual(Array.from(rejectUnlockRes.rejectedConflictColumns), [12]);
    assert.strictEqual(inputSheet.getRange(4, 12).getValue(), '⚠ 同一消込先ID重複（K列と競合）');

    // D列（同日別科）と J列（バッチ内同日別科）を 🔓 で解除 → 4行目メモにハッシュのみ保存されPHIが含まれないこと
    const unlockRes = sandbox.unlockDuplicateGuardForSelectedColumns(state.activeSpreadsheet, [4, 10]);
    assert.strictEqual(unlockRes.unlockedCount, 2);
    assert.strictEqual(inputSheet.getRange(4, 4).getValue(), '🔓 重複確認済（登録許可）');
    assert.strictEqual(inputSheet.getRange(4, 10).getValue(), '🔓 重複確認済（登録許可）');
    const d4Note = inputSheet.getRange(4, 4).getNote();
    assert(d4Note.includes('[UNLOCK_HASH:'), '解除ハッシュが4行目メモに保存されること');
    assert(!d4Note.includes('ダミー重複患者1') && !d4Note.includes('95001'), '解除判定情報に患者情報(PHI)が平文保存されないこと');

    // 🔍 全列の5重ロック再照合を実行しても、未編集の D列・J列 の 🔓 は上書きされないこと
    sandbox.reRunFiveLockMatchingForAllColumns(state.activeSpreadsheet);
    assert.strictEqual(inputSheet.getRange(4, 4).getValue(), '🔓 重複確認済（登録許可）', '再照合で未編集の🔓が上書きされないこと');
    assert.strictEqual(inputSheet.getRange(4, 10).getValue(), '🔓 重複確認済（登録許可）', '再照合で未編集のバッチ内🔓が上書きされないこと');

    // J列の内容を修正してから再照合すると、解除が無効になって再び重複チェックされること
    inputSheet.getRange(11, 10).setValue('脳神経外科');
    inputSheet.getRange(13, 10).setValue('脳神経内科外科');
    inputSheet.getRange(20, 10).setValue('脳神経内科外科');
    sandbox.reRunFiveLockMatchingForAllColumns(state.activeSpreadsheet);
    assert.strictEqual(
      inputSheet.getRange(4, 10).getValue(),
      '⛔ バッチ内重複（H列と重複）',
      '解除後に列内容を修正すると解除が無効になり再度重複チェックされること'
    );

    // 月次一括除外で C, E, F, G, I, J が除外されたあと、D列の 🔓 が C列へ左詰めされて状態とハッシュメモが維持されること
    state.uiAlertResponse = 'YES';
    const exclMoveRes = sandbox.excludeMonthlyNonMissingColumns(state.activeSpreadsheet);
    assert.strictEqual(exclMoveRes.excluded, true);
    assert.strictEqual(inputSheet.getRange(4, 3).getValue(), '🔓 重複確認済（登録許可）', '左詰めで動いた列に🔓状態が一緒に移ること');
    assert(inputSheet.getRange(4, 3).getNote().includes('[UNLOCK_HASH:'), '左詰めで動いた列に解除ハッシュメモも一緒に移ること');
    assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー重複患者1');

    // 一括実行: C列(🔓解除済・同日別科) と D列(新規H) が POST され、E列(K返書)が PUT され、F列(L競合返書)は競合のまま消されずに残ること
    state.httpRequests.length = 0;
    const batchAfterUnlock = sandbox.executeBatchProcess({ ss: state.activeSpreadsheet });
    assert.strictEqual(batchAfterUnlock.kintonePosted, 2, '🔓解除済列(同日別科)と新規列の2件がPOSTされること');
    assert.strictEqual(batchAfterUnlock.kintonePutUpdated, 1, '非競合の1件目返書のみPUTされること');
    assert.strictEqual(inputSheet.getRange(4, 3).getValue(), '⚠ 同一消込先ID重複（E列と競合）', '同一消込先ID競合列は競合解決前に入力シートから消されないこと');

    // 🔓解除したあとに列内容を修正して直接 executeBatchProcess を実行しても、解除が無効になって重複停止されること
    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        {
          受診日: '2026-10-10',
          患者ID: '95001',
          患者氏名: 'ダミー重複患者1',
          連携フェーズ: '前方（紹介・受入）',
          連携先施設名: '○○中央病院',
          連携先診療科: '脳神経外科',
          連携先医師名: 'ダミー医師X',
          当院担当診療科: '脳神経内科外科',
          紹介先診療科: '脳神経内科外科',
        },
      ]),
      state.activeSpreadsheet
    );
    const dupColNum = 4; // C列に競合返書が残っているためD列に展開
    assert.strictEqual(inputSheet.getRange(4, dupColNum).getValue(), '⛔ 重複検出（既存: kintone#901）');
    sandbox.unlockDuplicateGuardForSelectedColumns(state.activeSpreadsheet, [dupColNum]);
    assert.strictEqual(inputSheet.getRange(4, dupColNum).getValue(), '🔓 重複確認済（登録許可）');
    // 解除後に連携先医師名を変更してから一括実行 →
    // 1) D列は解除ハッシュ不一致により無効化され、POSTされず同日別科停止になること
    // 2) C列の旧競合返書（kintone#904）も、既に台帳で消込完了済のため後の日付で上書きPUTされず要確認停止のまま残ること
    inputSheet.getRange(12, dupColNum).setValue('ダミー変更医師Z');
    const batchAfterEditedUnlock = sandbox.executeBatchProcess({ ss: state.activeSpreadsheet });
    assert.strictEqual(batchAfterEditedUnlock.kintonePosted, 0, '解除後に内容変更された列は一括実行でも解除無効となりPOSTされないこと');
    assert.strictEqual(batchAfterEditedUnlock.kintonePutUpdated, 0, '既に消込済みの対象ID(#904)を指す競合返書は再実行でも上書きPUTされないこと');
    assert.strictEqual(
      inputSheet.getRange(4, 3).getValue(),
      '⚠ 既消込要確認（返書日不一致/複数候補/返書不要）',
      '既に消込完了済みの消込先IDを持つ競合列は上書き防止のため要確認で止まり消えないこと'
    );
    assert.strictEqual(
      inputSheet.getRange(4, dupColNum).getValue(),
      '⚠ 同日別科の既存あり（kintone#901）',
      '解除後に内容変更された列は再チェック結果（同日別科）へ戻ること'
    );

    recordPass(
      'PR#16④ 展開/再照合時重複・同日別科・バッチ内重複・🔓解除/改変無効化/左詰め維持・競合解除拒否・片方空欄ID＆前年度照合',
      '展開時・再照合時重複、脳外/脳神経外科表記統一、同日別科・バッチ内重複、片方空欄ID氏名照合、前年度台帳照合、🔓解除(PHI非保存ハッシュ・再照合/一括実行維持・編集時無効化・左詰め維持)、⚠ 同一消込先ID重複の解除拒否と非消去がすべて正常動作すること'
    );
  }

  // ⑤ 既消込済返書厳格3条件・2回目紹介保護・同一読込内未登録前方区別・5重ロック複数候補停止＆手動ID指定・後方複数候補保護・月次一括除外＆片方空欄保護＆キャンセル保護
  {
    state.activeSpreadsheet = new MockSpreadsheet();
    sandbox.setupAllSheets();
    const inputSheet = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
    const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
    const ledgerSheet = state.activeSpreadsheet.getSheetByName(sandbox.getLedgerSheetName());
    masterSheet.getRange(2, 1, 2, 7).setValues([
      ['FAC-E01', '○○中央病院', 'ダミー住所1', '03-0000-0001', '', '', ''],
      ['FAC-E02', '△△中央病院', 'ダミー住所2', '03-0000-0002', '', '', ''],
    ]);

    ledgerSheet.getRange(2, 1, 7, 19).setValues([
      // #701: 厳格既消込済（作成・送付完了、返書日 2026-10-12、単一候補）
      ['701', '2026-10-01 09:00:00', '2026-10-01', '96001', 'ダミー既消込患者1', '前方（紹介・受入）', '外来', 'FAC-E01', '○○中央病院', '内科', 'ダミー医師A', '内科', '大江健介', '作成・送付完了', '2026-10-12', '', '不要', '', '内科'],
      // #702: 返書不要（医師判断）→ 一括除外不可
      ['702', '2026-10-01 09:00:00', '2026-10-01', '96002', 'ダミー返書不要患者', '前方（紹介・受入）', '外来', 'FAC-E01', '○○中央病院', '内科', 'ダミー医師A', '内科', '大江健介', '返書不要（医師判断）', '', '', '不要', '', '内科'],
      // #703, #704: 同一患者・施設・医師の完了済み前方が2件 → 複数候補のため一括除外不可
      ['703', '2026-09-01 09:00:00', '2026-09-01', '96003', 'ダミー2回完了患者', '前方（紹介・受入）', '外来', 'FAC-E01', '○○中央病院', '内科', 'ダミー医師A', '内科', '大江健介', '作成・送付完了', '2026-09-10', '', '不要', '', '内科'],
      ['704', '2026-10-01 09:00:00', '2026-10-01', '96003', 'ダミー2回完了患者', '前方（紹介・受入）', '外来', 'FAC-E01', '○○中央病院', '内科', 'ダミー医師A', '内科', '大江健介', '作成・送付完了', '2026-10-15', '', '不要', '', '内科'],
      // #705, #706: 未返書の前方が2件（複数候補停止検証用）
      ['705', '2026-10-01 09:00:00', '2026-10-01', '96005', 'ダミー複数候補患者', '前方（紹介・受入）', '外来', 'FAC-E01', '○○中央病院', '内科', 'ダミー医師B', '内科', '大江健介', '未作成', '', '', '不要', '', '内科'],
      ['706', '2026-10-08 09:00:00', '2026-10-08', '96005', 'ダミー複数候補患者', '前方（紹介・受入）', '外来', 'FAC-E01', '○○中央病院', '内科', 'ダミー医師B', '内科', '大江健介', '未作成', '', '', '不要', '', '内科'],
      // #707: 片方空欄重複検証用（台帳は連携先診療科='内科'、入力は空欄）
      ['707', '2026-10-10 09:00:00', '2026-10-10', '96007', 'ダミー片方空欄患者', '前方（紹介・受入）', '外来', 'FAC-E01', '○○中央病院', '内科', 'ダミー医師C', '内科', '大江健介', '未作成', '', '', '不要', '', '内科'],
    ]);

    // 10列を展開:
    // C(3): 厳格既消込済返書（#701 返書日2026-10-12完全一致・単一候補）→ ✅ 既消込済（一括除外対象）
    // D(4): #701 に対する2回目紹介の返書（返書日 2026-10-25 不一致）→ ⚠ 既消込要確認（残す）
    // E(5): #702（返書不要）への返書 → ⚠ 既消込要確認（残す）
    // F(6): #703/#704（複数完了候補）への返書 → ⚠ 既消込要確認（残す）
    // G(7): 複数未返書候補（#705/#706）への返書 → ⚠ 候補あり・18行目空＆#FFF2CC（残す）
    // H(8): 複数未返書候補（#705/#706）への後方 → ⚠ 候補あり・18行目空＆#FFF2CC（後方新規登録も停止・残す）
    // I(9): 同一読込内の未登録前方紹介（新規漏れ・残す）
    // J(10): I列に対応する返書 → 📌 消込先なし＋同一読込内(I列)未登録前方ありメモ（残す）
    // K(11): #707 に対し連携先診療科が空欄の重複候補 → ⛔ 重複検出＋[要確認:片方空欄]（一括除外しない・残す）
    // L(12): 報告書・お手紙 → ⏭ 連携対象外（確認済）（一括除外対象）
    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        { 受診日: '2026-10-12', 患者ID: '96001', 患者氏名: 'ダミー既消込患者1', 連携フェーズ: '返書（経過・結果報告）', 連携先施設名: '○○中央病院', 連携先医師名: 'ダミー医師A' },
        { 受診日: '2026-10-25', 患者ID: '96001', 患者氏名: 'ダミー既消込患者1', 連携フェーズ: '返書（経過・結果報告）', 連携先施設名: '○○中央病院', 連携先医師名: 'ダミー医師A' },
        { 受診日: '2026-10-12', 患者ID: '96002', 患者氏名: 'ダミー返書不要患者', 連携フェーズ: '返書（経過・結果報告）', 連携先施設名: '○○中央病院', 連携先医師名: 'ダミー医師A' },
        { 受診日: '2026-10-15', 患者ID: '96003', 患者氏名: 'ダミー2回完了患者', 連携フェーズ: '返書（経過・結果報告）', 連携先施設名: '○○中央病院', 連携先医師名: 'ダミー医師A' },
        { 受診日: '2026-10-15', 患者ID: '96005', 患者氏名: 'ダミー複数候補患者', 連携フェーズ: '返書（経過・結果報告）', 連携先施設名: '○○中央病院', 連携先医師名: 'ダミー医師B' },
        { 受診日: '2026-10-16', 患者ID: '96005', 患者氏名: 'ダミー複数候補患者', 連携フェーズ: '後方（逆紹介・送出）', 連携先施設名: '○○中央病院', 連携先医師名: 'ダミー医師B', 当院担当診療科: '内科' },
        { 受診日: '2026-10-18', 患者ID: '96009', 患者氏名: 'ダミー同読込患者', 連携フェーズ: '前方（紹介・受入）', 連携先施設名: '○○中央病院', 連携先診療科: '内科', 連携先医師名: 'ダミー医師Q', 当院担当診療科: '内科', 紹介先診療科: '内科' },
        { 受診日: '2026-10-20', 患者ID: '96009', 患者氏名: 'ダミー同読込患者', 連携フェーズ: '返書（経過・結果報告）', 連携先施設名: '○○中央病院', 連携先医師名: 'ダミー医師Q' },
        { 受診日: '2026-10-10', 患者ID: '96007', 患者氏名: 'ダミー片方空欄患者', 連携フェーズ: '前方（紹介・受入）', 連携先施設名: '○○中央病院', 連携先診療科: '', 連携先医師名: 'ダミー医師C', 当院担当診療科: '内科', 紹介先診療科: '内科' },
        { 受診日: '2026-10-20', 患者ID: '96010', 患者氏名: 'ダミー対象外患者', 連携フェーズ: '報告書・お手紙', 連携先施設名: '○○中央病院' },
      ]),
      state.activeSpreadsheet
    );

    assert.strictEqual(inputSheet.getRange(4, 3).getValue(), '✅ 既消込済（既存: kintone#701 / 返書日:2026-10-12）');
    assert.strictEqual(inputSheet.getRange(4, 4).getValue(), '⚠ 既消込要確認（返書日不一致/複数候補/返書不要）', '返書日不一致の2回目紹介返書は既消込済にしないこと');
    assert.strictEqual(inputSheet.getRange(4, 5).getValue(), '⚠ 既消込要確認（返書日不一致/複数候補/返書不要）', '返書不要（医師判断）は既消込済にしないこと');
    assert.strictEqual(inputSheet.getRange(4, 6).getValue(), '⚠ 既消込要確認（返書日不一致/複数候補/返書不要）', '既消込候補が複数の場合は既消込済にしないこと');
    assert.strictEqual(inputSheet.getRange(4, 7).getValue(), '⚠ 候補あり（施設/医師名要確認）', '複数候補返書は自動消込せず停止すること');
    assert.strictEqual(inputSheet.getRange(18, 7).getValue(), '', '複数候補返書の18行目に優先1件を自動入力しないこと');
    assert.strictEqual(inputSheet.getRange(18, 7).getBackground(), '#FFF2CC', '複数候補返書の18行目背景が薄黄色(#FFF2CC)であること');
    assert(inputSheet.getRange(18, 7).getNote().includes('kintone#706') && inputSheet.getRange(18, 7).getNote().includes('kintone#705'), '18行目メモに全候補が表示されること');
    assert.strictEqual(inputSheet.getRange(4, 8).getValue(), '⚠ 候補あり（施設/医師名要確認）', '複数候補後方列も自動消込せず停止すること');
    assert.strictEqual(inputSheet.getRange(18, 8).getValue(), '');
    assert.strictEqual(inputSheet.getRange(4, 10).getValue(), '📌 消込先なし（単独報告／過去分）');
    assert(inputSheet.getRange(18, 10).getNote().includes('同一読込内（I列）に対応する未登録の前方紹介があります'), '同一読込内に未登録前方紹介がある返書がメモで区別されること');
    assert.strictEqual(inputSheet.getRange(4, 11).getValue(), '⛔ 重複検出（既存: kintone#707）');
    assert(inputSheet.getRange(4, 11).getNote().includes('[要確認:片方空欄]'), '片方空欄の重複候補に要確認マーカーが付くこと');
    assert.strictEqual(inputSheet.getRange(4, 12).getValue(), '⏭ 連携対象外（確認済）');

    // 月次一括除外: キャンセル(NO)時は何も消えず、確認画面にPHIが出ず、HtmlServiceを使わないこと
    state.uiAlerts = [];
    state.uiDialogs = [];
    state.uiAlertResponse = 'NO';
    const cancelRes = sandbox.excludeMonthlyNonMissingColumns(state.activeSpreadsheet);
    assert.strictEqual(cancelRes.excluded, false);
    assert.strictEqual(state.uiAlerts.length, 1, 'SpreadsheetApp.getUi().alert で確認画面を出すこと');
    assert.strictEqual(state.uiDialogs.length, 0, 'HtmlService を使わないこと');
    assert(!state.uiAlerts[0].prompt.includes('ダミー既消込患者1') && !state.uiAlerts[0].prompt.includes('96001'), '確認ダイアログに患者情報(PHI)が含まれないこと');
    assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー既消込患者1', 'キャンセル時は何も消えないこと');

    // 月次一括除外: YES時は厳格な C(既消込済) と L(連携対象外) の2列のみ除外され、要確認・片方空欄重複・候補あり・📌 消込先なし・新規漏れの8列が残ること
    state.uiAlertResponse = 'YES';
    const exclRes = sandbox.excludeMonthlyNonMissingColumns(state.activeSpreadsheet);
    assert.strictEqual(exclRes.excluded, true);
    assert.strictEqual(exclRes.excludedCount, 2, '厳格既消込済1件＋連携対象外1件の計2列のみ除外されること');
    assert.strictEqual(exclRes.remainingCount, 8, '要確認・片方空欄重複・候補あり・📌消込先なし・新規漏れの8列がすべて残ること');
    assert.strictEqual(exclRes.counts.alreadyReplied, 1);
    assert.strictEqual(exclRes.counts.excludedPhase, 1);
    assert.strictEqual(exclRes.counts.ledgerDuplicate, 0, '片方空欄の重複候補(#707)が一括除外されないこと');
    // 残った8列（C〜J: col 3〜10）の並びを確認: D->C, E->D, F->E, G->F, H->G, I->H, J->I, K->J
    assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー既消込患者1', '返書日不一致の2回目紹介返書が残ること');
    assert.strictEqual(inputSheet.getRange(7, 4).getValue(), 'ダミー返書不要患者', '返書不要レコードの返書が残ること');
    assert.strictEqual(inputSheet.getRange(7, 5).getValue(), 'ダミー2回完了患者', '複数完了候補の返書が残ること');
    assert.strictEqual(inputSheet.getRange(7, 6).getValue(), 'ダミー複数候補患者', '複数未返書候補の返書が残ること');
    assert.strictEqual(inputSheet.getRange(7, 7).getValue(), 'ダミー複数候補患者', '複数未返書候補の後方が残ること');
    assert.strictEqual(inputSheet.getRange(7, 8).getValue(), 'ダミー同読込患者', '新規漏れの前方が残ること');
    assert.strictEqual(inputSheet.getRange(7, 9).getValue(), 'ダミー同読込患者', '📌 消込先なし返書が残ること');
    assert.strictEqual(inputSheet.getRange(7, 10).getValue(), 'ダミー片方空欄患者', '片方空欄の重複候補が残ること');

    // 複数候補のまま一括実行: G(col 6: 返書)もH(col 7: 後方)も自動消込・新規POST・クリアされず止まり、新規漏れの前方(col 8)のみPOSTされること
    const batchBeforeManual = sandbox.executeBatchProcess({ ss: state.activeSpreadsheet });
    assert.strictEqual(batchBeforeManual.kintonePosted, 1, '複数候補の後方列は登録保留され、新規漏れ前方1件のみPOSTされること');
    assert.strictEqual(batchBeforeManual.kintonePutUpdated, 0, '複数候補の返書・後方は18行目指定前なのでPUTされないこと');

    // 新規漏れ前方(I)が台帳へ登録されたあと、再照合を実行すると同読込内返書(col 8へシフト済)が自動で5重ロック一致すること
    sandbox.reRunFiveLockMatchingForAllColumns(state.activeSpreadsheet);
    // 左詰め後: col 3=返書日不一致, col 4=返書不要, col 5=2回完了, col 6=複数候補返書, col 7=複数候補後方, col 8=同読込返書, col 9=片方空欄重複
    assert.strictEqual(inputSheet.getRange(4, 8).getValue(), '⏳ 未連携', '前方登録後の再照合で同読込内返書が未連携（消込可能）へ昇格すること');
    assert(String(inputSheet.getRange(18, 8).getValue()).startsWith('kintone#'), '同読込内返書の18行目へ前方kintoneIDがセットされること');

    // 人が複数候補返書(col 6)の18行目へ kintone#706 を手動指定してから一括実行すると PUT 完了すること
    inputSheet.getRange(18, 6).setValue('kintone#706 (2026-10-08受診分)');
    const batchAfterManual = sandbox.executeBatchProcess({ ss: state.activeSpreadsheet });
    assert.strictEqual(batchAfterManual.kintonePutUpdated, 2, '手動ID指定した複数候補返書(#706)と再照合一致した同読込返書の2件がPUT完了すること');

    recordPass(
      'PR#16⑤ 既消込済返書厳格3条件・2回目紹介保護・同読込前方区別・複数候補停止＆手動ID指定・月次一括除外＆片方空欄保護',
      '既消込済の厳格3条件（完了・返書日完全一致・単一候補）、2回目紹介／返書不要／複数候補の除外抑止、同読込内未登録前方のメモ区別＆登録後再照合一致、複数候補の18行目空欄停止＆手動ID指定実行、月次一括除外の片方空欄・要確認・キャンセル保護がすべて正常動作すること'
    );
  }

  // ⑥ 不変契約確認（入力4〜20行目・台帳A〜S列・appsscript.json無変更・メニュー不変＋3項目追加・PHI/秘密情報非露出）
  {
    const santeConfig = vm.runInContext('SANTE_CONFIG', sandbox);
    assert.strictEqual(santeConfig.INPUT_LAYOUT.STATUS_ROW, 4);
    assert.strictEqual(santeConfig.INPUT_LAYOUT.ROW_START, 5);
    assert.strictEqual(santeConfig.INPUT_LAYOUT.ROW_END, 20);
    assert.strictEqual(santeConfig.INPUT_ROW_LABELS.length, 16, '入力シート5〜20行目の16項目配置が変更されていないこと');
    assert.strictEqual(santeConfig.LEDGER_COLUMNS.HEADERS.length, 19, '年度別連携台帳のA〜S列(19列)配置が変更されていないこと');
    assert.strictEqual(santeConfig.LEDGER_COLUMNS.HEADERS[0], 'kintoneレコードID');
    assert.strictEqual(santeConfig.LEDGER_COLUMNS.HEADERS[18], '紹介先診療科');

    // appsscript.json に script.container.ui 等のスコープ追加がないこと
    const manifest = JSON.parse(fs.readFileSync(path.join(ROOT_DIR, 'appsscript.json'), 'utf8'));
    assert(Array.isArray(manifest.oauthScopes), 'appsscript.json の構造が維持されていること');
    assert(!manifest.oauthScopes.includes('https://www.googleapis.com/auth/script.container.ui'), 'appsscript.json に script.container.ui が追加されていないこと');

    // 全ソースに deleteColumns / deleteRows / HtmlService の大量貼付利用がないこと
    const codeSrc = fs.readFileSync(path.join(SRC_DIR, 'Code.js'), 'utf8');
    assert(!codeSrc.includes('deleteColumns(') && !codeSrc.includes('deleteRows('), 'src/Code.js に deleteColumns / deleteRows が含まれないこと');
    assert(!codeSrc.includes('showModalDialog(') && !codeSrc.includes('showSidebar('), 'src/Code.js に HtmlService モーダル/サイドバー呼び出しが含まれないこと');

    // onOpen メニューで既存表示名が維持され、PR #16 の3項目が追加されていること
    state.menuItems = [];
    state.subMenus = [];
    sandbox.onOpen();
    const topItems = state.menuItems
      .filter((m) => m.menu === '🏥 SANTE-BRIDGE 連携メニュー')
      .map((m) => `${m.label}=>${m.fnName}`);
    assert.deepStrictEqual(
      topItems,
      [
        '🚀 一括実行（第一報生成・kintone連携・台帳反映）=>executeBatchProcess',
        '🔍 全列の5重ロック再照合=>reRunFiveLockMatchingForAllColumns',
        '🧹 送信完了・処理済列のクリア整理=>clearCompletedColumns',
        '📥 大量JSONを読み込む（月次チェック・100件超対応）=>loadBulkJsonFromSheet',
        '🧹 重複・既消込済・対象外を一括除外（漏れ分のみ残す）=>excludeMonthlyNonMissingColumns',
        '🔓 選択列の重複ガードを解除（登録許可）=>unlockDuplicateGuardForSelectedColumns',
      ],
      '既存メニューの表示名・並びが不変のままPR #16の3項目が追加されていること'
    );

    recordPass(
      'PR#16⑥ 不変契約確認（入力4〜20行・台帳A〜S列・appsscript.json無変更・メニュー不変＋3項目・deleteColumns/HtmlService不使用）',
      '入力シート4〜20行目と台帳A〜S列(19列)の配置不変、appsscript.json無変更、既存メニュー不変＋3項目追加、deleteColumns/deleteRowsおよびHtmlServiceダイアログ不使用がすべて維持されていること'
    );
  }

  // ⑦ 修正1: JSONブロック外側の読めない文字列を無視せず原子停止＆貼付内容保持・PHI/本文非露出
  {
    state.activeSpreadsheet = new MockSpreadsheet();
    sandbox.setupAllSheets();
    const inputSheet = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
    const bulkSheet = state.activeSpreadsheet.getSheetByName('📥 大量JSON貼付');

    const invalidCases = [
      {
        label: '2ブロック間の読めない文字列',
        cells: [
          '[{"患者氏名":"ダミー外文字患者A","患者ID":"97001","受診日":"2026-10-01","連携フェーズ":"前方（紹介・受入）"}]\nこれは読めないブロックです',
          '[{"患者氏名":"ダミー外文字患者B","患者ID":"97002","受診日":"2026-10-02","連携フェーズ":"前方（紹介・受入）"}]',
        ],
        forbiddenTokens: ['ダミー外文字患者A', 'ダミー外文字患者B', '97001', '97002', 'これは読めないブロックです'],
        expectedBlockLabel: '2番目',
      },
      {
        label: '正しいJSONの後ろに括弧のない壊れた内容',
        cells: [
          '[{"visitDate":"2026-10-01","patientId":"97003","patientName":"ダミー外文字患者C"}]\n"visitDate":"2026-10-02","patientName":"ダミー外文字患者D"',
        ],
        forbiddenTokens: ['ダミー外文字患者C', 'ダミー外文字患者D', '97003', 'visitDate'],
        expectedBlockLabel: '2番目',
      },
      {
        label: '正しいJSONの後ろに ERROR truncated',
        cells: [
          '[{"visitDate":"2026-10-01","patientId":"97005","patientName":"ダミー外文字患者E"}]\nERROR truncated',
        ],
        forbiddenTokens: ['ダミー外文字患者E', '97005', 'ERROR truncated'],
        expectedBlockLabel: '2番目',
      },
    ];

    invalidCases.forEach((tc) => {
      bulkSheet.getRange(6, 1, 5, 1).clearContent();
      tc.cells.forEach((val, idx) => bulkSheet.getRange(6 + idx, 1).setValue(val));
      state.logs.length = 0;
      state.activeSpreadsheet.toasts.length = 0;

      let errMsg = '';
      try {
        sandbox.loadBulkJsonFromSheet(state.activeSpreadsheet);
        assert.fail(`${tc.label}: 例外停止するべき`);
      } catch (e) {
        errMsg = String(e.message || '');
      }

      assert(errMsg.includes(tc.expectedBlockLabel), `${tc.label}: ブロック番号(${tc.expectedBlockLabel})が通知されること: ${errMsg}`);
      const toastMsg = (state.activeSpreadsheet.toasts[state.activeSpreadsheet.toasts.length - 1] || {}).msg || '';
      const combined = `${errMsg}\n${toastMsg}\n${state.logs.join('\n')}`;
      tc.forbiddenTokens.forEach((tok) => {
        assert(!combined.includes(tok), `${tc.label}: エラー/トースト/ログにJSON中身や患者情報(${tok})が含まれないこと`);
      });
      assert.strictEqual(inputSheet.getRange(7, 3).getValue(), '', `${tc.label}: 入力シートへ何も展開されないこと`);
      assert.strictEqual(bulkSheet.getRange(6, 1).getValue(), tc.cells[0], `${tc.label}: 失敗時は📥 大量JSON貼付の貼付内容が保持されること`);
    });

    // 正常ケース回帰: 複数コードフェンス・[ID要確認]・\"エスケープ・単一オブジェクト・全ラッパー形式が引き続き読めること
    const validMixedText = [
      '```json',
      '[{"受診日":"2026-10-01","患者氏名":"ダミー回帰1","備考":"[ID要確認] \\"引用\\" メモ"}]',
      '```',
      '```',
      '{"records":[{"受診日":"2026-10-02","患者氏名":"ダミー回帰2"}]}',
      '```',
      '{"patients":[{"受診日":"2026-10-03","患者氏名":"ダミー回帰3"}]}',
      '{"data":[{"受診日":"2026-10-04","患者氏名":"ダミー回帰4"}]}',
      '{"items":[{"受診日":"2026-10-05","患者氏名":"ダミー回帰5"}]}',
      '{"referrals":[{"受診日":"2026-10-06","患者氏名":"ダミー回帰6"}]}',
      '{"受診日":"2026-10-07","患者氏名":"ダミー回帰7"}',
    ].join('\n');
    const validParsed = sandbox.parseGeminiJsonInput(validMixedText);
    assert.strictEqual(validParsed.length, 7, '複数フェンス・全ラッパー形式・単一オブジェクトの計7件が正常解析されること');
    assert(validParsed[0].備考.includes('[ID要確認]') && validParsed[0].備考.includes('"引用"'));

    recordPass(
      'PR#16⑦ 修正1（JSONブロック外側の不正テキスト厳格拒否・貼付内容保持・PHI非露出・正常形式回帰）',
      '2ブロック間の読めない文字列・括弧なし残骸・末尾ERROR truncatedで未展開停止＋ブロック番号通知＋貼付保持＋PHI/本文非露出となり、複数フェンス/[ID要確認]/\\"エスケープ/単一・各種ラッパー形式が引き続き読めること'
    );
  }

  // ⑧ 修正2: kintone POST/PUT 成功後の台帳追記・入力列反映失敗時の未確認表示＆再実行非再送＆PHI非露出
  {
    // (A) POST成功 → appendRecordsToLedger 途中失敗（1行追記後に例外）→ ⚠ 送信結果未確認・再実行で再POSTゼロ・PHI/本文非露出
    state.activeSpreadsheet = new MockSpreadsheet();
    sandbox.setupAllSheets();
    const inputSheetA = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
    const masterSheetA = state.activeSpreadsheet.getSheetByName('施設マスター');
    masterSheetA.getRange(2, 1, 1, 7).setValues([
      ['FAC-F01', '○○中央病院', 'ダミー住所', '03-0000-0001', '', '', ''],
    ]);
    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        { 受診日: '2026-10-10', 患者ID: '98001', 患者氏名: 'ダミー反映失敗患者1', 連携フェーズ: '前方（紹介・受入）', 受入形態: '外来', 連携先施設名: '○○中央病院' },
        { 受診日: '2026-10-10', 患者ID: '98002', 患者氏名: 'ダミー反映失敗患者2', 連携フェーズ: '前方（紹介・受入）', 受入形態: '外来', 連携先施設名: '○○中央病院' },
      ]),
      state.activeSpreadsheet
    );

    let postCountA = 0;
    const origAppendA = sandbox.appendRecordsToLedger;
    state.httpRequests.length = 0;
    state.logs.length = 0;
    state.kintoneCustomHandler = (url, options, parsedPayload) => {
      if (String(options.method || '').toLowerCase() === 'post') {
        postCountA++;
        const cnt = (parsedPayload.records || []).length;
        return {
          getResponseCode: () => 200,
          getContentText: () => JSON.stringify({ ids: Array.from({ length: cnt }, (_, i) => String(71001 + i)), revisions: Array.from({ length: cnt }, () => '1') }),
        };
      }
      return { getResponseCode: () => 200, getContentText: () => '{}' };
    };
    sandbox.appendRecordsToLedger = (rows, ssArg) => {
      // 1件目だけ台帳へ途中追記してから2件目で失敗する状況を再現（例外にダミーPHIを含めて非露出も検証）
      origAppendA(rows.slice(0, 1), ssArg);
      throw new Error('Ledger write failed for ダミー反映失敗患者2 / SECRET_BODY_XYZ');
    };
    try {
      let caughtA = null;
      try {
        sandbox.executeBatchProcess({ ss: state.activeSpreadsheet });
        assert.fail('台帳追記失敗時は例外送出されるべき');
      } catch (e) {
        caughtA = e;
      }
      assert.strictEqual(postCountA, 1, 'POSTは1回だけ送信されること');
      assert.strictEqual(caughtA.isUncertainResult, true);
      assert.strictEqual(caughtA.isPostSendReflectionError, true);
      assert.strictEqual(inputSheetA.getRange(4, 3).getValue(), '⚠ 送信結果未確認（kintone/台帳要確認）', 'C列が送信結果未確認になること');
      assert.strictEqual(inputSheetA.getRange(4, 4).getValue(), '⚠ 送信結果未確認（kintone/台帳要確認）', 'D列も送信結果未確認になること');
      const noteA = inputSheetA.getRange(4, 3).getNote();
      assert(noteA.includes('台帳または入力列への反映が完了しませんでした') && noteA.includes('kintone') && noteA.includes('年度別連携台帳'), 'メモに送信後反映失敗とkintone/台帳確認案内があること');
      assert(!noteA.includes('ダミー反映失敗患者'), 'メモにPHIが含まれないこと');

      // Slack・ログ・例外メッセージにPHI・レスポンス本文・スタックが含まれないこと
      const slackReqsA = state.httpRequests.filter((r) => r.url.includes('hooks.slack.com'));
      assert(slackReqsA.length >= 1, 'Slackエラー通知されること');
      const combinedOutA = `${caughtA.message}\n${state.logs.join('\n')}\n${JSON.stringify(slackReqsA[slackReqsA.length - 1])}`;
      assert(!combinedOutA.includes('ダミー反映失敗患者1') && !combinedOutA.includes('ダミー反映失敗患者2'), '例外/ログ/Slackに患者情報が含まれないこと');
      assert(!combinedOutA.includes('SECRET_BODY_XYZ') && !combinedOutA.includes('at Object.'), '例外/ログ/Slackに内部エラー本文やスタックトレースが含まれないこと');

      // 台帳追記を正常に戻して再実行しても、2列とも自動で再POSTされないこと
      sandbox.appendRecordsToLedger = origAppendA;
      const rerunA = sandbox.executeBatchProcess({ ss: state.activeSpreadsheet });
      assert.strictEqual(postCountA, 1, '再実行しても同じ内容が再びPOSTされないこと');
      assert.strictEqual(rerunA.kintonePosted, 0);
    } finally {
      sandbox.appendRecordsToLedger = origAppendA;
      state.kintoneCustomHandler = null;
    }

    // (B) POST成功 → 台帳追記成功 → 入力列への反映済記録が失敗した場合も再実行で再びPOSTされないこと
    state.activeSpreadsheet = new MockSpreadsheet();
    sandbox.setupAllSheets();
    const inputSheetB = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
    const masterSheetB = state.activeSpreadsheet.getSheetByName('施設マスター');
    masterSheetB.getRange(2, 1, 1, 7).setValues([
      ['FAC-F01', '○○中央病院', 'ダミー住所', '03-0000-0001', '', '', ''],
    ]);
    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        { 受診日: '2026-10-11', 患者ID: '98003', 患者氏名: 'ダミー入力記録失敗患者', 連携フェーズ: '前方（紹介・受入）', 受入形態: '外来', 連携先施設名: '○○中央病院' },
      ]),
      state.activeSpreadsheet
    );
    let postCountB = 0;
    let failSyncedWriteB = true;
    const origGetRangeB = inputSheetB.getRange.bind(inputSheetB);
    inputSheetB.getRange = (...args) => {
      const rng = origGetRangeB(...args);
      const origSetValue = rng.setValue.bind(rng);
      rng.setValue = (v) => {
        if (failSyncedWriteB && v === '✅ kintone反映済') {
          failSyncedWriteB = false;
          throw new Error('Input sheet setValue failed');
        }
        return origSetValue(v);
      };
      const origSetValues = rng.setValues.bind(rng);
      rng.setValues = (matrix) => {
        if (
          failSyncedWriteB &&
          Array.isArray(matrix) &&
          matrix.some((row) => Array.isArray(row) && row.includes('✅ kintone反映済'))
        ) {
          failSyncedWriteB = false;
          throw new Error('Input sheet setValues failed');
        }
        return origSetValues(matrix);
      };
      return rng;
    };
    state.kintoneCustomHandler = (url, options) => {
      if (String(options.method || '').toLowerCase() === 'post') {
        postCountB++;
        return { getResponseCode: () => 200, getContentText: () => JSON.stringify({ ids: ['72001'], revisions: ['1'] }) };
      }
      return { getResponseCode: () => 200, getContentText: () => '{}' };
    };
    try {
      let threwB = false;
      try {
        sandbox.executeBatchProcess({ ss: state.activeSpreadsheet });
      } catch (e) {
        threwB = Boolean(e && e.isPostSendReflectionError);
      }
      assert.strictEqual(threwB, true, '入力列記録失敗時に送信後反映エラーで停止すること');
      assert.strictEqual(postCountB, 1);
      assert.strictEqual(inputSheetB.getRange(4, 3).getValue(), '⚠ 送信結果未確認（kintone/台帳要確認）');
      const rerunB = sandbox.executeBatchProcess({ ss: state.activeSpreadsheet });
      assert.strictEqual(postCountB, 1, '入力列記録失敗後の再実行でも再びPOSTされないこと');
      assert.strictEqual(rerunB.kintonePosted, 0);
    } finally {
      state.kintoneCustomHandler = null;
    }

    // (C) PUT成功 → updateLedgerReplyRecords 失敗 / 入力列反映失敗の双方で再実行時に自動再PUTされないこと
    const runPutFailureScenario = (failMode) => {
      state.activeSpreadsheet = new MockSpreadsheet();
      sandbox.setupAllSheets();
      const inputSheetC = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
      const masterSheetC = state.activeSpreadsheet.getSheetByName('施設マスター');
      const ledgerSheetC = state.activeSpreadsheet.getSheetByName(sandbox.getLedgerSheetName());
      masterSheetC.getRange(2, 1, 1, 7).setValues([
        ['FAC-F01', '○○中央病院', 'ダミー住所', '03-0000-0001', '', '', ''],
      ]);
      ledgerSheetC.getRange(2, 1, 1, 19).setValues([
        ['73001', '2026-10-01 09:00:00', '2026-10-01', '98004', 'ダミーPUT失敗患者', '前方（紹介・受入）', '外来', 'FAC-F01', '○○中央病院', '内科', 'ダミー医師P', '内科', '大江健介', '未作成', '', '', '不要', '', '内科'],
      ]);
      sandbox.expandJsonAndMatchLedger(
        JSON.stringify([
          { 受診日: '2026-10-15', 患者ID: '98004', 患者氏名: 'ダミーPUT失敗患者', 連携フェーズ: '返書（経過・結果報告）', 連携先施設名: '○○中央病院', 連携先医師名: 'ダミー医師P' },
        ]),
        state.activeSpreadsheet
      );

      let putCountC = 0;
      const origUpdateC = sandbox.updateLedgerReplyRecords;
      let failOnceInputC = failMode === 'input';
      if (failMode === 'ledger') {
        sandbox.updateLedgerReplyRecords = () => {
          throw new Error('Ledger PUT reflection failed for ダミーPUT失敗患者');
        };
      } else {
        const origGetRangeC = inputSheetC.getRange.bind(inputSheetC);
        inputSheetC.getRange = (...args) => {
          const rng = origGetRangeC(...args);
          const origSetValue = rng.setValue.bind(rng);
          rng.setValue = (v) => {
            if (failOnceInputC && v === '✅ kintone反映済') {
              failOnceInputC = false;
              throw new Error('Input sheet PUT status failed');
            }
            return origSetValue(v);
          };
          const origSetValues = rng.setValues.bind(rng);
          rng.setValues = (matrix) => {
            if (
              failOnceInputC &&
              Array.isArray(matrix) &&
              matrix.some((row) => Array.isArray(row) && row.includes('✅ kintone反映済'))
            ) {
              failOnceInputC = false;
              throw new Error('Input sheet PUT status setValues failed');
            }
            return origSetValues(matrix);
          };
          return rng;
        };
      }

      state.kintoneCustomHandler = (url, options, parsedPayload) => {
        if (String(options.method || '').toLowerCase() === 'put') {
          putCountC++;
          return {
            getResponseCode: () => 200,
            getContentText: () => JSON.stringify({ records: (parsedPayload.records || []).map((r) => ({ id: String(r.id) })) }),
          };
        }
        return { getResponseCode: () => 200, getContentText: () => '{}' };
      };
      try {
        let threwC = false;
        try {
          sandbox.executeBatchProcess({ ss: state.activeSpreadsheet });
        } catch (e) {
          threwC = Boolean(e && e.isUncertainResult && e.isPostSendReflectionError);
        }
        assert.strictEqual(threwC, true, `PUT後${failMode}反映失敗で停止すること`);
        assert.strictEqual(putCountC, 1);
        assert.strictEqual(inputSheetC.getRange(4, 3).getValue(), '⚠ 送信結果未確認（kintone/台帳要確認）', `PUT後${failMode}反映失敗で送信結果未確認になること`);
        assert(inputSheetC.getRange(4, 3).getNote().includes('台帳または入力列への反映が完了しませんでした'));

        sandbox.updateLedgerReplyRecords = origUpdateC;
        const rerunC = sandbox.executeBatchProcess({ ss: state.activeSpreadsheet });
        assert.strictEqual(putCountC, 1, `PUT後${failMode}反映失敗の再実行で自動再PUTされないこと`);
        assert.strictEqual(rerunC.kintonePutUpdated, 0);
      } finally {
        sandbox.updateLedgerReplyRecords = origUpdateC;
        state.kintoneCustomHandler = null;
      }
    };
    runPutFailureScenario('ledger');
    runPutFailureScenario('input');

    recordPass(
      'PR#16⑧ 修正2（POST/PUT成功後の台帳・入力列反映失敗時の未確認表示＆非再送＆PHI非露出）',
      'kintoneへのPOST/PUT成功後に台帳追記(途中失敗含む)・台帳更新・入力列記録が失敗した場合、対象列が「⚠ 送信結果未確認（kintone/台帳要確認）」となり再実行でも再POST/再PUTされず、メモ・例外・ログ・SlackにPHI/本文/スタックが出力されないこと'
    );
  }

  // ⑨ 修正3: 月次一括除外で8行目の現在連携フェーズを検証（前方/後方/返書/未確定へ修正済なら再照合前でも保護、対象外3分類のみ除外）
  {
    state.activeSpreadsheet = new MockSpreadsheet();
    sandbox.setupAllSheets();
    const inputSheet = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
    const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
    masterSheet.getRange(2, 1, 1, 7).setValues([
      ['FAC-G01', '○○中央病院', 'ダミー住所', '03-0000-0001', '', '', ''],
    ]);

    sandbox.expandJsonAndMatchLedger(
      JSON.stringify([
        { 受診日: '2026-10-10', 患者ID: '99001', 患者氏名: 'ダミー前方修正患者', 連携フェーズ: '報告書・お手紙', 連携先施設名: '○○中央病院' },
        { 受診日: '2026-10-10', 患者ID: '99002', 患者氏名: 'ダミー後方修正患者', 連携フェーズ: '教示依頼（照会）', 連携先施設名: '○○中央病院' },
        { 受診日: '2026-10-10', 患者ID: '99003', 患者氏名: 'ダミー返書修正患者', 連携フェーズ: 'その他（介護連携・対診）', 連携先施設名: '○○中央病院' },
        { 受診日: '2026-10-10', 患者ID: '99004', 患者氏名: 'ダミー未確定修正患者', 連携フェーズ: '報告書・お手紙', 連携先施設名: '○○中央病院' },
        { 受診日: '2026-10-10', 患者ID: '99005', 患者氏名: 'ダミー対象外維持1', 連携フェーズ: '報告書・お手紙', 連携先施設名: '○○中央病院' },
        { 受診日: '2026-10-10', 患者ID: '99006', 患者氏名: 'ダミー対象外維持2', 連携フェーズ: '教示依頼（照会）', 連携先施設名: '○○中央病院' },
      ]),
      state.activeSpreadsheet
    );

    // 4行目が対象外(確認済/完了)のまま、再照合前に8行目だけ前方・後方・返書・未確定へ修正する
    inputSheet.getRange(8, 3).setValue('前方（紹介・受入）');
    inputSheet.getRange(4, 4).setValue('✅ 登録対象外（完了）');
    inputSheet.getRange(8, 4).setValue('後方（逆紹介・送出）');
    inputSheet.getRange(8, 5).setValue('返書（経過・結果報告）');
    inputSheet.getRange(8, 6).setValue('');
    // H列(col 8)は「✅ 登録対象外（完了）」のまま8行目も対象外3分類を維持
    inputSheet.getRange(4, 8).setValue('✅ 登録対象外（完了）');

    state.uiAlerts = [];
    state.uiAlertResponse = 'YES';
    const exclPhaseRes = sandbox.excludeMonthlyNonMissingColumns(state.activeSpreadsheet);
    assert.strictEqual(exclPhaseRes.excluded, true);
    assert.strictEqual(exclPhaseRes.excludedCount, 2, '現在も登録対象外3分類の2列(G, H)のみ除外されること');
    assert.strictEqual(exclPhaseRes.counts.excludedPhase, 2);
    assert.strictEqual(exclPhaseRes.remainingCount, 4, '前方/後方/返書/未確定へ修正済の4列がすべて残ること');
    const lastAlertText = String((state.uiAlerts[state.uiAlerts.length - 1] || {}).prompt || '');
    assert(
      lastAlertText.includes('除外対象合計: 2列') &&
        lastAlertText.includes('シートに残す列（漏れ・要確認等）: 4列') &&
        lastAlertText.includes('連携対象外（確認済・完了）: 2件'),
      `確認ダイアログ件数が実際の除外件数(2列)・残存件数(4列)と一致すること: ${lastAlertText}`
    );
    assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー前方修正患者');
    assert.strictEqual(inputSheet.getRange(7, 4).getValue(), 'ダミー後方修正患者');
    assert.strictEqual(inputSheet.getRange(7, 5).getValue(), 'ダミー返書修正患者');
    assert.strictEqual(inputSheet.getRange(7, 6).getValue(), 'ダミー未確定修正患者');
    assert.strictEqual(inputSheet.getRange(7, 7).getValue(), '', '対象外維持の2列は除外されて空になっていること');

    recordPass(
      'PR#16⑨ 修正3（月次一括除外における8行目現在フェーズ検証・前方/後方/返書/未確定修正列保護・対象外3分類除外）',
      '4行目が⏭/✅登録対象外でも8行目が前方・後方・返書・未確定へ修正されていれば再照合前の一括除外で保護され、現在も対象外3分類の列のみ確認画面件数一致で除外されること'
    );
  }

  // ⑩ 修正4: 270秒中断後の再開完走時に「✅ 登録対象外（完了）」列も自動クリア（再中断時は非クリア・要確認列保護・2ゾーン維持）
  {
    state.activeSpreadsheet = new MockSpreadsheet();
    sandbox.setupAllSheets();
    const inputSheet = state.activeSpreadsheet.getSheetByName('紹介・逆紹介入力');
    const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
    masterSheet.getRange(2, 1, 1, 7).setValues([
      ['FAC-H01', '○○中央病院', 'ダミー住所', '03-0000-0001', '', '', ''],
    ]);

    // 15件の前方（chunkSize=10で2チャンク）+ 1件の報告書・お手紙（登録対象外）+ 1件の連携フェーズ空（要確認）
    const mixRecords = Array.from({ length: 15 }, (_, i) => ({
      受診日: '2026-10-12',
      患者ID: `995${String(i).padStart(2, '0')}`,
      患者氏名: `ダミー再開クリア患者_${i}`,
      連携フェーズ: '前方（紹介・受入）',
      受入形態: '外来',
      連携先施設名: '○○中央病院',
    }));
    mixRecords.push({
      受診日: '2026-10-12',
      患者ID: '99590',
      患者氏名: 'ダミー再開対象外患者',
      連携フェーズ: '報告書・お手紙',
      連携先施設名: '○○中央病院',
    });
    mixRecords.push({
      受診日: '2026-10-12',
      患者ID: '99591',
      患者氏名: 'ダミー再開要確認患者',
      連携フェーズ: '',
      連携先施設名: '○○中央病院',
    });

    sandbox.expandJsonAndMatchLedger(JSON.stringify(mixRecords), state.activeSpreadsheet);

    let fakeNowMs = 5000000;
    let nextId = 80001;
    state.kintoneCustomHandler = (url, options, parsedPayload) => {
      const cnt = (parsedPayload.records || []).length;
      fakeNowMs += 280 * 1000; // 1チャンク(10件)送信後に270秒超過させて中断
      return {
        getResponseCode: () => 200,
        getContentText: () =>
          JSON.stringify({ ids: Array.from({ length: cnt }, () => String(nextId++)), revisions: Array.from({ length: cnt }, () => '1') }),
      };
    };
    try {
      // 1回目: 10件POST＋対象外列が「✅ 登録対象外（完了）」になったところで270秒中断 → 自動クリアされないこと
      const r1 = sandbox.executeBatchProcess({
        ss: state.activeSpreadsheet,
        chunkSize: 10,
        nowFn: () => fakeNowMs,
        timeBudgetMs: 270 * 1000,
      });
      assert.strictEqual(r1.interrupted, true);
      assert.strictEqual(r1.autoClearedCount, 0);
      assert.strictEqual(inputSheet.getRange(4, 18).getValue(), '✅ 登録対象外（完了）', '1回目中断時点では対象外完了列が残っていること');
      assert.strictEqual(inputSheet.getRange(4, 19).getValue(), '⚠ 連携フェーズ未確定のため保留');

      // 2回目（再開途中で再び270秒超過を模擬: chunkSize=3で3件POST後に280秒経過→残り2件前で再中断）: 再中断時も「✅ 登録対象外（完了）」がクリアされないこと
      fakeNowMs = 5500000;
      const r2 = sandbox.executeBatchProcess({
        ss: state.activeSpreadsheet,
        chunkSize: 3,
        nowFn: () => fakeNowMs,
        timeBudgetMs: 270 * 1000,
      });
      assert.strictEqual(r2.interrupted, true);
      assert.strictEqual(r2.kintonePosted, 3);
      assert.strictEqual(r2.autoClearedCount, 0);
      assert.strictEqual(inputSheet.getRange(4, 18).getValue(), '✅ 登録対象外（完了）', '再中断時も自動クリアされないこと');

      // 3回目（再開して最後まで完走）: 前方15件＋「✅ 登録対象外（完了）」1件の計16列が自動クリアされ、要確認列のみC列へ残ること
      fakeNowMs = 6000000;
      const r3 = sandbox.executeBatchProcess({
        ss: state.activeSpreadsheet,
        chunkSize: 10,
        nowFn: () => fakeNowMs,
        timeBudgetMs: 270 * 1000,
      });
      assert.strictEqual(r3.interrupted, false);
      assert.strictEqual(r3.kintonePosted, 2, '残り2件のみPOSTされること');
      assert.strictEqual(r3.autoClearedCount, 16, '前回完了分を含む前方15列＋登録対象外(完了)1列の計16列が自動クリアされること');
      assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー再開要確認患者', '要確認列がC列へ左詰めされて残ること');
      assert.strictEqual(inputSheet.getRange(4, 3).getValue(), '⚠ 連携フェーズ未確定のため保留');
      assert.strictEqual(inputSheet.getRange(7, 4).getValue(), '', '登録対象外(完了)列が残っていないこと');
      // PR#15 2ゾーンクリア維持確認: D列(標準範囲C〜L)は実チェックボックスfalse、M列以降(col 13)は完全白紙でFALSE文字残骸ゼロ
      assert.strictEqual(inputSheet.getRange(15, 4).hasCheckbox(), true, '標準範囲D列に実チェックボックスが維持されること');
      assert.strictEqual(inputSheet.getRange(15, 4).getValue(), false);
      assert.strictEqual(inputSheet.getRange(15, 13).getValue(), '', '拡張列M列は完全白紙でFALSE残骸がないこと');
      assert.strictEqual(inputSheet.getRange(15, 13).hasCheckbox(), false);
    } finally {
      state.kintoneCustomHandler = null;
    }

    recordPass(
      'PR#16⑩ 修正4（270秒中断後の再開完走時に✅ 登録対象外（完了）も自動クリア・再中断非クリア・要確認保護・2ゾーン維持）',
      '270秒中断後の再開が最後まで完了すると前回処理済の✅ kintone反映済と✅ 登録対象外（完了）がともに自動クリアされ、再中断時は非クリア、要確認列は保護され2ゾーンクリア仕様が維持されること'
    );
  }
}

// ============================================================================
// 4.5 「📖 使い方マニュアル」タブ新設・控え付再作成・実シート内容照合・非破壊検証
// ============================================================================
{
  const santeConfig = vm.runInContext('SANTE_CONFIG', sandbox);
  const manualSheetName = santeConfig.SHEETS.MANUAL;
  const manualBackupPrefix = `${manualSheetName}_旧_`;
  const manualMenuLabels = vm.runInContext('SANTE_MANUAL_MENU_LABELS', sandbox);

  // ① 未作成時の作成（専用メニュー・setupAllSheets・一番右配置・タブ非切替・確認画面なし・onOpen/onEdit非作成・書式/数式防止）
  {
    assert.strictEqual(manualSheetName, '📖 使い方マニュアル', 'SANTE_CONFIG.SHEETS.MANUAL が正しく定義されていること');
    const existingNames = [
      santeConfig.SHEETS.INPUT,
      santeConfig.SHEETS.BULK_JSON_INPUT,
      santeConfig.SHEETS.FACILITY_MASTER,
      santeConfig.SHEETS.PAST_MIGRATION,
      santeConfig.SHEETS.UNREPLIED_DASHBOARD,
    ];
    assert(!existingNames.includes(manualSheetName), 'マニュアルタブ名が既存シート名と重複しないこと');
    assert(!manualSheetName.endsWith(santeConfig.SHEETS.LEDGER_SUFFIX), 'マニュアルタブ名が年度別台帳名パターンと重複しないこと');
    assert(!`${manualBackupPrefix}20261031-0915`.endsWith(santeConfig.SHEETS.LEDGER_SUFFIX), '控えタブ名が年度別台帳名パターンと重複しないこと');

    // (a) onOpen / onEdit ではマニュアルタブを自動作成しないこと
    const ssNoAuto = new MockSpreadsheet();
    const dummyInput = ssNoAuto.insertSheet(santeConfig.SHEETS.INPUT);
    const dummyOther = ssNoAuto.insertSheet('ダミー別シート');
    state.activeSpreadsheet = ssNoAuto;
    sandbox.onOpen();
    sandbox.onEdit({ range: dummyOther.getRange(1, 1) });
    sandbox.onEdit({ range: dummyInput.getRange(5, 3) });
    assert.strictEqual(ssNoAuto.getSheetByName(manualSheetName), null, 'onOpen / onEdit 実行時にマニュアルタブが自動作成されないこと');

    // (b) 専用メニュー（イベント引数付き呼出）で未作成時に一番右に表示タブとして作成されアクティブ化されること
    const ssMenu = new MockSpreadsheet();
    const s1 = ssMenu.insertSheet(santeConfig.SHEETS.INPUT);
    ssMenu.insertSheet(santeConfig.SHEETS.FACILITY_MASTER);
    ssMenu.setActiveSheet(s1);
    state.activeSpreadsheet = ssMenu;
    state.uiAlerts = [];
    const menuRes = sandbox.openOrCreateManualSheetMenu({ authMode: 'FULL', dummyEvent: true });
    assert.strictEqual(menuRes.created, true, '専用メニューで未作成マニュアルが新規作成されること');
    assert.strictEqual(state.uiAlerts.length, 0, '専用メニュー（作成・表示）では確認ダイアログを出さないこと');
    const sheetsAfterMenu = ssMenu.getSheets();
    assert.strictEqual(sheetsAfterMenu[sheetsAfterMenu.length - 1].getName(), manualSheetName, 'マニュアルタブが一番右に作成されること');
    assert.strictEqual(ssMenu.getActiveSheet().getName(), manualSheetName, '専用メニュー実行後はマニュアルタブが表示（アクティブ化）されること');
    assert.strictEqual(menuRes.sheet.isSheetHidden(), false, 'マニュアルタブが表示タブであること');

    // 見た目・書式・数式ゼロの確認
    const manualSheet = menuRes.sheet;
    assert.strictEqual(manualSheet.getFrozenRows(), 2, '1〜2行目が固定表示されていること');
    assert(manualSheet.getColumnWidth(1) >= 280 && manualSheet.getColumnWidth(2) >= 600, 'A列が項目幅・B列が本文用に幅広いこと');
    const mLastRow = manualSheet.getLastRow();
    const mLastCol = manualSheet.getLastColumn();
    assert(mLastRow >= 50 && mLastCol === 2, `マニュアルに十分な説明行と2列構成があること (${mLastRow}行 x ${mLastCol}列)`);
    assert.strictEqual(manualSheet.getRange(1, 1).getFontWeight(), 'bold', 'タイトル見出しが太字であること');
    assert(Boolean(manualSheet.getRange(1, 1).getBackground()), 'タイトル見出しに背景色があること');
    assert.strictEqual(manualSheet.getRange(3, 1).getFontWeight(), 'bold', '章見出しが太字であること');
    assert(Boolean(manualSheet.getRange(3, 1).getBackground()), '章見出しに背景色があること');
    assert.strictEqual(manualSheet.getRange(4, 2).isWrap(), true, '本文が折り返し設定であること');
    assert.strictEqual(manualSheet.getRange(4, 2).getVerticalAlignment(), 'top', '本文が上揃えであること');
    const allManualVals = manualSheet.getRange(1, 1, mLastRow, mLastCol).getValues();
    for (let r = 0; r < allManualVals.length; r++) {
      for (let c = 0; c < allManualVals[r].length; c++) {
        const cellRange = manualSheet.getRange(r + 1, c + 1);
        const valStr = String(allManualVals[r][c] || '');
        assert.strictEqual(cellRange.getNumberFormat(), '@', `(${r + 1},${c + 1}) が文字列書式 @ であること`);
        assert.strictEqual(cellRange.getFormula(), '', `(${r + 1},${c + 1}) に数式がないこと`);
        assert(!/^[=+\-@]/.test(valStr.trim()), `(${r + 1},${c + 1}) が =, +, -, @ で始まらないこと: ${valStr.slice(0, 30)}`);
      }
    }

    // (c) setupAllSheets 実行時にマニュアルがないときだけ一番右へ作成し、確認画面を出さず、開いているタブを切り替えないこと
    const ssSetup = new MockSpreadsheet();
    const existingInput = ssSetup.insertSheet(santeConfig.SHEETS.INPUT);
    ssSetup.insertSheet(sandbox.getLedgerSheetName());
    ssSetup.insertSheet(santeConfig.SHEETS.FACILITY_MASTER);
    ssSetup.insertSheet(santeConfig.SHEETS.UNREPLIED_DASHBOARD);
    ssSetup.insertSheet(santeConfig.SHEETS.BULK_JSON_INPUT);
    ssSetup.setActiveSheet(existingInput);
    state.activeSpreadsheet = ssSetup;
    state.uiAlerts = [];
    sandbox.setupAllSheets();
    assert.strictEqual(state.uiAlerts.length, 0, 'setupAllSheets からマニュアル作成時に確認画面を出さないこと');
    const setupSheets = ssSetup.getSheets();
    assert.strictEqual(setupSheets[setupSheets.length - 1].getName(), manualSheetName, 'setupAllSheets でもマニュアルが一番右に作成されること');
    assert.strictEqual(ssSetup.getActiveSheet().getName(), santeConfig.SHEETS.INPUT, 'setupAllSheets でマニュアル作成しても開いているタブを切り替えないこと');
    const setupToast = (ssSetup.toasts[ssSetup.toasts.length - 1] || {}).msg || '';
    assert(setupToast.includes('使い方マニュアル'), `setupAllSheets 完了通知に「使い方マニュアル」が含まれること: ${setupToast}`);

    recordPass(
      'マニュアル① 未作成時の作成・一番右配置・タブ非切替・書式・数式ゼロ・onOpen/onEdit非作成',
      '専用メニューと setupAllSheets の双方で未作成時のみ一番右に表示タブとして作成され、setupAllSheets では確認画面なし・タブ非切替となり、onOpen/onEdit では自動作成されず、1〜2行固定・折り返し上揃え・@書式・数式ゼロであること'
    );
  }

  // ② 既存タブ保護（ダミー書き足し・メモ・書式・空同名タブの非上書き・既存表示通知）
  {
    const ss = new MockSpreadsheet();
    const inputSheet = ss.insertSheet(santeConfig.SHEETS.INPUT);
    const existingManual = ss.insertSheet(manualSheetName);
    existingManual.getRange(1, 1).setValue('ダミー独自タイトル').setBackground('#CCFFCC').setFontWeight('bold');
    existingManual.getRange(5, 3).setValue('祐介さんダミー追記メモ').setNote('ダミー重要セルメモ').setBackground('#FFE599');
    ss.setActiveSheet(inputSheet);
    state.activeSpreadsheet = ss;
    state.uiAlerts = [];

    // 専用メニュー: 内容・メモ・書式を変えずアクティブ化し「既存のマニュアルをそのまま表示しています」と通知
    ss.toasts.length = 0;
    const resMenu = sandbox.openOrCreateManualSheetMenu({ dummyEvent: true });
    assert.strictEqual(resMenu.created, false);
    assert.strictEqual(state.uiAlerts.length, 0);
    assert.strictEqual(ss.getActiveSheet().getName(), manualSheetName, '既存マニュアルタブが表示されること');
    assert.strictEqual(existingManual.getRange(1, 1).getValue(), 'ダミー独自タイトル');
    assert.strictEqual(existingManual.getRange(1, 1).getBackground(), '#CCFFCC');
    assert.strictEqual(existingManual.getRange(5, 3).getValue(), '祐介さんダミー追記メモ');
    assert.strictEqual(existingManual.getRange(5, 3).getNote(), 'ダミー重要セルメモ');
    assert.strictEqual(existingManual.getRange(5, 3).getBackground(), '#FFE599');
    const lastToast = (ss.toasts[ss.toasts.length - 1] || {}).msg || '';
    assert.strictEqual(lastToast, '既存のマニュアルをそのまま表示しています', '既存表示通知文言が仕様どおりであること');

    // setupAllSheets: 既存マニュアルの内容・メモ・書式を上書きせず、開いているタブも切り替えないこと
    ss.setActiveSheet(inputSheet);
    sandbox.setupAllSheets();
    assert.strictEqual(existingManual.getRange(1, 1).getValue(), 'ダミー独自タイトル');
    assert.strictEqual(existingManual.getRange(1, 1).getBackground(), '#CCFFCC');
    assert.strictEqual(existingManual.getRange(5, 3).getValue(), '祐介さんダミー追記メモ');
    assert.strictEqual(existingManual.getRange(5, 3).getNote(), 'ダミー重要セルメモ');
    assert.strictEqual(existingManual.getRange(5, 3).getBackground(), '#FFE599');

    // 空の同名タブがある場合も上書きしないこと
    const ssEmpty = new MockSpreadsheet();
    const emptyInput = ssEmpty.insertSheet(santeConfig.SHEETS.INPUT);
    const emptyManual = ssEmpty.insertSheet(manualSheetName);
    ssEmpty.setActiveSheet(emptyInput);
    state.activeSpreadsheet = ssEmpty;
    sandbox.openOrCreateManualSheetMenu();
    assert.strictEqual(emptyManual.getLastRow(), 0, '空の同名タブが専用メニューで上書きされないこと');
    sandbox.setupAllSheets();
    assert.strictEqual(emptyManual.getLastRow(), 0, '空の同名タブが setupAllSheets で上書きされないこと');

    recordPass(
      'マニュアル② 既存タブ保護（ダミー書き足し・メモ・書式・空同名タブの非上書き）',
      '既存のマニュアルタブ（空の同名タブを含む）が専用メニューでも setupAllSheets でも一切上書きされず、ダミー書き足し・メモ・書式が完全に残り、専用メニューでは既存表示通知が出ること'
    );
  }

  // ③ 最新版再作成（YES時の copyTo 控え作成・Asia/Tokyo 命名・同分重複 -2/-3・末尾旧内容除去・未存在時新規作成）
  {
    const ss = new MockSpreadsheet();
    ss.insertSheet(santeConfig.SHEETS.INPUT);
    const oldManual = ss.insertSheet(manualSheetName);
    oldManual.getRange(1, 1).setValue('旧マニュアル見出し').setBackground('#D9EAD3');
    oldManual.getRange(2, 2).setValue('旧マニュアルの大切なメモ').setNote('旧セルメモ');
    // 新マニュアルより後ろの行・右の列に古いデータとメモを置く
    oldManual.getRange(250, 5).setValue('古い末尾残骸データ').setNote('古い末尾メモ').setBackground('#F4CCCC');
    state.activeSpreadsheet = ss;
    state.uiAlerts = [];
    state.uiAlertResponse = 'YES';

    // 2026-10-31 00:15:00 UTC === 2026-10-31 09:15 Asia/Tokyo
    const fixedDate1 = new Date('2026-10-31T00:15:00Z');
    const r1 = sandbox.recreateManualSheetWithBackup(ss, fixedDate1);
    assert.strictEqual(r1.recreated, true);
    assert.strictEqual(r1.createdNew, false);
    assert.strictEqual(r1.backupSheetName, `${manualBackupPrefix}20261031-0915`);
    assert.strictEqual(state.uiAlerts.length, 1);
    assert.strictEqual(state.uiAlerts[0].buttonSet, 'YES_NO');
    assert(
      state.uiAlerts[0].prompt.includes('控え') && state.uiAlerts[0].prompt.includes('最新版'),
      '再作成確認文に控え保存と最新版書き換えの説明があること'
    );

    // 控えタブに元の内容・メモ・書式・末尾行が完全に残っていること
    const backup1 = ss.getSheetByName(`${manualBackupPrefix}20261031-0915`);
    assert(backup1, '1回目の控えタブが作成されていること');
    assert.strictEqual(backup1.getRange(1, 1).getValue(), '旧マニュアル見出し');
    assert.strictEqual(backup1.getRange(1, 1).getBackground(), '#D9EAD3');
    assert.strictEqual(backup1.getRange(2, 2).getValue(), '旧マニュアルの大切なメモ');
    assert.strictEqual(backup1.getRange(2, 2).getNote(), '旧セルメモ');
    assert.strictEqual(backup1.getRange(250, 5).getValue(), '古い末尾残骸データ');
    assert.strictEqual(backup1.getRange(250, 5).getNote(), '古い末尾メモ');

    // 元のタブが最新版になり、後ろの古い内容・メモ・背景色が残っていないこと
    assert(String(oldManual.getRange(1, 1).getValue()).includes(manualSheetName), '元タブが最新版タイトルに書き換わっていること');
    assert.strictEqual(oldManual.getRange(250, 5).getValue(), '', '新内容より後ろの古い値が残っていないこと');
    assert.strictEqual(oldManual.getRange(250, 5).getNote(), '', '新内容より後ろの古いメモが残っていないこと');
    assert.strictEqual(oldManual.getRange(250, 5).getBackground(), '', '新内容より後ろの古い背景色が残っていないこと');
    assert.strictEqual(oldManual.getLastColumn(), 2, '再作成後に余分な右列データが残っていないこと');

    // 同じ分（09:15）に2回目・3回目を再実行しても控え名が -2, -3 になり既存控えを上書きしないこと
    oldManual.getRange(1, 1).setValue('2回目直前の識別文');
    const r2 = sandbox.recreateManualSheetWithBackup(ss, new Date('2026-10-31T00:15:30Z'));
    assert.strictEqual(r2.recreated, true);
    assert.strictEqual(r2.backupSheetName, `${manualBackupPrefix}20261031-0915-2`);
    const backup2 = ss.getSheetByName(`${manualBackupPrefix}20261031-0915-2`);
    assert(backup2, '同分2回目の控えタブ(-2)が作成されること');
    assert.strictEqual(backup2.getRange(1, 1).getValue(), '2回目直前の識別文');
    assert.strictEqual(backup1.getRange(1, 1).getValue(), '旧マニュアル見出し', '1回目の控えタブが上書きされず残ること');

    const r3 = sandbox.recreateManualSheetWithBackup(ss, new Date('2026-10-31T00:15:55Z'));
    assert.strictEqual(r3.recreated, true);
    assert.strictEqual(r3.backupSheetName, `${manualBackupPrefix}20261031-0915-3`);
    assert(ss.getSheetByName(`${manualBackupPrefix}20261031-0915-3`), '同分3回目の控えタブ(-3)が作成されること');

    // マニュアルタブがない状態で再作成を YES で実行した場合は控えなしで新規作成されること
    const ssFresh = new MockSpreadsheet();
    ssFresh.insertSheet(santeConfig.SHEETS.INPUT);
    state.activeSpreadsheet = ssFresh;
    state.uiAlertResponse = 'YES';
    const rNew = sandbox.recreateManualSheetMenu({ dummyEvent: true });
    assert.strictEqual(rNew.recreated, true);
    assert.strictEqual(rNew.createdNew, true);
    assert.strictEqual(rNew.backupSheetName, '', '未存在時は控えタブを作らないこと');
    assert(ssFresh.getSheetByName(manualSheetName), '未存在時の再作成確認 YES で新規作成されること');
    assert.strictEqual(
      ssFresh.getSheets().filter((sh) => sh.getName().startsWith(manualBackupPrefix)).length,
      0,
      '未存在時に控えタブが増えないこと'
    );

    recordPass(
      'マニュアル③ 最新版再作成（YES時のcopyTo控え・Asia/Tokyo命名・同分-2/-3・旧末尾除去・未存在時新規作成）',
      '再作成で YES を選ぶと Asia/Tokyo の控えタブに旧内容/メモ/書式が残り、元タブが最新版へ書き換わり旧末尾データが残らず、同分再実行では -2/-3 が付与され既存控えを上書きせず、未存在時は控えなしで新規作成されること'
    );
  }

  // ④ 再作成キャンセル・非YES・UI不可・控え作成失敗時の完全保護
  {
    const ss = new MockSpreadsheet();
    ss.insertSheet(santeConfig.SHEETS.INPUT);
    const manual = ss.insertSheet(manualSheetName);
    manual.getRange(1, 1).setValue('保護対象マニュアル本文').setNote('保護メモ').setBackground('#D9EAD3');
    state.activeSpreadsheet = ss;

    const assertUntouched = (label) => {
      assert.strictEqual(manual.getRange(1, 1).getValue(), '保護対象マニュアル本文', `${label}: 元タブの値が変更されないこと`);
      assert.strictEqual(manual.getRange(1, 1).getNote(), '保護メモ', `${label}: 元タブのメモが変更されないこと`);
      assert.strictEqual(manual.getRange(1, 1).getBackground(), '#D9EAD3', `${label}: 元タブの背景色が変更されないこと`);
      assert.strictEqual(
        ss.getSheets().filter((sh) => sh.getName().startsWith(manualBackupPrefix)).length,
        0,
        `${label}: 控えタブが作成されないこと`
      );
    };

    // NO / CLOSE / OK / undefined のすべてで変更なし・控えなし
    ['NO', 'CLOSE', 'OK', undefined].forEach((resp) => {
      state.uiAlertResponse = resp;
      const res = sandbox.recreateManualSheetWithBackup(ss, new Date('2026-10-31T01:00:00Z'));
      assert.strictEqual(res.recreated, false, `返答 ${String(resp)} で再作成されないこと`);
      assert.strictEqual(res.reason, 'CANCELLED');
      assertUntouched(`返答=${String(resp)}`);
    });

    // UI が使えないとき（getUi が例外）は続行せず変更なし・控えなし
    state.throwOnGetUi = true;
    try {
      const resNoUi = sandbox.recreateManualSheetWithBackup(ss, new Date('2026-10-31T01:00:00Z'));
      assert.strictEqual(resNoUi.recreated, false);
      assert.strictEqual(resNoUi.reason, 'UI_UNAVAILABLE');
      assertUntouched('UI不可');
    } finally {
      state.throwOnGetUi = false;
    }

    // copyTo 失敗時に元タブが一切書き換えられないこと
    state.uiAlertResponse = 'YES';
    state.failCopyTo = true;
    try {
      const resCopyFail = sandbox.recreateManualSheetWithBackup(ss, new Date('2026-10-31T01:00:00Z'));
      assert.strictEqual(resCopyFail.recreated, false);
      assert.strictEqual(resCopyFail.reason, 'BACKUP_FAILED');
      assertUntouched('copyTo失敗');
    } finally {
      state.failCopyTo = false;
    }

    // setName 失敗時にも元タブが一切書き換えられないこと
    state.uiAlertResponse = 'YES';
    state.failSetName = true;
    try {
      const resRenameFail = sandbox.recreateManualSheetWithBackup(ss, new Date('2026-10-31T01:00:00Z'));
      assert.strictEqual(resRenameFail.recreated, false);
      assert.strictEqual(resRenameFail.reason, 'BACKUP_FAILED');
      assert.strictEqual(manual.getRange(1, 1).getValue(), '保護対象マニュアル本文', 'setName失敗時も元タブ値が書き換えられないこと');
      assert.strictEqual(manual.getRange(1, 1).getNote(), '保護メモ', 'setName失敗時も元タブメモが書き換えられないこと');
    } finally {
      state.failSetName = false;
    }

    recordPass(
      'マニュアル④ 再作成キャンセル・非YES・UI不可・控え作成失敗時の完全保護',
      'NO/CLOSE/OK/undefined・UI不可・copyTo失敗・setName失敗のいずれでも元のマニュアルタブが一切変更されず、キャンセルやUI不可では控えも作られないこと'
    );
  }

  // ⑤ 実シート書き込み内容と onOpen メニュー・COLUMN_SYNC_STATUS 全19項目・入力4〜20行・台帳A〜S列の厳密照合
  {
    const ss = new MockSpreadsheet();
    ss.insertSheet(santeConfig.SHEETS.INPUT);
    state.activeSpreadsheet = ss;
    const createdRes = sandbox.setupManualSheet(ss);
    const manualSheet = createdRes.sheet;
    const rows2D = manualSheet.getRange(1, 1, manualSheet.getLastRow(), 2).getValues();
    const fullText = rows2D.map((r) => `${r[0]}\t${r[1]}`).join('\n');

    // (a) onOpen の実際の表示名を取得し、SANTE_MANUAL_MENU_LABELS と完全一致すること
    state.menuItems = [];
    state.subMenus = [];
    state.menuEntries = [];
    sandbox.onOpen();

    const onOpenMenuTitles = new Set([
      ...state.menuItems.map((m) => m.menu),
      ...state.subMenus.map((s) => s.parentMenu),
      ...state.subMenus.map((s) => s.subMenu),
    ]);
    const onOpenItemLabels = state.menuItems.map((m) => m.label);
    const onOpenAllDisplayNames = new Set([...onOpenMenuTitles, ...onOpenItemLabels]);
    const manualLabelValues = Object.values(manualMenuLabels);

    manualLabelValues.forEach((lbl) => {
      assert(onOpenAllDisplayNames.has(lbl), `SANTE_MANUAL_MENU_LABELS の「${lbl}」が onOpen に存在すること`);
    });
    onOpenAllDisplayNames.forEach((lbl) => {
      assert(manualLabelValues.includes(lbl), `onOpen の「${lbl}」が SANTE_MANUAL_MENU_LABELS に漏れなく含まれること`);
    });

    // (b) onOpen の全メニュー項目（26項目）＋3メニュータイトルすべてが実際のマニュアルシートに書き込まれていること
    onOpenAllDisplayNames.forEach((lbl) => {
      assert(fullText.includes(lbl), `実シート内容に onOpen 表示名「${lbl}」が含まれること`);
    });

    // (c) メンテナンス一覧セクション（実シートの行から抽出）と onOpen のメンテ16項目＋移行4項目が完全一致すること
    const maintSectionIdx = rows2D.findIndex((r) => String(r[0]).startsWith('13. メンテナンスメニューの一覧'));
    const faqSectionIdx = rows2D.findIndex((r) => String(r[0]).startsWith('14. よくある質問'));
    assert(maintSectionIdx >= 0 && faqSectionIdx > maintSectionIdx, '第13章・第14章が実シートに存在すること');
    const writtenMaintAndMigColA = rows2D
      .slice(maintSectionIdx + 1, faqSectionIdx)
      .map((r) => String(r[0]).trim())
      .filter((a) => !a.endsWith('の項目') && !a.endsWith('の項目（管理作業用）'));
    const expectedMaintAndMigLabels = [
      ...state.menuItems.filter((m) => m.menu === '⚙️ 初期設定・メンテナンス').map((m) => m.label),
      ...state.menuItems.filter((m) => m.menu === '🛠️ 返書管理・過去データ移行').map((m) => m.label),
    ];
    assert.deepStrictEqual(
      writtenMaintAndMigColA,
      expectedMaintAndMigLabels,
      '実シート第13章のA列メニュー一覧が onOpen のメンテ16項目＋移行4項目と完全一致すること'
    );

    // (d) 実シート全セルから絵文字始まりの「...」引用を全件抽出し、コード定数／onOpen表示名と照合（短縮・誤記メニュー名ゼロ）
    const allowedEmojiQuotedTokens = new Set([
      ...onOpenAllDisplayNames,
      ...Object.values(santeConfig.SHEETS),
      ...Object.values(santeConfig.COLUMN_SYNC_STATUS),
      ...santeConfig.INPUT_ROW_LABELS,
      '🔄 連携ステータス',
      '📌 消込先なし',
      '⚠ 要確認項目あり',
      '⚠ 同一読込内（〜列）に対応する未登録の前方紹介があります',
    ]);
    const emojiStartPattern = /「([^\n」]+)」/g;
    const startsWithUiSymbol = /^(?:[\u{1F300}-\u{1FAFF}\u{2600}-\u{27BF}]|[1-4]\uFE0F?\u20E3|↕|⏰|⏳|✅|⏭|⚠|🔓|📌|⛔)/u;
    const foundQuotedMenus = new Set();
    rows2D.forEach((row, rIdx) => {
      row.forEach((cellVal, cIdx) => {
        const text = String(cellVal || '');
        let m;
        while ((m = emojiStartPattern.exec(text)) !== null) {
          const token = m[1];
          if (!startsWithUiSymbol.test(token)) continue;
          assert(
            allowedEmojiQuotedTokens.has(token),
            `実シート (${rIdx + 1},${cIdx + 1}) の引用「${token}」が onOpen 表示名またはコード定数と一致すること`
          );
          if (onOpenAllDisplayNames.has(token)) {
            foundQuotedMenus.add(token);
          }
        }
      });
    });
    // トップレベル6項目すべてが本文中で「...」形式で正確に引用されていること
    state.menuItems
      .filter((m) => m.menu === '🏥 SANTE-BRIDGE 連携メニュー')
      .forEach((m) => {
        assert(foundQuotedMenus.has(m.label), `トップレベルメニュー「${m.label}」が本文中に完全表記で引用されていること`);
      });

    // (e) 第5章ステータス一覧セクション（実シートから抽出）が SANTE_CONFIG.COLUMN_SYNC_STATUS 全19項目と完全一致すること
    const statusSectionIdx = rows2D.findIndex((r) => String(r[0]).startsWith('5. 4行目のステータス一覧'));
    const dailySectionIdx = rows2D.findIndex((r) => String(r[0]).startsWith('6. 毎日の操作'));
    assert(statusSectionIdx >= 0 && dailySectionIdx > statusSectionIdx, '第5章・第6章が実シートに存在すること');
    const statusSubheadIdx = rows2D.findIndex(
      (r, idx) => idx > statusSectionIdx && idx < dailySectionIdx && String(r[0]) === '4行目のステータス表示'
    );
    assert(statusSubheadIdx > statusSectionIdx, '第5章のステータス表見出しが存在すること');
    const writtenStatusRows = rows2D.slice(statusSubheadIdx + 1, dailySectionIdx);
    const writtenStatusValues = writtenStatusRows.map((r) => String(r[0]).trim());
    const configStatusValues = Object.values(santeConfig.COLUMN_SYNC_STATUS);
    assert.strictEqual(writtenStatusValues.length, 19, '実シートのステータス一覧が19項目すべて載っていること');
    assert.deepStrictEqual(
      writtenStatusValues,
      configStatusValues,
      '実シートのステータス一覧が src/Config.js の SANTE_CONFIG.COLUMN_SYNC_STATUS 全19項目と完全一致すること'
    );
    writtenStatusRows.forEach((r) => {
      assert(
        String(r[1]).includes('【意味】') && String(r[1]).includes('【次にすること】'),
        `ステータス「${r[0]}」に意味と次にすることが書かれていること`
      );
    });
    // _PREFIX 6項目すべてに先頭一致表示の注記があること
    Object.keys(santeConfig.COLUMN_SYNC_STATUS)
      .filter((k) => k.endsWith('_PREFIX'))
      .forEach((k) => {
        const val = santeConfig.COLUMN_SYNC_STATUS[k];
        const row = writtenStatusRows.find((r) => r[0] === val);
        assert(row && String(row[1]).includes('先頭一致表示'), `_PREFIX 項目「${val}」に後ろに詳細が続く説明があること`);
      });

    // (f) 第3章（入力シート4〜20行目）がコード定数（STATUS_ROW + SANTE_INPUT_ROW_LABELS 16項目）と完全一致すること
    const inputSectionIdx = rows2D.findIndex((r) => String(r[0]).startsWith('3. 入力シート'));
    const ledgerSectionIdx = rows2D.findIndex((r) => String(r[0]).startsWith('4. 年度別連携台帳'));
    assert(inputSectionIdx >= 0 && ledgerSectionIdx > inputSectionIdx);
    const writtenInputRows = rows2D.slice(inputSectionIdx + 2, ledgerSectionIdx).map((r) => String(r[0]).trim());
    const expectedInputRows = [
      `${santeConfig.INPUT_LAYOUT.STATUS_ROW}行目: 🔄 連携ステータス`,
      ...santeConfig.INPUT_ROW_LABELS.map((lbl, i) => `${santeConfig.INPUT_LAYOUT.ROW_START + i}行目: ${lbl}`),
    ];
    assert.deepStrictEqual(
      writtenInputRows,
      expectedInputRows,
      '実シート第3章の4〜20行目一覧が SANTE_INPUT_ROWS / SANTE_INPUT_ROW_LABELS と完全一致すること'
    );

    // (g) 第4章（年度別連携台帳A〜S列）が SANTE_CONFIG.LEDGER_COLUMNS.HEADERS 19列と完全一致すること
    const writtenLedgerCols = rows2D.slice(ledgerSectionIdx + 2, statusSectionIdx).map((r) => String(r[0]).trim());
    const expectedLedgerCols = Array.from(santeConfig.LEDGER_COLUMNS.HEADERS, (h, i) =>
      `${sandbox.columnNumberToLetter(i + 1)}列: ${h}`
    );
    assert.deepStrictEqual(
      writtenLedgerCols,
      expectedLedgerCols,
      '実シート第4章のA〜S列(19列)一覧が SANTE_CONFIG.LEDGER_COLUMNS.HEADERS と完全一致すること'
    );

    // (h) 重要業務ルール（a65a73f・同時貼付3手順と途中クリア禁止・送信結果未確認・ダッシュボード手書きメモ・PHI・控え復元）の記載確認
    [
      'a65a73f',
      'ファイル → 変更履歴',
      '1回目の',
      '2回目の',
      '絶対に押さないでください',
      '手書きメモ',
      '共有範囲を広げない',
      'Google AI Studio',
      'テスト目的でも実行しないでください',
    ].forEach((kw) => {
      assert(fullText.includes(kw), `実シート内容に必須説明キーワード「${kw}」が含まれること`);
    });

    recordPass(
      'マニュアル⑤ 実シート書き込み内容と onOpen・COLUMN_SYNC_STATUS全19項目・入力4〜20行・台帳A〜S列の厳密照合',
      '実際に書き込まれたマニュアルシートの全セルからメニュー名・ステータス19項目(_PREFIX説明含む)・入力4〜20行・台帳A〜S列・重要業務ルールを照合し、漏れや表記ゆれがゼロであること'
    );
  }

  // ⑥ 過去移行除外（A1:D5「来院日」不在・意図的汚染時でも除外・既存月次タブ維持）＆ヘルスチェック不変確認
  {
    const ss = new MockSpreadsheet();
    ss.insertSheet(santeConfig.SHEETS.INPUT);
    ss.insertSheet(santeConfig.SHEETS.FACILITY_MASTER);
    const createdManual = sandbox.setupManualSheet(ss).sheet;

    // A1:D5 に「来院日」が（部分一致含め）一切存在しないこと
    const topA1D5 = createdManual.getRange(1, 1, 5, 4).getValues();
    topA1D5.forEach((row, rIdx) => {
      row.forEach((val, cIdx) => {
        assert(
          !String(val || '').includes('来院日'),
          `マニュアルの A1:D5 (${rIdx + 1},${cIdx + 1}) に「来院日」が含まれないこと`
        );
      });
    });

    // isExcludedFromPastMigration 判定
    assert.strictEqual(sandbox.isExcludedFromPastMigration(manualSheetName), true, 'マニュアルタブが過去移行から除外されること');
    assert.strictEqual(sandbox.isExcludedFromPastMigration(`${manualBackupPrefix}20261031-0915`), true, '控えタブが過去移行から除外されること');
    assert.strictEqual(sandbox.isExcludedFromPastMigration(`${manualBackupPrefix}20261031-0915-2`), true, '連番控えタブが過去移行から除外されること');
    assert.strictEqual(sandbox.isExcludedFromPastMigration('2026年10月'), false, '既存月次タブは除外されないこと');

    // 仮にマニュアルタブ・控えタブの A1:D5 に「来院日」とダミーデータを入れても buildPastDataMigrationSheet に読み取られず、既存月次タブは読み取られること
    const ssMig = new MockSpreadsheet();
    ssMig.insertSheet(santeConfig.SHEETS.INPUT);
    const masterMig = ssMig.insertSheet(santeConfig.SHEETS.FACILITY_MASTER);
    masterMig.getRange(1, 1, 2, 7).setValues([
      santeConfig.FACILITY_MASTER_COLUMNS.HEADERS,
      ['FAC-M01', '○○中央病院', 'ダミー住所', '03-0000-0001', '', '', ''],
    ]);
    const poisonedManual = ssMig.insertSheet(manualSheetName);
    poisonedManual.getRange(1, 1, 2, 14).setValues([
      ['来院日', '患者ID', '患者氏名', '紹介元病院名', '紹介元診療科', '紹介元医師名', '形態', '当院診療科', '担当医師', '返書日', '済/未', '', '問い合わせ', '備考'],
      ['2026-10-01', '88001', 'ダミー誤読込禁止患者A', '○○中央病院', '内科', 'ダミー医師', '外来', '内科', '大江健介', '', '', '', '', ''],
    ]);
    const poisonedBackup = ssMig.insertSheet(`${manualBackupPrefix}20261031-0915`);
    poisonedBackup.getRange(1, 1, 2, 14).setValues([
      ['来院日', '患者ID', '患者氏名', '紹介元病院名', '紹介元診療科', '紹介元医師名', '形態', '当院診療科', '担当医師', '返書日', '済/未', '', '問い合わせ', '備考'],
      ['2026-10-02', '88002', 'ダミー誤読込禁止患者B', '○○中央病院', '内科', 'ダミー医師', '外来', '内科', '大江健介', '', '', '', '', ''],
    ]);
    const monthlySheet = ssMig.insertSheet('2026年10月');
    monthlySheet.getRange(1, 1, 2, 14).setValues([
      ['来院日', '患者ID', '患者氏名', '紹介元病院名', '紹介元診療科', '紹介元医師名', '形態', '当院診療科', '担当医師', '返書日', '済/未', '', '問い合わせ', '備考'],
      ['2026-10-05', '88003', 'ダミー正常月次患者C', '○○中央病院', '内科', 'ダミー医師', '外来', '内科', '大江健介', '', '', '', '', ''],
    ]);
    state.activeSpreadsheet = ssMig;
    state.uiAlertResponse = 'OK';
    const migRes = sandbox.buildPastDataMigrationSheet(ssMig);
    assert.deepStrictEqual(Array.from(migRes.processedSheets), ['2026年10月'], 'マニュアル・控えタブは「来院日」があっても除外され、月次タブのみ読み取られること');
    assert.strictEqual(migRes.totalCount, 1, '月次タブの1件のみ抽出されること');
    const outMigSheet = ssMig.getSheetByName(santeConfig.SHEETS.PAST_MIGRATION);
    assert.strictEqual(outMigSheet.getRange(2, 3).getValue(), 'ダミー正常月次患者C');

    // ヘルスチェック: マニュアルなし / マニュアルあり / マニュアル＋控えあり のすべてで ✅ 正常（全項目クリア）のまま不変であること
    const savedProps = { ...state.props };
    const savedTriggers = (state.triggers || []).slice();
    try {
      state.props = {
        KINTONE_DOMAIN: 'dummy-clinic.cybozu.com',
        KINTONE_APP_ID: '195',
        KINTONE_MASTER_APP_ID: '175',
        KINTONE_API_TOKEN: 'dummy-token-195',
        KINTONE_API_TOKEN_MASTER: 'dummy-token-175',
        REPORT_TEMPLATE_DOC_ID: 'dummy-tpl-001',
        REPORT_OUTPUT_FOLDER_ID: 'dummy-folder-001',
        SLACK_WEBHOOK_URL: 'https://hooks.slack.com/services/T000/B000/DUMMY',
        LW_CLIENT_ID: 'dummy-lw-id',
        LW_CLIENT_SECRET: 'dummy-lw-sec',
        LW_SERVICE_ACCOUNT: 'dummy@example.com',
        LW_PRIVATE_KEY: 'dummy-key',
        LW_BOT_ID: '12345',
        LW_REMINDER_TARGET_ID: 'dummy-channel',
      };
      state.triggers = [
        { getHandlerFunction: () => 'runScheduledFacilityMasterSync' },
        { getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
        { getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
      ];

      // (1) マニュアルタブなし
      const ssHealthNoManual = new MockSpreadsheet();
      state.activeSpreadsheet = ssHealthNoManual;
      sandbox.setupAllSheets();
      // setupAllSheets で作られたマニュアルを除外した状態の別スプレッドシートで「なし」を検証
      ssHealthNoManual.sheets.delete(manualSheetName);
      const hcWithoutManual = sandbox.runSystemHealthCheck(ssHealthNoManual);
      assert.strictEqual(hcWithoutManual.ok, true);
      assert(hcWithoutManual.reportText.includes('✅ 正常（全項目クリア）'));

      // (2) マニュアルタブあり
      sandbox.setupManualSheet(ssHealthNoManual);
      const hcWithManual = sandbox.runSystemHealthCheck(ssHealthNoManual);
      assert.strictEqual(hcWithManual.ok, true);
      assert(hcWithManual.reportText.includes('✅ 正常（全項目クリア）'));
      assert.strictEqual(hcWithManual.reportText, hcWithoutManual.reportText, 'マニュアルタブ有無でヘルスチェック結果が変わらないこと');

      // (3) マニュアルタブ＋控えタブあり
      state.uiAlertResponse = 'YES';
      sandbox.recreateManualSheetWithBackup(ssHealthNoManual, new Date('2026-10-31T02:00:00Z'));
      const hcWithBackup = sandbox.runSystemHealthCheck(ssHealthNoManual);
      assert.strictEqual(hcWithBackup.ok, true);
      assert(hcWithBackup.reportText.includes('✅ 正常（全項目クリア）'));
      assert.strictEqual(hcWithBackup.reportText, hcWithoutManual.reportText, '控えタブが増えてもヘルスチェック結果が変わらないこと');
    } finally {
      state.props = savedProps;
      state.triggers = savedTriggers;
    }

    recordPass(
      'マニュアル⑥ 過去移行除外（A1:D5「来院日」不在・汚染時除外・既存月次タブ維持）＆ヘルスチェック不変確認',
      'マニュアルの A1:D5 に「来院日」がなく、仮にマニュアルや控えの A1:D5 に「来院日」を入れても過去移行から除外され既存月次タブのみ読み取られ、マニュアル・控えの有無によらずヘルスチェックが ✅ 正常（全項目クリア）のままであること'
    );
  }

  // ⑦ 副作用ゼロ（他既存シート不変・外部通信ゼロ・プロパティ/トリガー不変）＆全メニュー位置厳密一致＆appsscript.json無変更
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    sandbox.setupAllSheets();
    ss.sheets.delete(manualSheetName);

    const inputSheet = ss.getSheetByName(santeConfig.SHEETS.INPUT);
    const bulkSheet = ss.getSheetByName(santeConfig.SHEETS.BULK_JSON_INPUT);
    const masterSheet = ss.getSheetByName(santeConfig.SHEETS.FACILITY_MASTER);
    const ledgerSheet = ss.getSheetByName(sandbox.getLedgerSheetName());
    const dashSheet = ss.getSheetByName(santeConfig.SHEETS.UNREPLIED_DASHBOARD);

    // 各既存シートにダミーデータを置いてスナップショットを取る
    inputSheet.getRange(7, 3).setValue('ダミー入力保護患者').setNote('入力保護メモ');
    bulkSheet.getRange(6, 1).setValue('[{"ダミー":"貼付保持確認"}]');
    masterSheet.getRange(2, 1, 1, 2).setValues([['FAC-P01', 'ダミー保護病院']]);
    ledgerSheet.getRange(2, 1, 1, 5).setValues([['5001', '2026-10-01 09:00:00', '2026-10-01', '89001', 'ダミー台帳保護患者']]);
    dashSheet.getRange(25, 1).setValue('ダミー手書きメモ保護');

    const snapshotSheet = (sh) => {
      const entries = [];
      for (const [k, cell] of sh.cells.entries()) {
        entries.push([k, cell.value, cell.note]);
      }
      return JSON.stringify(entries.sort());
    };
    const beforeSnapshots = {
      input: snapshotSheet(inputSheet),
      bulk: snapshotSheet(bulkSheet),
      master: snapshotSheet(masterSheet),
      ledger: snapshotSheet(ledgerSheet),
      dash: snapshotSheet(dashSheet),
    };
    const beforeProps = JSON.stringify(state.props);
    const beforeTriggers = JSON.stringify((state.triggers || []).map((t) => t.getHandlerFunction()));
    state.httpRequests.length = 0;

    // マニュアル作成（専用メニュー）＋既存表示＋最新版再作成（YES）を実行
    sandbox.openOrCreateManualSheetMenu({ dummyEvent: true });
    sandbox.openOrCreateManualSheetMenu({ dummyEvent: true });
    state.uiAlertResponse = 'YES';
    sandbox.recreateManualSheetWithBackup(ss, new Date('2026-10-31T03:00:00Z'));

    assert.strictEqual(state.httpRequests.length, 0, 'マニュアル作成・表示・再作成で外部HTTP通信が0件であること');
    assert.strictEqual(JSON.stringify(state.props), beforeProps, 'スクリプトプロパティが一切変更されないこと');
    assert.strictEqual(
      JSON.stringify((state.triggers || []).map((t) => t.getHandlerFunction())),
      beforeTriggers,
      'トリガーが一切変更されないこと'
    );
    assert.strictEqual(snapshotSheet(inputSheet), beforeSnapshots.input, '紹介・逆紹介入力シートが変わらないこと');
    assert.strictEqual(snapshotSheet(bulkSheet), beforeSnapshots.bulk, '📥 大量JSON貼付シートが変わらないこと');
    assert.strictEqual(snapshotSheet(masterSheet), beforeSnapshots.master, '施設マスターシートが変わらないこと');
    assert.strictEqual(snapshotSheet(ledgerSheet), beforeSnapshots.ledger, '年度別連携台帳シートが変わらないこと');
    assert.strictEqual(snapshotSheet(dashSheet), beforeSnapshots.dash, '📋 未返書・FAX未送信一覧シートが変わらないこと');

    // onOpen の全メニュー構成・順序・区切り線位置・関数名（既存100%不変＋メンテ最後の区切り線と過去データ移行サブメニューの間の2項目のみ追加）
    state.menuItems = [];
    state.subMenus = [];
    state.menuEntries = [];
    sandbox.onOpen();

    assert.deepStrictEqual(
      state.menuEntries.filter((e) => e.menu === '🏥 SANTE-BRIDGE 連携メニュー'),
      [
        { menu: '🏥 SANTE-BRIDGE 連携メニュー', kind: 'item', label: '🚀 一括実行（第一報生成・kintone連携・台帳反映）', fnName: 'executeBatchProcess' },
        { menu: '🏥 SANTE-BRIDGE 連携メニュー', kind: 'item', label: '🔍 全列の5重ロック再照合', fnName: 'reRunFiveLockMatchingForAllColumns' },
        { menu: '🏥 SANTE-BRIDGE 連携メニュー', kind: 'item', label: '🧹 送信完了・処理済列のクリア整理', fnName: 'clearCompletedColumns' },
        { menu: '🏥 SANTE-BRIDGE 連携メニュー', kind: 'separator' },
        { menu: '🏥 SANTE-BRIDGE 連携メニュー', kind: 'item', label: '📥 大量JSONを読み込む（月次チェック・100件超対応）', fnName: 'loadBulkJsonFromSheet' },
        { menu: '🏥 SANTE-BRIDGE 連携メニュー', kind: 'item', label: '🧹 重複・既消込済・対象外を一括除外（漏れ分のみ残す）', fnName: 'excludeMonthlyNonMissingColumns' },
        { menu: '🏥 SANTE-BRIDGE 連携メニュー', kind: 'item', label: '🔓 選択列の重複ガードを解除（登録許可）', fnName: 'unlockDuplicateGuardForSelectedColumns' },
        { menu: '🏥 SANTE-BRIDGE 連携メニュー', kind: 'separator' },
        { menu: '🏥 SANTE-BRIDGE 連携メニュー', kind: 'submenu', subMenu: '⚙️ 初期設定・メンテナンス' },
      ],
      'トップレベルメニューの表示名・並び・区切り線・呼び出し関数が完全に不変であること'
    );

    assert.deepStrictEqual(
      state.menuEntries.filter((e) => e.menu === '⚙️ 初期設定・メンテナンス'),
      [
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'item', label: '📝 第一報ドキュメントのみ先行生成', fnName: 'executeFirstReportGenerationOnly' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'item', label: '📌 消込先なしの返書列を処理済クリア', fnName: 'clearUnmatchedNoForwardReplyColumns' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'item', label: '🩺 システム稼働ヘルスチェック', fnName: 'runSystemHealthCheck' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'separator' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'item', label: '📋 3タブ初期構築・フォーマット整備', fnName: 'setupAllSheets' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'item', label: '📋 未返書・FAX未送信一覧シートを作成・更新', fnName: 'setupUnrepliedDashboardSheet' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'item', label: '↕️ 連携台帳を受診日昇順に並び替え', fnName: 'sortCurrentLedgerSheetManual' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'item', label: '🔄 施設マスターをkintoneから今すぐ同期', fnName: 'syncFacilityMasterFromKintoneManual' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'item', label: '⏰ 施設マスター自動同期トリガー設定（毎週月曜 3:00）', fnName: 'setupFacilityMasterSyncTrigger' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'item', label: '⏰ 未返書リマインド定期トリガー設定（毎週月・木 9:00）', fnName: 'setupReminderScheduleTrigger' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'item', label: '📢 未返書リストを今すぐ通知（LINE WORKS / Slack）', fnName: 'sendUnrepliedRemindersManual' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'separator' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'item', label: '🔄 入力シートの全リセット（未処理列も消去）', fnName: 'resetInputSheetAllColumns' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'item', label: '📄 第一報Googleドキュメント標準テンプレート生成', fnName: 'handleCreateDefaultTemplateMenu' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'item', label: '🔑 スクリプトプロパティ初期化', fnName: 'initScriptPropertiesTemplate' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'item', label: '🔔 Slack疎通テスト通知', fnName: 'testSlackWebhookConnection' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'separator' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'item', label: '📖 使い方マニュアルを作成・表示', fnName: 'openOrCreateManualSheetMenu' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'item', label: '📖 使い方マニュアルを最新版で再作成', fnName: 'recreateManualSheetMenu' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'submenu', subMenu: '🔄 台帳→kintone同期' },
        { menu: '⚙️ 初期設定・メンテナンス', kind: 'submenu', subMenu: '🛠️ 返書管理・過去データ移行' },
      ],
      '⚙️ 初期設定・メンテナンス の既存14項目・区切り線が1バイトも変わらず、最後の区切り線と過去データ移行サブメニューの間に新2項目のみ追加されていること'
    );

    assert.deepStrictEqual(
      state.menuEntries.filter((e) => e.menu === '🛠️ 返書管理・過去データ移行'),
      [
        { menu: '🛠️ 返書管理・過去データ移行', kind: 'item', label: '1️⃣ 全月タブ合体＆返書ステータス自動判定シート作成', fnName: 'buildPastDataMigrationSheet' },
        { menu: '🛠️ 返書管理・過去データ移行', kind: 'item', label: '2️⃣ 移行用CSVダウンロード（BOM付UTF-8）', fnName: 'downloadMigrationCsv' },
        { menu: '🛠️ 返書管理・過去データ移行', kind: 'item', label: '3️⃣ kintoneアプリBへ一括POST＋年度別台帳反映', fnName: 'sendPastDataToKintoneAppB' },
        { menu: '🛠️ 返書管理・過去データ移行', kind: 'item', label: '4️⃣ 移行用シートのリセット（登録済み確認後）', fnName: 'resetPastDataMigrationSheet' },
      ],
      '🛠️ 返書管理・過去データ移行 の4項目が完全に不変であること'
    );

    // appsscript.json が完全に元の内容のままであること
    const manifest = JSON.parse(fs.readFileSync(path.join(ROOT_DIR, 'appsscript.json'), 'utf8'));
    assert.deepStrictEqual(manifest, {
      timeZone: 'Asia/Tokyo',
      dependencies: {},
      exceptionLogging: 'STACKDRIVER',
      runtimeVersion: 'V8',
      oauthScopes: [
        'https://www.googleapis.com/auth/spreadsheets',
        'https://www.googleapis.com/auth/documents',
        'https://www.googleapis.com/auth/drive',
        'https://www.googleapis.com/auth/script.external_request',
        'https://www.googleapis.com/auth/script.scriptapp',
      ],
    });

    recordPass(
      'マニュアル⑦ 副作用ゼロ（他シート・通信・プロパティ・トリガー不変）＆全メニュー位置厳密一致＆appsscript.json無変更',
      'マニュアル作成・表示・再作成で他既存シート・外部通信・スクリプトプロパティ・トリガーが変わらず、onOpen の全メニュー構成は既存不変＋新2項目のみで、appsscript.json も無変更であること'
    );
  }
}

// ============================================================================
// 4.6 「📌 消込先なし」誤クリア防止・控えコピー後始末・マニュアル文章改訂テスト
// ============================================================================
{
  const santeConfig = vm.runInContext('SANTE_CONFIG', sandbox);
  const S = santeConfig.COLUMN_SYNC_STATUS;
  const manualSheetName = santeConfig.SHEETS.MANUAL;
  const manualBackupPrefix = `${manualSheetName}_旧_`;

  // テスト用ヘルパー: 入力シートの指定列へダミー列データを書き込む
  const writeDummyInputCol = (sheet, colNum, opts) => {
    const o = opts || {};
    const vals = [
      [o.status !== undefined ? o.status : S.REPLY_NO_FORWARD],          // 4行目
      [o.visitDate !== undefined ? o.visitDate : '2026-10-15'],          // 5行目
      [o.patientId !== undefined ? o.patientId : `0099${String(colNum).padStart(3, '0')}`], // 6行目
      [o.patientName !== undefined ? o.patientName : `ダミー患者_${colNum}`], // 7行目
      [o.phase !== undefined ? o.phase : santeConfig.PHASES.REPLY],      // 8行目
      [o.visitType !== undefined ? o.visitType : '外来'],                // 9行目
      [o.facilityName !== undefined ? o.facilityName : '○○中央病院'],   // 10行目
      [o.facilityDept !== undefined ? o.facilityDept : '内科'],          // 11行目
      [o.facilityDoctor !== undefined ? o.facilityDoctor : 'ダミー医師A'], // 12行目
      [o.ourDept !== undefined ? o.ourDept : '内科'],                    // 13行目
      [o.ourDoctor !== undefined ? o.ourDoctor : '大江健介'],            // 14行目
      [Boolean(o.needFirstReport)],                                      // 15行目
      [o.reportDocUrl || ''],                                            // 16行目
      [Boolean(o.faxSent)],                                              // 17行目
      [o.targetRecordInfo || ''],                                        // 18行目
      [o.remarks || ''],                                                 // 19行目
      [o.referralDept || ''],                                            // 20行目
    ];
    sheet.getRange(4, colNum, 17, 1).setValues(vals);
    if (o.row4Note) sheet.getRange(4, colNum).setNote(o.row4Note);
    if (o.row18Note) sheet.getRange(18, colNum).setNote(o.row18Note);
    if (o.bg) sheet.getRange(4, colNum).setBackground(o.bg);
  };

  const buildStandardInputSheet = () => {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    sandbox.setupAllSheets();
    const inputSheet = ss.getSheetByName(santeConfig.SHEETS.INPUT);
    return { ss, inputSheet };
  };

  // ① 選択なし・A1選択・別シート表示時の全体対象＆別シート選択列非影響
  {
    ['NO_SELECTION', 'SELECT_A1', 'OTHER_SHEET_COL_C'].forEach((mode) => {
      const { ss, inputSheet } = buildStandardInputSheet();
      const masterSheet = ss.getSheetByName(santeConfig.SHEETS.FACILITY_MASTER);
      // C(3): 📌, D(4): ⏳ 未連携, E(5): 📌
      writeDummyInputCol(inputSheet, 3, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー全体消去C' });
      writeDummyInputCol(inputSheet, 4, { status: S.PENDING, patientName: 'ダミー残存D', phase: santeConfig.PHASES.FORWARD });
      writeDummyInputCol(inputSheet, 5, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー全体消去E' });

      if (mode === 'NO_SELECTION') {
        ss.setActiveSheet(inputSheet);
        inputSheet._activeRange = null;
        inputSheet._activeRangeList = null;
        ss._activeRange = null;
        ss._activeRangeList = null;
      } else if (mode === 'SELECT_A1') {
        ss.setActiveSheet(inputSheet);
        inputSheet.setActiveRange(inputSheet.getRange('A1'));
      } else if (mode === 'OTHER_SHEET_COL_C') {
        // 別シートで C列(col 3) を選択していても入力シートのC列のみに限定されないこと
        masterSheet.setActiveRange(masterSheet.getRange('C5'));
      }

      state.uiAlerts = [];
      state.uiAlertResponse = 'YES';
      const res = sandbox.clearUnmatchedNoForwardReplyColumns(ss);
      assert.strictEqual(res.cleared, true, `${mode}: YESでクリアされること`);
      assert.strictEqual(res.clearedCount, 2, `${mode}: 入力シート全体の📌列2件がクリアされること`);
      assert.strictEqual(res.remainingCount, 1, `${mode}: 未連携1件が残ること`);
      assert.strictEqual(state.uiAlerts.length, 1, `${mode}: 確認画面が1回表示されること`);
      assert(state.uiAlerts[0].prompt.includes('入力シート全体の列'), `${mode}: 対象範囲が入力シート全体と明記されること`);
      assert(state.uiAlerts[0].prompt.includes(`C列: ${S.REPLY_NO_FORWARD}`), `${mode}: C列が表示されること`);
      assert(state.uiAlerts[0].prompt.includes(`E列: ${S.REPLY_NO_FORWARD}`), `${mode}: E列が表示されること`);
      assert(!state.uiAlerts[0].prompt.includes('D列:'), `${mode}: 非対象D列は表示されないこと`);
      // 左詰め確認: 残った D列（ダミー残存D）が C列へ移動
      assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー残存D', `${mode}: 残り列がC列へ左詰めされること`);
      assert.strictEqual(inputSheet.getRange(7, 4).getValue(), '', `${mode}: D列が空になること`);
      assert.strictEqual(inputSheet.getRange(7, 5).getValue(), '', `${mode}: E列が空になること`);
    });

    recordPass(
      '誤クリア防止① 選択なし・A1選択・別シート表示時の全体対象＆別シート選択列非影響',
      '選択なし・A1選択・別シート表示（C列選択中）のいずれでも入力シート全体の📌消込先なし列だけが確認表示・消去され、別シートの選択列位置が入力シートへ影響しないこと'
    );
  }

  // ② 1セル・複数列・離れた複数範囲・AA列以降記号・対象なし非フォールバック・選択例外中止
  {
    // (a) 1セル選択（E10）→ E列のみ消去、C列(📌)とD列(未連携)は残る
    {
      const { ss, inputSheet } = buildStandardInputSheet();
      writeDummyInputCol(inputSheet, 3, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー範囲外ピンC' });
      writeDummyInputCol(inputSheet, 4, { status: S.PENDING, patientName: 'ダミー未連携D' });
      writeDummyInputCol(inputSheet, 5, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー選択対象E' });
      inputSheet.setActiveRange(inputSheet.getRange('E10'));

      state.uiAlerts = [];
      state.uiAlertResponse = 'YES';
      const res = sandbox.clearUnmatchedNoForwardReplyColumns(ss);
      assert.strictEqual(res.cleared, true);
      assert.strictEqual(res.clearedCount, 1);
      assert.strictEqual(res.remainingCount, 2);
      assert(state.uiAlerts[0].prompt.includes('選択した範囲内の列'));
      assert(state.uiAlerts[0].prompt.includes(`E列: ${S.REPLY_NO_FORWARD}`));
      assert(!state.uiAlerts[0].prompt.includes('C列:'));
      assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー範囲外ピンC', '選択外の📌列が残ること');
      assert.strictEqual(inputSheet.getRange(7, 4).getValue(), 'ダミー未連携D', '未連携列が残ること');
      assert.strictEqual(inputSheet.getRange(7, 5).getValue(), '', '選択したE列のみ消去されること');
    }

    // (b) 複数列（B5:E8、B列は無視）→ C(📌)・E(📌)のみ消去、D(未連携)とF(📌範囲外)は残る
    {
      const { ss, inputSheet } = buildStandardInputSheet();
      writeDummyInputCol(inputSheet, 3, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー選択C' });
      writeDummyInputCol(inputSheet, 4, { status: S.PENDING, patientName: 'ダミー選択内非対象D' });
      writeDummyInputCol(inputSheet, 5, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー選択E' });
      writeDummyInputCol(inputSheet, 6, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー範囲外F' });
      inputSheet.setActiveRange(inputSheet.getRange('B5:E8'));

      state.uiAlerts = [];
      state.uiAlertResponse = 'YES';
      const res = sandbox.clearUnmatchedNoForwardReplyColumns(ss);
      assert.strictEqual(res.cleared, true);
      assert.strictEqual(res.clearedCount, 2);
      assert.strictEqual(res.remainingCount, 2);
      assert(state.uiAlerts[0].prompt.includes('選択した範囲内の列'));
      assert(state.uiAlerts[0].prompt.includes(`C列: ${S.REPLY_NO_FORWARD}`));
      assert(state.uiAlerts[0].prompt.includes(`E列: ${S.REPLY_NO_FORWARD}`));
      assert(!state.uiAlerts[0].prompt.includes('D列:') && !state.uiAlerts[0].prompt.includes('F列:'));
      assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー選択内非対象D');
      assert.strictEqual(inputSheet.getRange(7, 4).getValue(), 'ダミー範囲外F');
    }

    // (c) 離れた複数範囲（getActiveRangeList: D6 と AA5）＋ AA列(col 27)の列記号表示
    {
      const { ss, inputSheet } = buildStandardInputSheet();
      inputSheet.insertColumnsAfter(inputSheet.getMaxColumns(), 10);
      writeDummyInputCol(inputSheet, 3, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー範囲外C' });
      writeDummyInputCol(inputSheet, 4, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー離散選択D' });
      writeDummyInputCol(inputSheet, 5, { status: S.PENDING, patientName: 'ダミー未連携E' });
      writeDummyInputCol(inputSheet, 27, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー離散選択AA' });
      writeDummyInputCol(inputSheet, 28, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー範囲外AB' });
      inputSheet.setActiveRangeList([inputSheet.getRange('D6'), inputSheet.getRange('AA5')]);

      state.uiAlerts = [];
      state.uiAlertResponse = 'YES';
      const res = sandbox.clearUnmatchedNoForwardReplyColumns(ss);
      assert.strictEqual(res.cleared, true);
      assert.strictEqual(res.clearedCount, 2);
      assert.strictEqual(res.remainingCount, 3);
      assert(state.uiAlerts[0].prompt.includes(`D列: ${S.REPLY_NO_FORWARD}`), 'D列記号が表示されること');
      assert(state.uiAlerts[0].prompt.includes(`AA列: ${S.REPLY_NO_FORWARD}`), 'AA列記号が正しく表示されること');
      assert(!state.uiAlerts[0].prompt.includes('C列:') && !state.uiAlerts[0].prompt.includes('AB列:'));
      assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー範囲外C');
      assert.strictEqual(inputSheet.getRange(7, 4).getValue(), 'ダミー未連携E');
      assert.strictEqual(inputSheet.getRange(7, 5).getValue(), 'ダミー範囲外AB');
      assert.strictEqual(inputSheet.getRange(7, 27).getValue(), '', 'AA列が消去されていること');
    }

    // (d) 選択範囲に対象列が0件の場合、全体消去に切り替えず通知して終了すること
    {
      const { ss, inputSheet } = buildStandardInputSheet();
      writeDummyInputCol(inputSheet, 3, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー保護ピンC' });
      writeDummyInputCol(inputSheet, 4, { status: S.PENDING, patientName: 'ダミー選択未連携D' });
      inputSheet.setActiveRange(inputSheet.getRange('D4'));

      state.uiAlerts = [];
      state.uiAlertResponse = 'YES';
      const res = sandbox.clearUnmatchedNoForwardReplyColumns(ss);
      assert.strictEqual(res.cleared, false, '対象なし選択では消去されないこと');
      assert.strictEqual(res.clearedCount, 0);
      assert.strictEqual(state.uiAlerts.length, 0, '全体消去の確認画面へ切り替わらないこと');
      assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー保護ピンC', '範囲外📌列が保護されること');
      assert(
        ss.toasts.some((t) => t.msg.includes('選択した範囲に、消込先なしの返書列はありません。')),
        '指定メッセージで通知されること'
      );
    }

    // (e) 選択状態の読み取りで例外が起きた場合も全体消去に切り替えず中止すること
    {
      const { ss, inputSheet } = buildStandardInputSheet();
      writeDummyInputCol(inputSheet, 3, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー例外保護C' });
      ss.setActiveSheet(inputSheet);
      inputSheet.getActiveRangeList = () => {
        throw new Error('Simulated getActiveRangeList failure');
      };

      state.uiAlerts = [];
      state.uiAlertResponse = 'YES';
      const res = sandbox.clearUnmatchedNoForwardReplyColumns(ss);
      assert.strictEqual(res.cleared, false, '選択読取例外時は中止されること');
      assert.strictEqual(res.clearedCount, 0);
      assert.strictEqual(state.uiAlerts.length, 0, '全体消去へ切り替わらないこと');
      assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー例外保護C', 'シートが一切変わらないこと');
    }

    recordPass(
      '誤クリア防止② 1セル・複数列・離れた複数範囲・AA列以降記号・対象なし非フォールバック・選択例外中止',
      '1セル/複数列(A・B列無視)/離れた複数範囲で選択範囲内の📌列だけが消去され、AA列記号が正しく表示され、対象なし選択や選択読取例外では全体消去に切り替わらず無変更終了すること'
    );
  }

  // ③ 確認画面(YES_NO・全列記号/ステータス・25列省略なし・非標準表示・PHI非露出)＆中止/UI不可/例外時の完全保護
  {
    // (a) PHI非露出・非標準ステータスの固定化表示・固定注意文の確認
    {
      const { ss, inputSheet } = buildStandardInputSheet();
      const dummyName = 'ダミー秘匿患者Ｘ';
      const dummyId = '0077799';
      const dummyNote18 = '⚠ 同一読込内（F列）に対応する未登録の前方紹介があります（ダミーメモ秘密）';
      const nonStdExtra = '手書き秘匿追記メモ';
      writeDummyInputCol(inputSheet, 3, {
        status: S.REPLY_NO_FORWARD,
        patientName: dummyName,
        patientId: dummyId,
        targetRecordInfo: 'kintone#99999',
        row18Note: dummyNote18,
        row4Note: 'ダミー4行目秘密メモ',
      });
      writeDummyInputCol(inputSheet, 4, {
        status: `📌 消込先なし ${nonStdExtra}`,
        patientName: 'ダミー秘匿患者Ｙ',
        patientId: '0077788',
      });

      state.uiAlerts = [];
      state.logs.length = 0;
      ss.toasts.length = 0;
      state.uiAlertResponse = 'YES';
      const res = sandbox.clearUnmatchedNoForwardReplyColumns(ss);
      assert.strictEqual(res.cleared, true);
      assert.strictEqual(res.clearedCount, 2, '標準以外の📌消込先なし列も消去対象から外れないこと');
      assert.strictEqual(state.uiAlerts.length, 1);
      assert.strictEqual(state.uiAlerts[0].buttonSet, 'YES_NO');
      const alertPrompt = state.uiAlerts[0].prompt;
      assert(alertPrompt.includes('2列'), '対象件数が表示されること');
      assert(alertPrompt.includes(`C列: ${S.REPLY_NO_FORWARD}`), '標準ステータスがそのまま表示されること');
      assert(alertPrompt.includes('D列: 📌 消込先なし（標準以外の表示）'), '非標準ステータスは固定表示へ置換されること');
      assert(alertPrompt.includes('18行目のメモを確認し、前方紹介と同時に読み込んだ返書を含まないことを確かめてください'), '固定の注意文が含まれること');
      assert(alertPrompt.includes('kintone への登録・更新および年度別連携台帳への追記は一切行いません'), '既存注意書きが残ること');
      const allSurfaces = [alertPrompt, ...state.logs, ...ss.toasts.map((t) => t.msg)].join('\n');
      [dummyName, 'ダミー秘匿患者Ｙ', dummyId, '0077788', 'kintone#99999', dummyNote18, 'ダミー4行目秘密メモ', nonStdExtra].forEach(
        (secret) => {
          assert(!allSurfaces.includes(secret), `確認画面・ログ・通知に「${secret}」が出ないこと`);
        }
      );
    }

    // (b) 25列の多数列でも省略されず全列記号（C列〜AA列）が表示されること
    {
      const { ss, inputSheet } = buildStandardInputSheet();
      inputSheet.insertColumnsAfter(inputSheet.getMaxColumns(), 10);
      for (let col = 3; col <= 27; col++) {
        writeDummyInputCol(inputSheet, col, {
          status: col === 27 ? '📌 消込先なし（手書き秘匿）' : S.REPLY_NO_FORWARD,
          patientName: `ダミー多数患者_${col}`,
        });
      }
      state.uiAlerts = [];
      state.uiAlertResponse = 'NO';
      const res = sandbox.clearUnmatchedNoForwardReplyColumns(ss);
      assert.strictEqual(res.cleared, false);
      const p = state.uiAlerts[0].prompt;
      assert(p.includes('25列'));
      for (let col = 3; col <= 27; col++) {
        const letter = `${sandbox.columnNumberToLetter(col)}列`;
        assert(p.includes(letter), `多数列確認画面に ${letter} が省略されず含まれること`);
      }
      assert(p.includes('📌 消込先なし（標準以外の表示）'));
      assert(!p.includes('手書き秘匿'));
      assert(!p.includes('ダミー多数患者_'));
    }

    // (c) NO / CLOSE / OK / undefined・UI不可・getUi例外・ui.alert例外で値・メモ・書式が一切変わらないこと
    {
      const { ss, inputSheet } = buildStandardInputSheet();
      writeDummyInputCol(inputSheet, 3, {
        status: S.REPLY_NO_FORWARD,
        patientName: 'ダミー中止保護C',
        row4Note: '保護メモ4',
        row18Note: '保護メモ18',
        bg: '#FFF2CC',
      });
      inputSheet.getRange(7, 3).setFontWeight('bold').setNumberFormat('@');

      const assertAllIntact = (label) => {
        assert.strictEqual(inputSheet.getRange(4, 3).getValue(), S.REPLY_NO_FORWARD, `${label}: 4行目値保持`);
        assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー中止保護C', `${label}: 7行目値保持`);
        assert.strictEqual(inputSheet.getRange(4, 3).getNote(), '保護メモ4', `${label}: 4行目メモ保持`);
        assert.strictEqual(inputSheet.getRange(18, 3).getNote(), '保護メモ18', `${label}: 18行目メモ保持`);
        assert.strictEqual(inputSheet.getRange(4, 3).getBackground(), '#FFF2CC', `${label}: 背景色保持`);
        assert.strictEqual(inputSheet.getRange(7, 3).getFontWeight(), 'bold', `${label}: 太字保持`);
        assert.strictEqual(inputSheet.getRange(7, 3).getNumberFormat(), '@', `${label}: 表示形式保持`);
      };

      ['NO', 'CLOSE', 'OK', undefined].forEach((resp) => {
        state.uiAlertResponse = resp;
        const r = sandbox.clearUnmatchedNoForwardReplyColumns(ss);
        assert.strictEqual(r.cleared, false);
        assert.strictEqual(r.clearedCount, 0);
        assertAllIntact(`返答=${String(resp)}`);
      });

      state.uiUnavailable = true;
      try {
        const r = sandbox.clearUnmatchedNoForwardReplyColumns(ss);
        assert.strictEqual(r.cleared, false);
        assert.strictEqual(r.clearedCount, 0);
        assertAllIntact('UI=null');
      } finally {
        state.uiUnavailable = false;
      }

      state.throwOnGetUi = true;
      try {
        const r = sandbox.clearUnmatchedNoForwardReplyColumns(ss);
        assert.strictEqual(r.cleared, false);
        assert.strictEqual(r.clearedCount, 0);
        assertAllIntact('getUi例外');
      } finally {
        state.throwOnGetUi = false;
      }

      state.throwOnUiAlert = true;
      try {
        const r = sandbox.clearUnmatchedNoForwardReplyColumns(ss);
        assert.strictEqual(r.cleared, false);
        assert.strictEqual(r.clearedCount, 0);
        assertAllIntact('ui.alert例外');
      } finally {
        state.throwOnUiAlert = false;
      }
    }

    recordPass(
      '誤クリア防止③ 確認画面(YES_NO・全列記号/ステータス・25列省略なし・非標準表示・PHI非露出)＆中止/UI不可/例外時の完全保護',
      'YES_NO確認画面に全対象列記号と安全ステータスが省略なしで表示されPHIや非標準追記が露出せず、NO/CLOSE/OK/undefined・UI不可・getUi例外・alert例外でシート値・メモ・書式が一切変わらないこと'
    );
  }

  // ④ 確認中の変更検知（ステータス変更・同ステータス別データ・Date時刻比較・メモ変更・新規列追加・全列変更中止・再読取失敗中止）
  {
    // (a) 一部列変更・同ステータス別データ・メモ変更・Date同時刻一致・新規列(非対象＆📌)追加
    {
      const { ss, inputSheet } = buildStandardInputSheet();
      const dt1 = new Date('2026-10-15T00:00:00.000Z');
      // C(3): そのまま（ただし Date を同時刻の別 Date インスタンスに差替 → 消去される）
      writeDummyInputCol(inputSheet, 3, { status: S.REPLY_NO_FORWARD, visitDate: dt1, patientName: 'ダミー未変更C' });
      // D(4): 確認中にステータスを ⏳ 未連携 へ変更 → 残る
      writeDummyInputCol(inputSheet, 4, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー状態変更D' });
      // E(5): 確認中にステータスは 📌 のまま別データ（患者名変更）へ入替 → 残る
      writeDummyInputCol(inputSheet, 5, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー入替前E' });
      // F(6): 確認中に18行目メモだけ変更 → 残る
      writeDummyInputCol(inputSheet, 6, { status: S.REPLY_NO_FORWARD, patientName: 'ダミーメモ変更F', row18Note: '確認前メモ' });
      // G(7): 確認中に Date 時刻を1日ずらす → 残る
      writeDummyInputCol(inputSheet, 7, { status: S.REPLY_NO_FORWARD, visitDate: new Date('2026-10-16T00:00:00.000Z'), patientName: 'ダミー日付変更G' });

      state.uiAlertResponse = 'YES';
      ss.toasts.length = 0;
      state.onUiAlert = () => {
        // C(3): 同時刻の別 Date インスタンス（時刻値一致なら同一とみなす）
        inputSheet.getRange(5, 3).setValue(new Date(dt1.getTime()));
        // D(4): ステータス変更
        inputSheet.getRange(4, 4).setValue(S.PENDING);
        // E(5): 同ステータスだが別データに置換
        inputSheet.getRange(7, 5).setValue('ダミー別患者E2');
        // F(6): メモ変更
        inputSheet.getRange(18, 6).setNote('確認中追記メモ');
        // G(7): Date 時刻変更
        inputSheet.getRange(5, 7).setValue(new Date('2026-10-17T00:00:00.000Z'));
        // H(8): 確認中に新規非対象列を追加
        writeDummyInputCol(inputSheet, 8, { status: S.PENDING, patientName: 'ダミー追加未連携H' });
        // I(9): 確認中に新しく 📌 消込先なし 列を追加（確認画面に出ていないため消さない）
        writeDummyInputCol(inputSheet, 9, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー追加ピンI' });
      };
      try {
        const res = sandbox.clearUnmatchedNoForwardReplyColumns(ss);
        assert.strictEqual(res.cleared, true);
        assert.strictEqual(res.clearedCount, 1, '未変更のC列1件のみ消去されること');
        assert.strictEqual(res.remainingCount, 6, '変更4列＋新規追加2列の計6列が残ること');
        assert.strictEqual(res.skippedCount, 4);
        assert.deepStrictEqual(Array.from(res.skippedColumns), [4, 5, 6, 7]);

        const remainingNames = [];
        for (let c = 3; c <= 8; c++) {
          remainingNames.push(inputSheet.getRange(7, c).getValue());
        }
        assert.deepStrictEqual(remainingNames, [
          'ダミー状態変更D',
          'ダミー別患者E2',
          'ダミーメモ変更F',
          'ダミー日付変更G',
          'ダミー追加未連携H',
          'ダミー追加ピンI',
        ]);
        const doneToast = ss.toasts[ss.toasts.length - 1].msg;
        assert(doneToast.includes('1列') && doneToast.includes('6列'), '消去列数と残存列数が通知されること');
        assert(
          doneToast.includes('確認前の列記号') &&
            doneToast.includes('D列') &&
            doneToast.includes('E列') &&
            doneToast.includes('F列') &&
            doneToast.includes('G列'),
          'スキップ列数と確認前の列記号が通知されること'
        );
        assert(!doneToast.includes('ダミー'), '完了通知に患者氏名が含まれないこと');
      } finally {
        state.onUiAlert = null;
      }
    }

    // (b) すべての対象列が確認中に変わった場合は消去も左詰めもせず一切変更しないこと
    {
      const { ss, inputSheet } = buildStandardInputSheet();
      // C(3) は空欄のまま、D(4) に 📌、E(5) に未連携を置く（左詰めされたら D/E が動く）
      writeDummyInputCol(inputSheet, 4, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー全変D' });
      writeDummyInputCol(inputSheet, 5, { status: S.PENDING, patientName: 'ダミー未移動E' });

      state.uiAlertResponse = 'YES';
      state.onUiAlert = () => {
        inputSheet.getRange(4, 4).setValue(S.PENDING);
      };
      try {
        const res = sandbox.clearUnmatchedNoForwardReplyColumns(ss);
        assert.strictEqual(res.cleared, false, '消去可能0列なら cleared: false であること');
        assert.strictEqual(res.clearedCount, 0);
        assert.strictEqual(inputSheet.getRange(7, 3).getValue(), '', '左詰めが走らずC列が空のままであること');
        assert.strictEqual(inputSheet.getRange(7, 4).getValue(), 'ダミー全変D', 'D列がその場に残ること');
        assert.strictEqual(inputSheet.getRange(7, 5).getValue(), 'ダミー未移動E', 'E列がその場に残ること');
      } finally {
        state.onUiAlert = null;
      }
    }

    // (c) YES 後の再読み取りで例外が起きた場合は何も書き込まずに中止すること
    {
      const { ss, inputSheet } = buildStandardInputSheet();
      writeDummyInputCol(inputSheet, 3, { status: S.REPLY_NO_FORWARD, patientName: 'ダミー再読取例外C' });
      const origGetLastCol = inputSheet.getLastColumn.bind(inputSheet);
      let failAfterAlert = false;
      inputSheet.getLastColumn = () => {
        if (failAfterAlert) {
          throw new Error('Simulated post-alert read failure');
        }
        return origGetLastCol();
      };
      state.uiAlertResponse = 'YES';
      state.onUiAlert = () => {
        failAfterAlert = true;
      };
      try {
        const res = sandbox.clearUnmatchedNoForwardReplyColumns(ss);
        assert.strictEqual(res.cleared, false);
        assert.strictEqual(res.clearedCount, 0);
        failAfterAlert = false;
        assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー再読取例外C', '再読取失敗時は何も書き込まないこと');
      } finally {
        state.onUiAlert = null;
        failAfterAlert = false;
        inputSheet.getLastColumn = origGetLastCol;
      }
    }

    recordPass(
      '誤クリア防止④ 確認中の変更検知（ステータス変更・同ステータス別データ・Date時刻比較・メモ変更・新規列追加・全列変更中止・再読取失敗中止）',
      '確認中にステータス・内容・Date時刻・メモが変わった列や新規追加列（📌含む）は消去せず残し、Date同時刻インスタンスは正常照合し、全対象列変更時および再読取失敗時は左詰め含め無変更中止すること'
    );
  }

  // ⑤ 他ステータス全種＆「📌」のみ別値の非消去・C2:C3/台帳/通信不変・一括実行後📌残存＆逆紹介自動消込維持
  {
    // (a) 📌 消込先なし 以外の全18ステータス＋「📌 別ステータス」がどの選択方法でも消去されないこと
    {
      const { ss, inputSheet } = buildStandardInputSheet();
      inputSheet.insertColumnsAfter(inputSheet.getMaxColumns(), 15);
      const otherStatuses = [
        ...Object.values(S).filter((v) => v !== S.REPLY_NO_FORWARD),
        '📌 テスト別表示',
      ];
      otherStatuses.forEach((st, idx) => {
        writeDummyInputCol(inputSheet, 3 + idx, {
          status: st,
          patientName: `ダミー非対象_${idx}`,
        });
      });
      const pinCol = 3 + otherStatuses.length;
      writeDummyInputCol(inputSheet, pinCol, {
        status: S.REPLY_NO_FORWARD,
        patientName: 'ダミー唯一消去ピン',
      });
      // C2:C3 と台帳に保護データを置く
      inputSheet.getRange('C2').setValue('{"dummy":"keep-c2"}');
      const ledgerSheet = ss.getSheetByName(sandbox.getLedgerSheetName());
      ledgerSheet.getRange(2, 1, 1, 5).setValues([['7001', '2026-10-01 09:00:00', '2026-10-01', '0088001', 'ダミー台帳不変']]);
      const ledgerBefore = JSON.stringify(ledgerSheet.getRange(2, 1, 1, 5).getValues());

      state.httpRequests.length = 0;
      state.uiAlertResponse = 'YES';
      const res = sandbox.clearUnmatchedNoForwardReplyColumns(ss);
      assert.strictEqual(res.cleared, true);
      assert.strictEqual(res.clearedCount, 1, '📌 消込先なし 1列だけが消去されること');
      assert.strictEqual(res.remainingCount, otherStatuses.length, '他18ステータス＋「📌 テスト別表示」すべてが残ること');
      assert.strictEqual(inputSheet.getRange('C2').getValue(), '{"dummy":"keep-c2"}', 'C2が変更されないこと');
      assert.strictEqual(JSON.stringify(ledgerSheet.getRange(2, 1, 1, 5).getValues()), ledgerBefore, '台帳が変更されないこと');
      assert.strictEqual(state.httpRequests.length, 0, '外部HTTP通信が0件であること');
      // 残存列のステータス一致確認
      otherStatuses.forEach((st, idx) => {
        assert.strictEqual(inputSheet.getRange(4, 3 + idx).getValue(), st, `非対象ステータス「${st}」が保持されること`);
      });
    }

    // (b) 一括実行終了後に 📌 消込先なし 列が残り、逆紹介による前方紹介の自動消込が従来どおり機能すること
    {
      const { ss, inputSheet } = buildStandardInputSheet();
      const masterSheet = ss.getSheetByName(santeConfig.SHEETS.FACILITY_MASTER);
      masterSheet.getRange(2, 1, 1, 7).setValues([
        ['FAC-PIN-01', '○○中央病院', 'ダミー住所', '0952-00-0001', '', '', ''],
      ]);
      const ledgerSheet = ss.getSheetByName(sandbox.getLedgerSheetName());
      ledgerSheet.getRange(2, 1, 1, 19).setValues([[
        '8801', '2026-10-01 09:00:00', '2026-10-01', '0088100', 'ダミー逆紹介消込患者',
        santeConfig.PHASES.FORWARD, '外来', 'FAC-PIN-01', '○○中央病院', '内科', 'ダミー紹介医',
        '内科', '大江健介', santeConfig.REPLY_STATUS.UNCREATED, '', '', '不要', '', '内科',
      ]]);
      sandbox.expandJsonAndMatchLedger(
        JSON.stringify([
          {
            受診日: '2026-10-15',
            患者ID: '0088100',
            患者氏名: 'ダミー逆紹介消込患者',
            連携フェーズ: santeConfig.PHASES.BACKWARD,
            受入形態: '外来',
            連携先施設名: '○○中央病院',
            連携先診療科: '内科',
            連携先医師名: 'ダミー紹介医',
            当院担当診療科: '内科',
            担当医師: '大江健介',
          },
          {
            受診日: '2026-10-15',
            患者ID: '0088200',
            患者氏名: 'ダミー単独返書患者',
            連携フェーズ: santeConfig.PHASES.REPLY,
            受入形態: '外来',
            連携先施設名: '○○中央病院',
            連携先診療科: '内科',
            連携先医師名: 'ダミー別医師',
          },
        ]),
        ss
      );
      assert.strictEqual(inputSheet.getRange(18, 3).getValue(), 'kintone#8801 (2026-10-01受診分)', '逆紹介列に前方消込先が入ること');
      assert.strictEqual(inputSheet.getRange(4, 4).getValue(), S.REPLY_NO_FORWARD, '単独返書列が📌消込先なしになること');

      state.httpRequests.length = 0;
      const batchRes = sandbox.executeBatchProcess({ ss });
      assert.strictEqual(batchRes.kintonePosted, 1, '逆紹介が新規POSTされること');
      assert.strictEqual(batchRes.kintonePutUpdated, 1, '逆紹介により前方紹介が自動消込PUTされること');
      // 台帳の元前方行（2行目）が作成・送付完了＆返書日2026-10-15へ更新されていること
      const fwdRow = ledgerSheet.getRange(2, 1, 1, 15).getValues()[0];
      assert.strictEqual(fwdRow[13], santeConfig.REPLY_STATUS.COMPLETED, '逆紹介で前方記録が作成・送付完了になること');
      assert.strictEqual(fwdRow[14], '2026-10-15', '逆紹介で前方記録の返書日が更新されること');
      // 単独返書（📌 消込先なし）列は一括実行後も消されずシートに残ること
      assert.strictEqual(inputSheet.getRange(4, 3).getValue(), S.REPLY_NO_FORWARD, '一括実行後も📌消込先なし列がシートに残ること');
      assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー単独返書患者');
    }

    recordPass(
      '誤クリア防止⑤ 他ステータス全種＆「📌」のみ別値の非消去・C2:C3/台帳/通信不変・一括実行後📌残存＆逆紹介自動消込維持',
      '📌消込先なし以外の全18ステータスと「📌 テスト別表示」は消去されず、C2:C3/台帳/外部通信が不変であり、一括実行後の📌残存と逆紹介による前方自動消込も維持されていること'
    );
  }

  // ⑥ 控えコピー後始末①: setName失敗・copyTo失敗・保存確認失敗・setName欠如・同一シート返却保護・既存コピー/控え温存
  {
    const setupManualScenario = () => {
      const ss = new MockSpreadsheet();
      const inputSh = ss.insertSheet(santeConfig.SHEETS.INPUT);
      const userCopy = ss.insertSheet(`${manualSheetName} のコピー`);
      userCopy.getRange(1, 1).setValue('利用者自身のコピー控え');
      const existingBackup = ss.insertSheet(`${manualBackupPrefix}20261030-0900`);
      existingBackup.getRange(1, 1).setValue('既存の日付付き控え');
      const manual = ss.insertSheet(manualSheetName);
      manual.getRange(1, 1).setValue('元のマニュアル本文').setNote('元メモ').setBackground('#D9EAD3');
      state.activeSpreadsheet = ss;
      return { ss, inputSh, userCopy, existingBackup, manual };
    };

    const assertProtectedSheetsIntact = (ss, manual, userCopy, existingBackup, label) => {
      assert.strictEqual(manual.getRange(1, 1).getValue(), '元のマニュアル本文', `${label}: 元マニュアル値保持`);
      assert.strictEqual(manual.getRange(1, 1).getNote(), '元メモ', `${label}: 元マニュアルメモ保持`);
      assert.strictEqual(manual.getRange(1, 1).getBackground(), '#D9EAD3', `${label}: 元マニュアル書式保持`);
      assert(ss.getSheetByName(manualSheetName), `${label}: 元マニュアルタブ残存`);
      assert(ss.getSheetByName(`${manualSheetName} のコピー`), `${label}: 利用者自身のコピーが残存`);
      assert.strictEqual(userCopy.getRange(1, 1).getValue(), '利用者自身のコピー控え');
      assert(ss.getSheetByName(`${manualBackupPrefix}20261030-0900`), `${label}: 既存日付付き控えが残存`);
      assert.strictEqual(existingBackup.getRange(1, 1).getValue(), '既存の日付付き控え');
      assert(ss.getSheetByName(santeConfig.SHEETS.INPUT), `${label}: 他シート残存`);
    };

    // (a) setName 失敗時: 今回作ったコピーだけ削除され、利用者コピー・既存控え・元マニュアル・他シートは残ること
    {
      const { ss, userCopy, existingBackup, manual } = setupManualScenario();
      const beforeNames = ss.getSheets().map((s) => s.getName());
      state.uiAlertResponse = 'YES';
      state.failSetName = true;
      try {
        const res = sandbox.recreateManualSheetWithBackup(ss, new Date('2026-10-31T01:00:00Z'));
        assert.strictEqual(res.recreated, false);
        assert.strictEqual(res.reason, 'BACKUP_FAILED');
        assert.deepStrictEqual(
          ss.getSheets().map((s) => s.getName()),
          beforeNames,
          'setName失敗時に今回作ったコピーだけが削除されシート一覧が元どおりであること'
        );
        assert.strictEqual(ss._deletedSheetNames.length, 1, '削除されたのは今回作ったコピー1枚のみであること');
        assertProtectedSheetsIntact(ss, manual, userCopy, existingBackup, 'setName失敗');
      } finally {
        state.failSetName = false;
      }
    }

    // (b) copyTo 失敗時: 何も削除せず元マニュアルも書き換えないこと
    {
      const { ss, userCopy, existingBackup, manual } = setupManualScenario();
      const beforeNames = ss.getSheets().map((s) => s.getName());
      state.uiAlertResponse = 'YES';
      state.failCopyTo = true;
      try {
        const res = sandbox.recreateManualSheetWithBackup(ss, new Date('2026-10-31T01:00:00Z'));
        assert.strictEqual(res.recreated, false);
        assert.strictEqual(res.reason, 'BACKUP_FAILED');
        assert.strictEqual(ss._deletedSheetNames.length, 0, 'copyTo失敗時は1枚も削除しないこと');
        assert.deepStrictEqual(ss.getSheets().map((s) => s.getName()), beforeNames);
        assertProtectedSheetsIntact(ss, manual, userCopy, existingBackup, 'copyTo失敗');
      } finally {
        state.failCopyTo = false;
      }
    }

    // (c) 保存確認失敗（getSheetByName が控え名を返さない）時: 今回作ったコピーだけ削除されること
    {
      const { ss, userCopy, existingBackup, manual } = setupManualScenario();
      const beforeNames = ss.getSheets().map((s) => s.getName());
      const origGetByName = ss.getSheetByName.bind(ss);
      ss.getSheetByName = (name) => {
        if (name === `${manualBackupPrefix}20261031-1000`) return null;
        return origGetByName(name);
      };
      state.uiAlertResponse = 'YES';
      try {
        const res = sandbox.recreateManualSheetWithBackup(ss, new Date('2026-10-31T01:00:00Z'));
        assert.strictEqual(res.recreated, false);
        assert.strictEqual(res.reason, 'BACKUP_FAILED');
        assert.strictEqual(ss._deletedSheetNames.length, 1, '保存確認失敗時は今回作ったコピー1枚のみ削除されること');
        assert.deepStrictEqual(ss.getSheets().map((s) => s.getName()), beforeNames);
        assertProtectedSheetsIntact(ss, manual, userCopy, existingBackup, '保存確認失敗');
      } finally {
        ss.getSheetByName = origGetByName;
      }
    }

    // (d) 作成結果に setName がない場合: 今回作ったコピーだけ削除されること
    {
      const { ss, userCopy, existingBackup, manual } = setupManualScenario();
      const beforeNames = ss.getSheets().map((s) => s.getName());
      const origCopyTo = manual.copyTo.bind(manual);
      manual.copyTo = (dest) => {
        const clone = origCopyTo(dest);
        clone.setName = undefined;
        return clone;
      };
      state.uiAlertResponse = 'YES';
      try {
        const res = sandbox.recreateManualSheetWithBackup(ss, new Date('2026-10-31T01:00:00Z'));
        assert.strictEqual(res.recreated, false);
        assert.strictEqual(res.reason, 'BACKUP_FAILED');
        assert.strictEqual(ss._deletedSheetNames.length, 1, 'setName欠如時も今回作ったコピー1枚のみ削除されること');
        assert.deepStrictEqual(ss.getSheets().map((s) => s.getName()), beforeNames);
        assertProtectedSheetsIntact(ss, manual, userCopy, existingBackup, 'setName欠如');
      } finally {
        manual.copyTo = origCopyTo;
      }
    }

    // (e) 防御検証: copyTo が元シートと同一 sheetId のラッパーを返した場合は絶対に deleteSheet しないこと
    {
      const { ss, userCopy, existingBackup, manual } = setupManualScenario();
      const origCopyTo = manual.copyTo.bind(manual);
      manual.copyTo = () => ({
        getSheetId: () => manual.getSheetId(),
        setName: () => {
          throw new Error('Simulated rename error on same-id wrapper');
        },
      });
      state.uiAlertResponse = 'YES';
      try {
        const res = sandbox.recreateManualSheetWithBackup(ss, new Date('2026-10-31T01:00:00Z'));
        assert.strictEqual(res.recreated, false);
        assert.strictEqual(res.reason, 'BACKUP_FAILED');
        assert.strictEqual(ss._deletedSheetNames.length, 0, '元シートと同一sheetIdの場合は絶対に削除しないこと');
        assertProtectedSheetsIntact(ss, manual, userCopy, existingBackup, '同一sheetId保護');
      } finally {
        manual.copyTo = origCopyTo;
      }
    }

    recordPass(
      '控えコピー後始末① setName失敗・copyTo失敗・保存確認失敗・setName欠如・同一シート返却保護・既存コピー/控え温存',
      'setName失敗・保存確認失敗・setName欠如時は今回作ったコピーだけを削除して利用者自身のコピー/既存控え/元マニュアル/他シートを保護し、copyTo失敗や同一sheetId返却時は何も削除しないこと'
    );
  }

  // ⑦ 控えコピー後始末②: deleteSheet失敗時の警告通知＆PHI/スタック非出力・正常再作成/NO/新規作成維持
  {
    // (a) deleteSheet も失敗した場合
    {
      const ss = new MockSpreadsheet();
      ss.insertSheet(santeConfig.SHEETS.INPUT);
      const manual = ss.insertSheet(manualSheetName);
      manual.getRange(1, 1).setValue('削除失敗保護マニュアル').setNote('保護メモ');
      state.activeSpreadsheet = ss;
      state.uiAlertResponse = 'YES';
      state.logs.length = 0;
      ss.toasts.length = 0;
      state.failSetName = true;
      state.failDeleteSheet = true;
      try {
        const res = sandbox.recreateManualSheetWithBackup(ss, new Date('2026-10-31T01:00:00Z'));
        assert.strictEqual(res.recreated, false);
        assert.strictEqual(res.reason, 'BACKUP_FAILED');
        assert.strictEqual(manual.getRange(1, 1).getValue(), '削除失敗保護マニュアル', '元マニュアルを書き換えないこと');
        assert.strictEqual(manual.getRange(1, 1).getNote(), '保護メモ');
        const toastMsg = ss.toasts[ss.toasts.length - 1].msg;
        assert(
          toastMsg.includes('作成途中のコピーのタブが残っている可能性があります。内容を確認してください'),
          '削除失敗時の警告メッセージが通知に含まれること'
        );
        const logText = state.logs.join('\n');
        assert(!logText.includes('    at '), 'ログにスタックトレースを出さないこと');
      } finally {
        state.failSetName = false;
        state.failDeleteSheet = false;
      }
    }

    // (b) 正常な再作成では控えが削除されず残り、NOでは作成も削除もせず、新規作成は最終名で作成されること
    {
      const ss = new MockSpreadsheet();
      ss.insertSheet(santeConfig.SHEETS.INPUT);
      const freshRes = sandbox.setupManualSheet(ss);
      assert.strictEqual(freshRes.created, true);
      assert.strictEqual(freshRes.sheet.getName(), manualSheetName, '新規作成は最終名で作成されること');
      assert.strictEqual(ss._deletedSheetNames.length, 0);

      // NO 選択
      state.uiAlertResponse = 'NO';
      const noRes = sandbox.recreateManualSheetWithBackup(ss, new Date('2026-10-31T02:00:00Z'));
      assert.strictEqual(noRes.recreated, false);
      assert.strictEqual(ss.getSheets().length, 2, 'NOではタブが増減しないこと');
      assert.strictEqual(ss._deletedSheetNames.length, 0);

      // YES 正常再作成
      freshRes.sheet.getRange(1, 1).setValue('正常再作成前の旧見出し');
      state.uiAlertResponse = 'YES';
      const yesRes = sandbox.recreateManualSheetWithBackup(ss, new Date('2026-10-31T02:00:00Z'));
      assert.strictEqual(yesRes.recreated, true);
      assert.strictEqual(yesRes.backupSheetName, `${manualBackupPrefix}20261031-1100`);
      assert(ss.getSheetByName(yesRes.backupSheetName), '正常再作成の控えタブが自動削除されず残ること');
      assert.strictEqual(ss._deletedSheetNames.length, 0, '正常再作成時は1枚も削除しないこと');
      assert(String(freshRes.sheet.getRange(1, 1).getValue()).includes(manualSheetName), '元タブが最新版になること');
    }

    recordPass(
      '控えコピー後始末② deleteSheet失敗時の警告通知＆PHI/スタック非出力・正常再作成/NO/新規作成維持',
      'deleteSheet失敗時にBACKUP_FAILEDと所定警告通知を返しつつ元マニュアルを保護し、正常再作成では控えが残存、NOでは作成・削除せず、新規作成は最終名のまま維持されること'
    );
  }

  // ⑧ マニュアル改訂①: 同一消込先ID重複の曖昧表現除去・3メニュー非消去明記・新誤クリア防止3箇所・控え後始末・onOpen不変・A1:D5来院日不在
  {
    const ss = new MockSpreadsheet();
    ss.insertSheet(santeConfig.SHEETS.INPUT);
    state.activeSpreadsheet = ss;
    const manualSheet = sandbox.setupManualSheet(ss).sheet;
    const rows2D = manualSheet.getRange(1, 1, manualSheet.getLastRow(), 2).getValues();
    const fullText = rows2D.map((r) => `${r[0]}\t${r[1]}`).join('\n');

    // (1) 「不要な列を整理したあと」が残っていないこと
    assert(!fullText.includes('不要な列を整理したあと'), '曖昧な表現「不要な列を整理したあと」が残っていないこと');

    // (2) ⚠ 同一消込先ID重複 の説明が要件どおりであること
    const conflictRow = rows2D.find((r) => String(r[0]).trim() === S.TARGET_ID_CONFLICT_PREFIX);
    assert(conflictRow, '⚠ 同一消込先ID重複 の説明行が存在すること');
    const conflictText = String(conflictRow[1]);
    [
      '年度別連携台帳を確認します',
      '正しい消込先ID（kintone#<ID>）へ修正します',
      '列を削除せず、管理者（祐介さん）に相談してください',
      '「🧹 送信完了・処理済列のクリア整理」',
      '「🧹 重複・既消込済・対象外を一括除外（漏れ分のみ残す）」',
      '「📌 消込先なしの返書列を処理済クリア」',
      '消去されません',
      '「🔍 全列の5重ロック再照合」',
      '18行目が自動照合の結果で書き換わる',
    ].forEach((kw) => {
      assert(conflictText.includes(kw), `⚠ 同一消込先ID重複 の説明に「${kw}」が含まれること`);
    });

    // (3) 新しい誤クリア防止の説明が3箇所（ステータス一覧・第11章・第13章）に反映されていること
    const pinStatusRow = rows2D.find((r) => String(r[0]).trim() === S.REPLY_NO_FORWARD);
    assert(pinStatusRow, '📌 消込先なし（単独報告／過去分）のステータス説明行が存在すること');
    const pinStatusText = String(pinStatusRow[1]);
    ['C列以降', '選んだ範囲内', 'A1', '確認画面', '列記号', '患者情報は出ません', 'YES', '再確認', '残します', '自動消去されず'].forEach(
      (kw) => assert(pinStatusText.includes(kw), `第5章 📌 消込先なし 説明に「${kw}」が含まれること`)
    );

    const ch11DangerRow = rows2D.find((r) => String(r[0]).trim() === '途中で絶対に押してはいけないクリア系メニュー');
    assert(ch11DangerRow, '第11章の途中クリア禁止行が存在すること');
    const ch11Text = String(ch11DangerRow[1]);
    ['絶対に押さないでください', 'C列以降', '選択範囲内', 'A列・B列', '別シート', '確認画面', '列記号', 'YES', '再確認', '自動でも消去されません'].forEach(
      (kw) => assert(ch11Text.includes(kw), `第11章の注意書きに「${kw}」が含まれること`)
    );

    const ch13PinRow = rows2D.find((r) => String(r[0]).trim() === '📌 消込先なしの返書列を処理済クリア');
    assert(ch13PinRow, '第13章の 📌 消込先なしの返書列を処理済クリア 行が存在すること');
    const ch13PinText = String(ch13PinRow[1]);
    [
      'C列以降',
      '選んだ範囲内',
      'A列・B列',
      '別のシート',
      '全体消去に切り替えず',
      '確認画面（YES/NO）',
      '列記号',
      '患者情報は出ません',
      'YES を押したときだけ',
      '再確認',
      '変わった列は消去せず残します',
      '絶対に押さないでください',
    ].forEach((kw) => assert(ch13PinText.includes(kw), `第13章 📌 クリア説明に「${kw}」が含まれること`));

    // (4) 控え作成失敗時のコピー削除補足とバージョン更新（a65a73f）
    const ch13RecreateRow = rows2D.find((r) => String(r[0]).trim() === '📖 使い方マニュアルを最新版で再作成');
    assert(ch13RecreateRow, '第13章のマニュアル再作成行が存在すること');
    assert(
      String(ch13RecreateRow[1]).includes('作りかけたコピーのタブだけを削除') &&
        String(ch13RecreateRow[1]).includes('管理者に相談'),
      '第13章のマニュアル再作成にコピー削除補足と削除失敗時の相談案内があること'
    );
    assert(
      String(rows2D[0][1]).includes('a65a73f') && String(rows2D[0][1]).includes('誤クリア防止'),
      '1行目ヘッダーに a65a73f 基準と今回の変更内容が表示されること'
    );

    // (5) A1:D5 に「来院日」がなく、onOpen 全メニュー一致・不変であること
    const topA1D5 = manualSheet.getRange(1, 1, 5, 4).getValues();
    topA1D5.forEach((row) => {
      row.forEach((val) => {
        assert(!String(val || '').includes('来院日'), '改訂後マニュアルの A1:D5 に「来院日」がないこと');
      });
    });

    recordPass(
      'マニュアル改訂① 同一消込先ID重複の曖昧表現除去・3メニュー非消去明記・新誤クリア防止3箇所・控え後始末・onOpen不変・A1:D5来院日不在',
      '実シートのマニュアル本文から「不要な列を整理したあと」が消え、同一消込先ID重複の正確な対処・新誤クリア防止3箇所・控えコピー削除補足・a65a73f基準表記・A1:D5来院日不在がすべて確認できること'
    );
  }
}

// ============================================================================
// 4.7 台帳→kintone 手動同期（L・M・N・R列）・差分プレビュー・基準作成・項目定義チェック
// ============================================================================
{
  const santeConfig = vm.runInContext('SANTE_CONFIG', sandbox);
  const fc = santeConfig.KINTONE.FIELD_CODES;
  const RS = santeConfig.REPLY_STATUS;
  const SH = santeConfig.SHEETS;

  // テスト用ヘルパー: 19列台帳行を作成
  const makeLedgerRow = (id, opts) => {
    const o = opts || {};
    return [
      String(id),
      '2026-10-01 09:00:00',
      o.visitDate || '2026-10-01',
      o.patientId || `0099${String(id).padStart(3, '0')}`,
      o.patientName || `ダミー同期患者_${id}`,
      o.phase || santeConfig.PHASES.FORWARD,
      '入院',
      'FAC-SYNC-01',
      '○○中央病院',
      '内科',
      'ダミー紹介医',
      o.ourDept !== undefined ? o.ourDept : '内科',
      o.ourDoctor !== undefined ? o.ourDoctor : '大江健介',
      o.replyStatus !== undefined ? o.replyStatus : RS.UNCREATED,
      o.replyDate || '',
      '',
      '未送信',
      o.remarks !== undefined ? o.remarks : '',
      '内科',
    ];
  };

  // テスト用ヘルパー: kintone モックDB（Map<id, {revision, ourDept, ourDoctor, replyStatus, remarks}>）と GET/PUT ハンドラを構成
  const installMockKintoneDb = (dbMap, customPutHandler) => {
    state.kintoneGetHandler = (url) => {
      const m = decodeURIComponent(url).match(/\$id in \(([^)]+)\)/);
      const reqIds = m
        ? m[1].split(',').map((s) => s.replace(/["'\s]/g, '')).filter(Boolean)
        : [];
      const records = [];
      reqIds.forEach((id) => {
        const rec = dbMap.get(id);
        if (!rec) return;
        records.push({
          $id: { value: id },
          $revision: { value: String(rec.revision || '1') },
          [fc.OUR_DEPT]: { value: rec.ourDept || '' },
          [fc.OUR_DOCTOR]: { value: rec.ourDoctor || '' },
          [fc.REPLY_STATUS]: { value: rec.replyStatus || '' },
          [fc.REMARKS]: { value: rec.remarks || '' },
        });
      });
      return {
        getResponseCode: () => 200,
        getContentText: () => JSON.stringify({ records }),
      };
    };
    state.kintoneCustomHandler = (url, options, parsedPayload) => {
      if (typeof customPutHandler === 'function') {
        return customPutHandler(url, options, parsedPayload, dbMap);
      }
      const method = String((options && options.method) || 'get').toLowerCase();
      if (method === 'put' && parsedPayload && Array.isArray(parsedPayload.records)) {
        const updated = [];
        for (const item of parsedPayload.records) {
          const id = String(item.id);
          const cur = dbMap.get(id);
          if (!cur) {
            return {
              getResponseCode: () => 404,
              getContentText: () => JSON.stringify({ code: 'GAIA_RE01', message: 'Not found' }),
            };
          }
          if (item.revision !== undefined && String(item.revision) !== String(cur.revision)) {
            return {
              getResponseCode: () => 409,
              getContentText: () => JSON.stringify({ code: 'GAIA_CO02', message: 'Revision conflict' }),
            };
          }
          const nextRev = String(Number(cur.revision || 1) + 1);
          const recBody = item.record || {};
          if (recBody[fc.OUR_DEPT]) cur.ourDept = recBody[fc.OUR_DEPT].value;
          if (recBody[fc.OUR_DOCTOR]) cur.ourDoctor = recBody[fc.OUR_DOCTOR].value;
          if (recBody[fc.REPLY_STATUS]) cur.replyStatus = recBody[fc.REPLY_STATUS].value;
          if (recBody[fc.REMARKS]) cur.remarks = recBody[fc.REMARKS].value;
          cur.revision = nextRev;
          updated.push({ id, revision: nextRev });
        }
        return {
          getResponseCode: () => 200,
          getContentText: () => JSON.stringify({ records: updated }),
        };
      }
      return {
        getResponseCode: () => 200,
        getContentText: () => JSON.stringify({ ids: ['9999'], revisions: ['1'] }),
      };
    };
  };

  const resetKintoneMockHandlers = () => {
    state.kintoneGetHandler = null;
    state.kintoneCustomHandler = null;
    state.kintoneFormFieldsHandler = null;
    state.onUiAlert = null;
    state.lockBusy = false;
  };

  const seedBaselineRow = (ss, recId, sheetName, vals, revision, status, holdReason) => {
    const metaSheet = sandbox.getOrCreateSyncMetaSheet(ss);
    const nextRow = Math.max(metaSheet.getLastRow() + 1, 2);
    metaSheet.getRange(nextRow, 1, 1, 10).setValues([[
      String(recId),
      sheetName,
      vals.ourDept || '',
      vals.ourDoctor || '',
      vals.replyStatus || '',
      vals.remarks || '',
      String(revision || '1'),
      '2026-10-01 09:00:00',
      status || '同期済',
      holdReason || '',
    ]]);
  };

  // ① 正規化（略称医師・診療科自動決定・退職医退避＝POST同等・差なし判定・一覧外医師保留・選択肢エラー）
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
    // 101: 略称「大江」＋診療科空欄 → POST と同じく 内科 / 大江健介 に正規化され差なし
    // 102: 退職医「野田明生」＋診療科空欄＋備考「連絡」 → POST と同じく 整形外科 / '' / 「連絡 / 旧/他担当医:野田明生」で差なし
    // 103: 現役医師から一覧にない「架空医師」へ変更 → 退避発生のため保留（非送信）
    // 104: 診療科を一覧にない「皮膚科」へ変更 → 選択肢エラー（非送信）
    // 105: 返書ステータスを一覧にない「不明ステータス」へ変更 → 選択肢エラー（非送信）
    ledger.getRange(2, 1, 5, 19).setValues([
      makeLedgerRow('101', { ourDept: '', ourDoctor: '大江', replyStatus: RS.UNCREATED, remarks: '' }),
      makeLedgerRow('102', { ourDept: '', ourDoctor: '野田明生', replyStatus: RS.UNCREATED, remarks: '連絡' }),
      makeLedgerRow('103', { ourDept: '内科', ourDoctor: '架空医師', replyStatus: RS.UNCREATED, remarks: '' }),
      makeLedgerRow('104', { ourDept: '皮膚科', ourDoctor: '', replyStatus: RS.UNCREATED, remarks: '' }),
      makeLedgerRow('105', { ourDept: '内科', ourDoctor: '大江健介', replyStatus: '不明ステータス', remarks: '' }),
    ]);

    const db = new Map([
      ['101', { revision: '2', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' }],
      ['102', { revision: '2', ourDept: '整形外科', ourDoctor: '', replyStatus: RS.UNCREATED, remarks: '連絡 / 旧/他担当医:野田明生' }],
      ['103', { revision: '2', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' }],
      ['104', { revision: '2', ourDept: '内科', ourDoctor: '', replyStatus: RS.UNCREATED, remarks: '' }],
      ['105', { revision: '2', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' }],
    ]);
    seedBaselineRow(ss, '101', ledger.getName(), db.get('101'), '2');
    seedBaselineRow(ss, '102', ledger.getName(), db.get('102'), '2');
    seedBaselineRow(ss, '103', ledger.getName(), db.get('103'), '2');
    seedBaselineRow(ss, '104', ledger.getName(), db.get('104'), '2');
    seedBaselineRow(ss, '105', ledger.getName(), db.get('105'), '2');

    installMockKintoneDb(db);
    try {
      state.httpRequests.length = 0;
      state.uiAlerts = [];
      state.uiAlertResponse = 'OK';
      const prev = sandbox.previewLedgerSyncManual({ ss });
      assert.strictEqual(prev.ok, true);
      assert.strictEqual(prev.counts['変更なし'], 2, '略称医師(101)・退職医退避(102)はPOST同等正規化で差なし判定されること');
      assert.strictEqual(prev.counts['ルール保留（要確認）'], 1, '一覧外医師(103)は保留になること');
      assert.strictEqual(prev.counts['選択肢エラー'], 2, '無効診療科(104)・無効返書ステータス(105)は選択肢エラーになること');
      assert.strictEqual(prev.counts['送信予定'], 0, 'いずれも送信予定にならないこと');

      // 手動同期実行しても1件もPUT送信されないこと
      state.httpRequests.length = 0;
      state.uiAlertResponse = 'YES';
      const runRes = sandbox.runLedgerSyncManual({ ss });
      assert.strictEqual(runRes.syncedCount, 0);
      assert.strictEqual(runRes.heldCount, 1);
      assert.strictEqual(runRes.optionErrorCount, 2);
      const putReqs = state.httpRequests.filter((r) => String((r.options && r.options.method) || '').toLowerCase() === 'put');
      assert.strictEqual(putReqs.length, 0, '一覧外医師や選択肢エラーはkintoneへPUT送信されないこと');
    } finally {
      resetKintoneMockHandlers();
    }

    recordPass(
      '台帳同期① 正規化（略称医師・診療科自動決定・退職医退避＝POST同等・差なし判定・一覧外医師保留・選択肢エラー）',
      '略称医師・医師由来診療科・退職医退避がPOSTと同じ結果に正規化されて差なし判定され、一覧外医師は保留、選択肢外のL/N値は選択肢エラーとなり一切PUT送信されないこと'
    );
  }

  // ② N列特別ルール（未作成⇔返書不要⇔空欄は送信予定 / 作成・送付完了＆対象外関係・混在行はすべて保留）
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
    // 201: 未作成 -> 返書不要（医師判断） => 送信予定（N列のみ送信）
    // 202: 返書不要（医師判断） -> 未作成 => 送信予定
    // 203: 未作成 -> ''（空欄） => 送信予定
    // 204: 未作成 -> 作成・送付完了 => 保留
    // 205: 作成・送付完了 -> 未作成 => 保留
    // 206: 未作成 -> 対象外 => 保留
    // 207: 対象外 -> 未作成 => 保留
    // 208: M変更(可) + N(作成・送付完了へ変更・保留) 混在 => 行全体保留
    ledger.getRange(2, 1, 8, 19).setValues([
      makeLedgerRow('201', { replyStatus: RS.NOT_REQUIRED }),
      makeLedgerRow('202', { replyStatus: RS.UNCREATED }),
      makeLedgerRow('203', { replyStatus: '' }),
      makeLedgerRow('204', { replyStatus: RS.COMPLETED }),
      makeLedgerRow('205', { replyStatus: RS.UNCREATED }),
      makeLedgerRow('206', { replyStatus: RS.NOT_APPLICABLE }),
      makeLedgerRow('207', { replyStatus: RS.UNCREATED }),
      makeLedgerRow('208', { ourDept: '脳神経内科外科', ourDoctor: '田中淳', replyStatus: RS.COMPLETED }),
    ]);

    const db = new Map([
      ['201', { revision: '1', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' }],
      ['202', { revision: '1', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.NOT_REQUIRED, remarks: '' }],
      ['203', { revision: '1', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' }],
      ['204', { revision: '1', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' }],
      ['205', { revision: '1', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.COMPLETED, remarks: '' }],
      ['206', { revision: '1', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' }],
      ['207', { revision: '1', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.NOT_APPLICABLE, remarks: '' }],
      ['208', { revision: '1', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' }],
    ]);
    db.forEach((v, k) => seedBaselineRow(ss, k, ledger.getName(), v, '1'));

    installMockKintoneDb(db);
    try {
      state.httpRequests.length = 0;
      state.uiAlertResponse = 'YES';
      const runRes = sandbox.runLedgerSyncManual({ ss });
      assert.strictEqual(runRes.syncedCount, 3, '201・202・203の3件のみ送信されること');
      assert.strictEqual(runRes.heldCount, 5, '204〜208（完了/対象外/混在行）の5件がすべて保留になること');
      const putReq = state.httpRequests.find((r) => String((r.options && r.options.method) || '').toLowerCase() === 'put');
      assert(putReq, 'PUTリクエストが送信されていること');
      assert.deepStrictEqual(
        putReq.parsedPayload.records.map((r) => r.id),
        ['201', '202', '203'],
        '送信対象が201・202・203のみであること'
      );
      // N列のみ変わった201は返書ステータスだけ送信し、L・M・Rは含まないこと
      assert.deepStrictEqual(Object.keys(putReq.parsedPayload.records[0].record), [fc.REPLY_STATUS]);
      assert.strictEqual(db.get('201').replyStatus, RS.NOT_REQUIRED);
      assert.strictEqual(db.get('204').replyStatus, RS.UNCREATED, '作成・送付完了への変更は送信されないこと');
      assert.strictEqual(db.get('205').replyStatus, RS.COMPLETED, '作成・送付完了からの戻しは送信されないこと');
      assert.strictEqual(db.get('208').ourDoctor, '大江健介', '混在行はM列も送られず行全体が保留になること');
    } finally {
      resetKintoneMockHandlers();
    }

    recordPass(
      '台帳同期② N列特別ルール（未作成⇔返書不要⇔空欄は送信予定 / 作成・送付完了＆対象外関係・混在行はすべて保留）',
      'N列は未作成・返書不要（医師判断）・空欄の間だけN単独で送信され、作成・送付完了や対象外が関係する変更および送れる項目との混在行は行全体が保留になること'
    );
  }

  // ③ 競合検知・送信直前再確認・$revision付与（他項目更新時の新$revision追従）・両側同値変更の基準更新＆プレビュー非書込・HTTP 409
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
    // 301: kintone側だけ変更 → kintone側変更で保留
    // 302: 両側が異なる値に変更 → 両側変更で保留
    // 303: 両側が同じ値（作成・送付完了）に変更 → 競合にせず基準更新（プレビューでは書込なし）
    // 304: 送信予定だが確認画面表示中にkintoneのM列が変わる → 送信直前再確認で保留
    // 305: 送信予定でkintoneのL/M/N/Rは基準のまま、$revisionだけ 2→5 に増加 → 読み直したrevision=5でPUT成功（L/M/Rまとめて送信）
    // 306: 送信予定だが確認画面表示中に台帳のR列が変わる → 今回送らず次回回し
    ledger.getRange(2, 1, 6, 19).setValues([
      makeLedgerRow('301', { ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' }),
      makeLedgerRow('302', { ourDept: '脳神経内科外科', ourDoctor: '田中淳', replyStatus: RS.UNCREATED, remarks: '' }),
      makeLedgerRow('303', { ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.COMPLETED, remarks: '' }),
      makeLedgerRow('304', { ourDept: '脳神経内科外科', ourDoctor: '田中淳', replyStatus: RS.UNCREATED, remarks: '' }),
      makeLedgerRow('305', { ourDept: '脳神経内科外科', ourDoctor: '田中淳', replyStatus: RS.UNCREATED, remarks: '変更メモ' }),
      makeLedgerRow('306', { ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '確認前メモ' }),
    ]);

    const baseVal = { ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' };
    const db = new Map([
      ['301', { revision: '3', ourDept: '内科', ourDoctor: '村山賢一郎', replyStatus: RS.UNCREATED, remarks: '' }],
      ['302', { revision: '3', ourDept: '内科', ourDoctor: '村山賢一郎', replyStatus: RS.UNCREATED, remarks: '' }],
      ['303', { revision: '4', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.COMPLETED, remarks: '' }],
      ['304', { revision: '2', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' }],
      ['305', { revision: '5', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' }],
      ['306', { revision: '2', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' }],
    ]);
    ['301', '302', '303', '304', '305', '306'].forEach((id) => seedBaselineRow(ss, id, ledger.getName(), baseVal, '2'));

    installMockKintoneDb(db);
    try {
      // プレビューでは 303 の基準更新は行われず「基準更新の候補」としてカウントされるだけであること
      state.uiAlertResponse = 'OK';
      const prev = sandbox.previewLedgerSyncManual({ ss });
      assert.strictEqual(prev.counts['kintone側変更で保留'], 1);
      assert.strictEqual(prev.counts['両側変更で保留'], 1);
      assert.strictEqual(prev.counts['基準更新の候補'], 1);
      assert.strictEqual(prev.counts['送信予定'], 3);
      const metaAfterPrev = sandbox.readSyncMetaState(ss).metaMap.get('303');
      assert.strictEqual(metaAfterPrev.replyStatus, RS.UNCREATED, 'プレビューでは同期メタの基準を書き換えないこと');
      assert.strictEqual(ss.getSheetByName(SH.AUDIT_LOG), null, 'プレビューでは監査ログを作成・書込しないこと');

      // 手動同期実行: 確認画面中に 304 の kintone 値と 306 の台帳値を変更
      state.httpRequests.length = 0;
      state.uiAlertResponse = 'YES';
      state.onUiAlert = () => {
        db.get('304').ourDoctor = '村山賢一郎';
        db.get('304').revision = '9';
        ledger.getRange(7, 18).setValue('確認中に編集したメモ'); // 306 は 7行目 R列(18)
      };
      const runRes = sandbox.runLedgerSyncManual({ ss });
      assert.strictEqual(runRes.syncedCount, 1, '305の1件のみPUT送信されること');
      assert.strictEqual(runRes.baselineUpdatedCount, 1, '303が競合にされず基準更新されること');
      assert.strictEqual(runRes.deferredLedgerChangedCount, 1, '確認中に台帳が変わった306は次回回しになること');
      assert.strictEqual(runRes.conflictCount, 2, '302と送信直前変更の304が競合保留になること');
      assert.strictEqual(runRes.heldCount, 1, '301が保留になること');

      const putReq = state.httpRequests.find((r) => String((r.options && r.options.method) || '').toLowerCase() === 'put');
      assert.strictEqual(putReq.parsedPayload.records.length, 1);
      assert.strictEqual(putReq.parsedPayload.records[0].id, '305');
      assert.strictEqual(putReq.parsedPayload.records[0].revision, '5', 'L・M・N・R不変で$revisionのみ増加した305へ最新revision=5を付けてPUTすること');
      assert.deepStrictEqual(
        Object.keys(putReq.parsedPayload.records[0].record).sort(),
        [fc.OUR_DEPT, fc.OUR_DOCTOR, fc.REMARKS].sort(),
        'L/M/R変更時はL・M・Rの3項目をまとめて送りN列は含めないこと'
      );

      // 303 の基準が作成・送付完了 & revision=4 へ更新され、監査ログに「基準更新」があること
      const meta303 = sandbox.readSyncMetaState(ss).metaMap.get('303');
      assert.strictEqual(meta303.replyStatus, RS.COMPLETED);
      assert.strictEqual(meta303.revision, '4');
      assert.strictEqual(meta303.status, '同期済');
      const auditRows = ss.getSheetByName(SH.AUDIT_LOG).getRange(2, 1, ss.getSheetByName(SH.AUDIT_LOG).getLastRow() - 1, 5).getValues();
      assert(auditRows.some((r) => r[1] === '303' && r[3] === '基準更新'), '303の基準更新が監査ログに記録されること');

      // HTTP 409（PUT時リビジョン不一致）で競合保留になること
      state.onUiAlert = null;
      ledger.getRange(6, 18).setValue('再編集メモ'); // 305(6行目)を再編集
      installMockKintoneDb(db, (url, options) => {
        if (String((options && options.method) || '').toLowerCase() === 'put') {
          return {
            getResponseCode: () => 409,
            getContentText: () => JSON.stringify({ code: 'GAIA_CO02', message: 'Conflict' }),
          };
        }
        return { getResponseCode: () => 200, getContentText: () => '{}' };
      });
      state.uiAlertResponse = 'YES';
      const res409 = sandbox.runLedgerSyncManual({ ss });
      assert.strictEqual(res409.syncedCount, 0);
      assert.strictEqual(res409.conflictCount, 4, '既存競合(302/304)＋HTTP 409チャンク(305/306)の計4件が競合保留になること');
      const meta305After409 = sandbox.readSyncMetaState(ss).metaMap.get('305');
      assert.strictEqual(meta305After409.status, '保留');
      assert(meta305After409.holdReason.includes('HTTP 409'), '305の保留理由にHTTP 409が記録されること');
    } finally {
      resetKintoneMockHandlers();
    }

    recordPass(
      '台帳同期③ 競合検知・送信直前再確認・$revision付与・両側同値変更の基準更新＆プレビュー非書込・HTTP 409',
      'kintone変更・両側変更・送信直前変更・HTTP 409はすべて保留となり、$revision単独変化には最新revision付与でPUT、両側同値変更はプレビュー非書込＆同期時基準更新となること'
    );
  }

  // ④ Auto-Recovery不使用・ロック排他＆確実解放・270秒安全中断＆再開カーソル(L2:M2・スクリプトプロパティ不変)
  {
    // (a) Auto-Recovery不使用: PUT が GAIA_FC01 / GAIA_FO01 を返しても項目除外再送や1件再送を一切行わないこと
    {
      const ss = new MockSpreadsheet();
      state.activeSpreadsheet = ss;
      const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
      ledger.getRange(2, 1, 2, 19).setValues([
        makeLedgerRow('401', { ourDept: '脳神経内科外科', ourDoctor: '田中淳', remarks: '更新A' }),
        makeLedgerRow('402', { ourDept: '脳神経内科外科', ourDoctor: '田中淳', remarks: '更新B' }),
      ]);
      const base = { ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' };
      const db = new Map([
        ['401', { revision: '1', ...base }],
        ['402', { revision: '1', ...base }],
      ]);
      seedBaselineRow(ss, '401', ledger.getName(), base, '1');
      seedBaselineRow(ss, '402', ledger.getName(), base, '1');

      let putCallCount = 0;
      installMockKintoneDb(db, (url, options) => {
        if (String((options && options.method) || '').toLowerCase() === 'put') {
          putCallCount++;
          return {
            getResponseCode: () => 400,
            getContentText: () =>
              JSON.stringify({ code: 'GAIA_FC01', message: '指定されたフィールド（備考・連絡事項）が見つかりません。' }),
          };
        }
        return { getResponseCode: () => 200, getContentText: () => '{}' };
      });
      try {
        state.uiAlertResponse = 'YES';
        const res = sandbox.runLedgerSyncManual({ ss });
        assert.strictEqual(putCallCount, 1, 'Auto-Recoveryによる項目除外再送や1件再送を行わずPUTは1回だけであること');
        assert.strictEqual(res.syncedCount, 0);
        assert.strictEqual(res.heldCount, 2, 'まとまり全体が保留になること');
      } finally {
        resetKintoneMockHandlers();
      }
    }

    // (b) スクリプトロック排他＆確実解放
    {
      const ss = new MockSpreadsheet();
      state.activeSpreadsheet = ss;
      const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
      ledger.getRange(2, 1, 1, 19).setValues([
        makeLedgerRow('411', { ourDept: '脳神経内科外科', ourDoctor: '田中淳' }),
      ]);
      const base = { ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' };
      const db = new Map([['411', { revision: '1', ...base }]]);
      seedBaselineRow(ss, '411', ledger.getName(), base, '1');
      installMockKintoneDb(db);
      try {
        // ロック取得不可時は何も送らず終了（YES後にロック取得を試行し、PUT送信ゼロで終了）
        state.lockBusy = true;
        state.lockTryCount = 0;
        state.lockReleaseCount = 0;
        state.httpRequests.length = 0;
        state.uiAlertResponse = 'YES';
        const busyRes = sandbox.runLedgerSyncManual({ ss });
        assert.strictEqual(busyRes.executed, false);
        assert.strictEqual(busyRes.reason, 'LOCK_BUSY');
        assert.strictEqual(state.lockTryCount, 1);
        assert.strictEqual(state.lockReleaseCount, 0);
        const busyPuts = state.httpRequests.filter(
          (r) => String((r.options && r.options.method) || '').toLowerCase() === 'put'
        );
        assert.strictEqual(busyPuts.length, 0, 'ロック取得失敗時はkintoneへ一切PUT送信しないこと');

        // キャンセル時はロックを取得せず、YES完了時は必ず1回取得・1回解放されること
        state.lockBusy = false;
        state.lockTryCount = 0;
        state.lockReleaseCount = 0;
        state.uiAlertResponse = 'NO';
        sandbox.runLedgerSyncManual({ ss });
        assert.strictEqual(state.lockTryCount, 0, 'キャンセル時はロックを取得しないこと');
        assert.strictEqual(state.lockReleaseCount, 0);

        state.uiAlertResponse = 'YES';
        sandbox.runLedgerSyncManual({ ss });
        assert.strictEqual(state.lockTryCount, 1);
        assert.strictEqual(state.lockReleaseCount, 1, '完了時もロックが確実に解放されること');
      } finally {
        resetKintoneMockHandlers();
      }
    }

    // (c) 270秒安全中断＆再開（カーソルは 🔒 同期メタ L2:M2 へ保存し、スクリプトプロパティは変更しない）
    {
      const ss = new MockSpreadsheet();
      state.activeSpreadsheet = ss;
      const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
      ledger.getRange(2, 1, 3, 19).setValues([
        makeLedgerRow('421', { ourDept: '脳神経内科外科', ourDoctor: '田中淳' }),
        makeLedgerRow('422', { ourDept: '脳神経内科外科', ourDoctor: '田中淳' }),
        makeLedgerRow('423', { ourDept: '脳神経内科外科', ourDoctor: '田中淳' }),
      ]);
      const base = { ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' };
      const db = new Map([
        ['421', { revision: '1', ...base }],
        ['422', { revision: '1', ...base }],
        ['423', { revision: '1', ...base }],
      ]);
      ['421', '422', '423'].forEach((id) => seedBaselineRow(ss, id, ledger.getName(), base, '1'));

      const propsBefore = JSON.stringify(state.props);
      let fakeNow = 1000000;
      installMockKintoneDb(db, (url, options, parsedPayload, map) => {
        if (String((options && options.method) || '').toLowerCase() === 'put') {
          // 1チャンク目送信時に経過時間を275秒進める
          fakeNow += 275 * 1000;
          const updated = parsedPayload.records.map((item) => {
            const cur = map.get(String(item.id));
            cur.ourDept = item.record[fc.OUR_DEPT].value;
            cur.ourDoctor = item.record[fc.OUR_DOCTOR].value;
            cur.revision = String(Number(cur.revision) + 1);
            return { id: String(item.id), revision: cur.revision };
          });
          return { getResponseCode: () => 200, getContentText: () => JSON.stringify({ records: updated }) };
        }
        return { getResponseCode: () => 200, getContentText: () => '{}' };
      });
      try {
        state.uiAlertResponse = 'YES';
        const run1 = sandbox.runLedgerSyncManual({
          ss,
          chunkSize: 2,
          timeBudgetMs: 270 * 1000,
          nowFn: () => fakeNow,
        });
        assert.strictEqual(run1.interrupted, true, '270秒超過で安全中断すること');
        assert.strictEqual(run1.syncedCount, 2, '1チャンク目の2件(421,422)が同期されること');
        assert.strictEqual(run1.remainingCount, 1, '残り1件(423)が残ること');
        assert.strictEqual(run1.resumeCursor, '422', '続きの位置422が保存されること');
        assert.strictEqual(sandbox.readSyncMetaState(ss).resumeAfterId, '422', '🔒 同期メタのL2へ再開カーソルが保存されること');
        assert.strictEqual(JSON.stringify(state.props), propsBefore, 'スクリプトプロパティは一切変更しないこと');

        // 再実行で続き（423）のみ処理されて完了し、カーソルがクリアされること
        fakeNow = 5000000;
        const run2 = sandbox.runLedgerSyncManual({
          ss,
          chunkSize: 2,
          timeBudgetMs: 270 * 1000,
          nowFn: () => fakeNow,
        });
        assert.strictEqual(run2.interrupted, false);
        assert.strictEqual(run2.syncedCount, 1, '残りの423のみ同期されること');
        assert.strictEqual(run2.remainingCount, 0);
        assert.strictEqual(sandbox.readSyncMetaState(ss).resumeAfterId, '', '完走後に再開カーソルがクリアされること');
        assert.strictEqual(db.get('423').ourDoctor, '田中淳');
      } finally {
        resetKintoneMockHandlers();
      }
    }

    recordPass(
      '台帳同期④ Auto-Recovery不使用・ロック排他＆確実解放・270秒安全中断＆再開カーソル(L2:M2・スクリプトプロパティ不変)',
      'PUTエラー時にAuto-Recovery除外再送を行わず、スクリプトロックの排他・解放が確実に行われ、270秒超過時は🔒 同期メタL2:M2へ途中保存して次実行で続きから完走すること'
    );
  }

  // ⑤ UNVERIFIED（通信エラー・5xx・応答解析失敗の非再送＆次回kintone再読取による自動確定/保留分岐）
  {
    ['NETWORK_ERROR', 'HTTP_500', 'INVALID_JSON'].forEach((errMode) => {
      const ss = new MockSpreadsheet();
      state.activeSpreadsheet = ss;
      const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
      // 501: 実はkintone側へ反映済みだった想定 → 次回同期で基準更新・同期済になる
      // 502: 実際にはkintone側へ未反映だった想定 → 次回同期で保留になり再送されない
      ledger.getRange(2, 1, 2, 19).setValues([
        makeLedgerRow('501', { ourDept: '脳神経内科外科', ourDoctor: '田中淳' }),
        makeLedgerRow('502', { ourDept: '脳神経内科外科', ourDoctor: '田中淳' }),
      ]);
      const base = { ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' };
      const db = new Map([
        ['501', { revision: '1', ...base }],
        ['502', { revision: '1', ...base }],
      ]);
      seedBaselineRow(ss, '501', ledger.getName(), base, '1');
      seedBaselineRow(ss, '502', ledger.getName(), base, '1');

      let putAttempts = 0;
      installMockKintoneDb(db, (url, options) => {
        if (String((options && options.method) || '').toLowerCase() === 'put') {
          putAttempts++;
          if (errMode === 'NETWORK_ERROR') throw new Error('Simulated timeout');
          if (errMode === 'HTTP_500') {
            return { getResponseCode: () => 500, getContentText: () => '{"code":"GAIA_SV01"}' };
          }
          return { getResponseCode: () => 200, getContentText: () => '<<<broken-json>>>' };
        }
        return { getResponseCode: () => 200, getContentText: () => '{}' };
      });
      try {
        state.uiAlertResponse = 'YES';
        const r1 = sandbox.runLedgerSyncManual({ ss });
        assert.strictEqual(putAttempts, 1, `${errMode}: 自動再送せず1回で止まること`);
        assert.strictEqual(r1.unverifiedCount, 2, `${errMode}: 2件がUNVERIFIED記録されること`);
        assert.strictEqual(sandbox.readSyncMetaState(ss).metaMap.get('501').status, 'UNVERIFIED');
        assert.strictEqual(sandbox.readSyncMetaState(ss).metaMap.get('502').status, 'UNVERIFIED');

        // 501だけ実際はkintoneへ反映済み（revision=2）だった状態にし、次回同期を実行
        db.get('501').ourDept = '脳神経内科外科';
        db.get('501').ourDoctor = '田中淳';
        db.get('501').revision = '2';
        installMockKintoneDb(db);
        state.httpRequests.length = 0;
        state.uiAlertResponse = 'YES';
        const r2 = sandbox.runLedgerSyncManual({ ss });
        const putAfter = state.httpRequests.filter((r) => String((r.options && r.options.method) || '').toLowerCase() === 'put');
        assert.strictEqual(putAfter.length, 0, `${errMode}: 次回同期でUNVERIFIEDを自動再送しないこと`);
        assert.strictEqual(r2.unverifiedResolvedCount, 1, `${errMode}: 一致した501が送信済確定・基準更新されること`);
        assert.strictEqual(r2.heldCount, 1, `${errMode}: 不一致の502が保留へ移行すること`);
        assert.strictEqual(sandbox.readSyncMetaState(ss).metaMap.get('501').status, '同期済');
        assert.strictEqual(sandbox.readSyncMetaState(ss).metaMap.get('501').revision, '2');
        assert.strictEqual(sandbox.readSyncMetaState(ss).metaMap.get('502').status, '保留');
      } finally {
        resetKintoneMockHandlers();
      }
    });

    recordPass(
      '台帳同期⑤ UNVERIFIED（通信エラー・5xx・応答解析失敗の非再送＆次回kintone再読取による自動確定/保留分岐）',
      '通信エラー・5xx・JSON解析失敗はいずれもUNVERIFIEDとして非再送記録され、次回同期でkintoneを読み直して一致なら基準更新・不一致なら保留となること'
    );
  }

  // ⑥ 基準作成（一致のみYES登録・不一致非登録＆プレビュー残存・NO/UI不可非登録・既存基準非上書き）＆並び替え・ID重複/不正・応答$revision欠如補完
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
    // 601: 基準未作成かつ一致 → YES で基準登録
    // 602: 基準未作成かつ不一致 → 未登録のままプレビューへ残す
    // 603: 既存基準あり → 上書きしない
    // 604: 同一IDが2行重複 → 要確認
    // abc: ID不正 → 要確認
    ledger.getRange(2, 1, 6, 19).setValues([
      makeLedgerRow('601', { ourDept: '内科', ourDoctor: '大江健介', remarks: '一致メモ' }),
      makeLedgerRow('602', { ourDept: '内科', ourDoctor: '田中淳', remarks: '不一致メモ' }),
      makeLedgerRow('603', { ourDept: '内科', ourDoctor: '大江健介', remarks: '既存基準保持' }),
      makeLedgerRow('604', { ourDept: '内科', ourDoctor: '大江健介' }),
      makeLedgerRow('604', { ourDept: '内科', ourDoctor: '村山賢一郎' }),
      makeLedgerRow('abc', { ourDept: '内科', ourDoctor: '大江健介' }),
    ]);

    const db = new Map([
      ['601', { revision: '7', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '一致メモ' }],
      ['602', { revision: '3', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: 'kintone側メモ' }],
      ['603', { revision: '5', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '旧基準メモ' }],
      ['604', { revision: '1', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' }],
    ]);
    seedBaselineRow(ss, '603', ledger.getName(), { ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '旧基準メモ' }, '5');

    installMockKintoneDb(db);
    try {
      // NO・UI不可では登録されないこと
      state.uiAlertResponse = 'NO';
      const noRes = sandbox.createLedgerSyncBaselineManual({ ss });
      assert.strictEqual(noRes.created, false);
      assert.strictEqual(sandbox.readSyncMetaState(ss).metaMap.has('601'), false, 'NO時は基準登録しないこと');

      state.uiUnavailable = true;
      try {
        const uiRes = sandbox.createLedgerSyncBaselineManual({ ss });
        assert.strictEqual(uiRes.created, false);
        assert.strictEqual(uiRes.reason, 'UI_UNAVAILABLE');
      } finally {
        state.uiUnavailable = false;
      }

      // YES で 601 のみ登録され、602 は未登録のままプレビューへ残り、603 は上書きされないこと
      state.uiAlertResponse = 'YES';
      const yesRes = sandbox.createLedgerSyncBaselineManual({ ss });
      assert.strictEqual(yesRes.created, true);
      assert.strictEqual(yesRes.createdCount, 1);
      assert.strictEqual(yesRes.mismatchCount, 1);
      const metaAfter = sandbox.readSyncMetaState(ss).metaMap;
      assert.strictEqual(metaAfter.get('601').revision, '7');
      assert.strictEqual(metaAfter.has('602'), false, '不一致行602は登録されないこと');
      assert.strictEqual(metaAfter.get('603').remarks, '旧基準メモ', '既存基準603は上書きされないこと');
      assert.strictEqual(metaAfter.has('604'), false, 'ID重複604は登録されないこと');

      const previewSheet = ss.getSheetByName(SH.SYNC_PREVIEW);
      const prevVals = previewSheet.getRange(2, 1, previewSheet.getLastRow() - 1, 6).getValues();
      assert(prevVals.some((r) => r[2] === '602' && r[4] === '基準未作成（不一致→要確認）'), '不一致行602がプレビューに残ること');
      assert(prevVals.filter((r) => r[2] === '604' && r[4].includes('要確認')).length === 2, 'ID重複604が要確認になること');
      assert(prevVals.some((r) => r[2] === 'abc' && r[4].includes('要確認')), 'ID不正abcが要確認になること');

      const auditSheet = ss.getSheetByName(SH.AUDIT_LOG);
      const auditVals = auditSheet.getRange(2, 1, auditSheet.getLastRow() - 1, 5).getValues();
      assert(auditVals.some((r) => r[1] === '601' && r[3] === '基準作成' && r[4] === '手動'), '601の基準作成が監査ログに記録されること');

      // 台帳の行順を並び替えても（601を2行目から4行目へ移動）A列IDで正しく対応し、PUT応答に$revisionが欠けても再取得で補完されること
      const row601Moved = makeLedgerRow('601', { ourDept: '脳神経内科外科', ourDoctor: '田中淳', remarks: '一致メモ' });
      const row602Moved = makeLedgerRow('602', { ourDept: '内科', ourDoctor: '田中淳', remarks: '不一致メモ' });
      ledger.getRange(2, 1, 2, 19).setValues([row602Moved, row601Moved]); // 601が3行目へ移動
      installMockKintoneDb(db, (url, options, parsedPayload, map) => {
        if (String((options && options.method) || '').toLowerCase() === 'put') {
          parsedPayload.records.forEach((item) => {
            const cur = map.get(String(item.id));
            if (item.record[fc.OUR_DEPT]) cur.ourDept = item.record[fc.OUR_DEPT].value;
            if (item.record[fc.OUR_DOCTOR]) cur.ourDoctor = item.record[fc.OUR_DOCTOR].value;
            if (item.record[fc.REMARKS]) cur.remarks = item.record[fc.REMARKS].value;
            cur.revision = '8';
          });
          // 意図的に revision を含めない応答を返して GET 再取得補完を検証
          return { getResponseCode: () => 200, getContentText: () => JSON.stringify({ records: [{ id: '601' }] }) };
        }
        return { getResponseCode: () => 200, getContentText: () => '{}' };
      });
      state.uiAlertResponse = 'YES';
      const syncMoved = sandbox.runLedgerSyncManual({ ss });
      assert.strictEqual(syncMoved.syncedCount, 2, '行順入替後もA列IDで601および既存基準変更行603の計2件が正しく同期されること');
      assert.strictEqual(db.get('601').ourDoctor, '田中淳', '3行目へ移動した601の担当医師がkintoneへ反映されること');
      assert.strictEqual(db.get('603').remarks, '既存基準保持', '既存基準の603も正常同期されること');
      assert.strictEqual(sandbox.readSyncMetaState(ss).metaMap.get('601').revision, '8', '応答に$revision欠如時も再取得でrevision=8が補完されること');
    } finally {
      resetKintoneMockHandlers();
    }

    recordPass(
      '台帳同期⑥ 基準作成（一致のみYES登録・不一致非登録＆プレビュー残存・NO/UI不可非登録・既存基準非上書き）＆並び替え・ID重複/不正',
      '一致行のみYESで基準登録＋監査ログ記録され、不一致・NO・UI不可・ID重複/不正は安全に保護され、台帳行順が変わってもA列IDで正確に同期されること'
    );
  }

  // ⑦ 監査ログ・プレビューの値非記載＆プレビュー非書込・非表示メタ・保留A列薄黄色/メモ付与＆解消時復元＆既存メモ/背景保護
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
    const secretDoctor = '村山賢一郎';
    const secretRemarks = 'ダミー秘匿備考XYZ999';
    const secretPatient = 'ダミー秘匿患者ZZZ';
    // 701: A列クリーン・kintone側変更で保留 → 薄黄色＋理由メモ付与 → 解消後に元へ戻る
    // 702: A列に既存のユーザーメモあり・kintone側変更で保留 → 既存メモを上書きしない
    // 703: A列に既存のユーザー背景色あり・kintone側変更で保留 → 既存背景色を上書きしない
    ledger.getRange(2, 1, 3, 19).setValues([
      makeLedgerRow('701', { patientName: secretPatient, ourDept: '内科', ourDoctor: '大江健介', remarks: secretRemarks }),
      makeLedgerRow('702', { patientName: 'ダミー既存メモ患者', ourDept: '内科', ourDoctor: '大江健介', remarks: secretRemarks }),
      makeLedgerRow('703', { patientName: 'ダミー既存背景患者', ourDept: '内科', ourDoctor: '大江健介', remarks: secretRemarks }),
    ]);
    ledger.getRange(3, 1).setNote('職員の手書きメモ702');
    ledger.getRange(4, 1).setBackground('#D9EAD3');

    const base = { ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: secretRemarks };
    const db = new Map([
      ['701', { revision: '2', ourDept: '内科', ourDoctor: secretDoctor, replyStatus: RS.UNCREATED, remarks: secretRemarks }],
      ['702', { revision: '2', ourDept: '内科', ourDoctor: secretDoctor, replyStatus: RS.UNCREATED, remarks: secretRemarks }],
      ['703', { revision: '2', ourDept: '内科', ourDoctor: secretDoctor, replyStatus: RS.UNCREATED, remarks: secretRemarks }],
    ]);
    ['701', '702', '703'].forEach((id) => seedBaselineRow(ss, id, ledger.getName(), base, '1'));

    installMockKintoneDb(db);
    try {
      state.logs.length = 0;
      state.uiAlerts = [];
      ss.toasts.length = 0;
      state.uiAlertResponse = 'OK';
      sandbox.previewLedgerSyncManual({ ss });
      assert.strictEqual(ss.getSheetByName(SH.SYNC_META).isSheetHidden(), true, '🔒 同期メタが非表示であること');

      state.uiAlertResponse = 'YES';
      sandbox.runLedgerSyncManual({ ss });

      // 701: 薄黄色＆[台帳同期保留]メモが付与されていること
      assert.strictEqual(ledger.getRange(2, 1).getBackground(), '#FFF2CC', '保留行701のA列に薄黄色が付くこと');
      assert(ledger.getRange(2, 1).getNote().startsWith('[台帳同期保留] '), '保留行701のA列に理由メモが付くこと');
      // 702: 既存ユーザーメモが上書きされていないこと
      assert.strictEqual(ledger.getRange(3, 1).getNote(), '職員の手書きメモ702', '既存メモがあるA列を上書きしないこと');
      assert.strictEqual(ledger.getRange(3, 1).getBackground(), '', '既存メモがあるA列の背景色を変えないこと');
      // 703: 既存ユーザー背景色が上書きされていないこと
      assert.strictEqual(ledger.getRange(4, 1).getBackground(), '#D9EAD3', '既存背景色があるA列を上書きしないこと');
      assert.strictEqual(ledger.getRange(4, 1).getNote(), '', '既存背景色があるA列へメモを上書きしないこと');

      // プレビュー・監査ログ・A列メモ・ログ・alert・toast に値・PHIが一切出ないこと
      const previewText = JSON.stringify(ss.getSheetByName(SH.SYNC_PREVIEW).getRange(1, 1, ss.getSheetByName(SH.SYNC_PREVIEW).getLastRow(), 6).getValues());
      const auditText = JSON.stringify(ss.getSheetByName(SH.AUDIT_LOG).getRange(1, 1, ss.getSheetByName(SH.AUDIT_LOG).getLastRow(), 5).getValues());
      const allSurfaces = [
        previewText,
        auditText,
        ledger.getRange(2, 1).getNote(),
        ...state.logs,
        ...state.uiAlerts.map((a) => a.prompt),
        ...ss.toasts.map((t) => t.msg),
      ].join('\n');
      [secretDoctor, secretRemarks, secretPatient, '大江健介'].forEach((val) => {
        assert(!allSurfaces.includes(val), `プレビュー・監査ログ・メモ・通知に値「${val}」が含まれないこと`);
      });

      // 保留解消（701・702・703とも台帳側をkintone側と一致させる）→ 701だけ同期付与の薄黄色/メモが元に戻り、702/703の既存装飾はそのまま維持
      ledger.getRange(2, 13).setValue(secretDoctor);
      ledger.getRange(3, 13).setValue(secretDoctor);
      ledger.getRange(4, 13).setValue(secretDoctor);
      state.uiAlertResponse = 'YES';
      sandbox.runLedgerSyncManual({ ss });
      assert.strictEqual(ledger.getRange(2, 1).getNote(), '', '保留解消で同期付与メモがクリアされること');
      assert.strictEqual(ledger.getRange(2, 1).getBackground(), '', '保留解消で同期付与の薄黄色がクリアされること');
      assert.strictEqual(ledger.getRange(3, 1).getNote(), '職員の手書きメモ702', '保留解消時も既存ユーザーメモを消さないこと');
      assert.strictEqual(ledger.getRange(4, 1).getBackground(), '#D9EAD3', '保留解消時も既存ユーザー背景色を消さないこと');
    } finally {
      resetKintoneMockHandlers();
    }

    recordPass(
      '台帳同期⑦ 監査ログ・プレビューの値非記載・非表示メタ・保留A列薄黄色/メモ付与＆解消時復元＆既存メモ/背景保護',
      'プレビュー・監査ログ・A列メモ・通知に値やPHIが一切出力されず、🔒 同期メタは非表示で、保留時A列警告が既存メモ/背景を保護しつつ解消時に同期付与分だけ復元されること'
    );
  }

  // ⑧ 項目定義チェック（一致/不一致・403権限不足非停止・レコード非読取）・過去移行除外・ヘルスチェック不変・メニュー＆マニュアル＆appsscript不変
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    sandbox.setupAllSheets();

    // (a) 項目定義チェック: 一致/不一致表示・レコード非読取
    const mockProps = {
      [fc.OUR_DEPT]: { type: 'DROP_DOWN', options: Object.fromEntries(santeConfig.KINTONE.OUR_DEPT_OPTIONS.map((v) => [v, { label: v }])) },
      [fc.OUR_DOCTOR]: { type: 'DROP_DOWN', options: { 溝上泰一朗: { label: '溝上泰一朗' } } }, // 意図的に不足させる
      [fc.REPLY_STATUS]: { type: 'DROP_DOWN', options: { 未作成: {}, '作成・送付完了': {}, '返書不要（医師判断）': {}, 対象外: {} } },
      [fc.REMARKS]: { type: 'MULTI_LINE_TEXT' },
      [fc.VISIT_DATE]: { type: 'DATE' },
      [fc.PATIENT_ID]: { type: 'SINGLE_LINE_TEXT' },
      [fc.PATIENT_NAME]: { type: 'SINGLE_LINE_TEXT' },
      [fc.PHASE]: { type: 'DROP_DOWN', options: Object.fromEntries(Object.values(santeConfig.PHASES).map((v) => [v, { label: v }])) },
      [fc.DIRECTION]: { type: 'DROP_DOWN', options: Object.fromEntries(Object.values(santeConfig.PHASES).map((v) => [v, { label: v }])) },
      [fc.VISIT_TYPE]: { type: 'DROP_DOWN', options: { 外来: {}, 入院: {}, 検査: {} } },
      [fc.LOOKUP_KEY]: { type: 'SINGLE_LINE_TEXT' },
      [fc.FACILITY_NAME]: { type: 'SINGLE_LINE_TEXT' },
      [fc.FACILITY_DEPT]: { type: 'SINGLE_LINE_TEXT' },
      [fc.REFERRAL_DEPT]: { type: 'DROP_DOWN', options: Object.fromEntries(santeConfig.KINTONE.REFERRAL_DEPT_OPTIONS.map((v) => [v, { label: v }])) },
      [fc.FACILITY_DOCTOR]: { type: 'SINGLE_LINE_TEXT' },
      [fc.REPLY_DATE]: { type: 'DATE' },
      [fc.FIRST_REPORT_URL]: { type: 'LINK' },
      [fc.FAX_STATUS]: { type: 'DROP_DOWN', options: { 未送信: {}, 送信完了: {}, 不要: {} } },
    };
    state.kintoneFormFieldsHandler = () => ({
      getResponseCode: () => 200,
      getContentText: () => JSON.stringify({ properties: mockProps, revision: '10' }),
    });
    try {
      state.httpRequests.length = 0;
      state.uiAlerts = [];
      state.uiAlertResponse = 'OK';
      const checkOk = sandbox.checkKintoneFormFieldsManual({ ss });
      assert.strictEqual(checkOk.ok, true);
      assert.strictEqual(checkOk.matchedCount, 17);
      assert.strictEqual(checkOk.mismatchedCount, 1);
      assert(checkOk.reportText.includes(fc.OUR_DOCTOR) && checkOk.reportText.includes('編集権限は最初の手動同期で確かめてください'));
      assert(
        state.httpRequests.every((r) => r.url.includes('/k/v1/app/form/fields.json')),
        '項目定義チェックはレコード取得(/k/v1/records.json)を一切呼ばないこと'
      );

      // (b) 403 権限不足時に例外停止せず案内表示すること
      state.kintoneFormFieldsHandler = () => ({
        getResponseCode: () => 403,
        getContentText: () => JSON.stringify({ code: 'CB_NO02', message: 'No privilege' }),
      });
      state.uiAlerts = [];
      const check403 = sandbox.checkKintoneFormFieldsManual({ ss });
      assert.strictEqual(check403.ok, false);
      assert.strictEqual(check403.permissionDenied, true);
      assert(check403.reportText.includes('項目定義を読む権限がない可能性があります'));
      assert(check403.reportText.includes('編集権限は最初の手動同期で確かめてください'));
    } finally {
      resetKintoneMockHandlers();
    }

    // (c) 3つの新シート: A1:D5に「来院日」なし・過去データ移行除外（汚染時も除外）・ヘルスチェック不変
    const metaSheet = sandbox.getOrCreateSyncMetaSheet(ss);
    const prevSheet = sandbox.writeSyncPreviewSheet(ss, []);
    sandbox.appendSyncAuditLogRows(ss, [{ timestamp: '2026-10-01 09:00:00', recordId: '1', fieldCodes: fc.OUR_DOCTOR, operation: '基準作成', method: '手動' }]);
    const auditSheet = ss.getSheetByName(SH.AUDIT_LOG);
    [metaSheet, prevSheet, auditSheet].forEach((sh) => {
      assert.strictEqual(sandbox.isExcludedFromPastMigration(sh.getName()), true, `${sh.getName()}が過去移行除外対象であること`);
      const top = sh.getRange(1, 1, 5, 4).getValues();
      top.forEach((row) => row.forEach((v) => assert(!String(v || '').includes('来院日'), `${sh.getName()}のA1:D5に来院日がないこと`)));
    });

    // ヘルスチェック: 3新シートがあってもなくても同一の ✅ 正常（全項目クリア）であること
    const savedProps = { ...state.props };
    const savedTriggers = (state.triggers || []).slice();
    try {
      state.props = {
        KINTONE_DOMAIN: 'dummy-clinic.cybozu.com',
        KINTONE_APP_ID: '195',
        KINTONE_MASTER_APP_ID: '175',
        KINTONE_API_TOKEN: 'dummy-token-195',
        KINTONE_API_TOKEN_MASTER: 'dummy-token-175',
        REPORT_TEMPLATE_DOC_ID: 'dummy-tpl-001',
        REPORT_OUTPUT_FOLDER_ID: 'dummy-folder-001',
        SLACK_WEBHOOK_URL: 'https://hooks.slack.com/services/T000/B000/DUMMY',
        LW_CLIENT_ID: 'dummy-lw-id',
        LW_CLIENT_SECRET: 'dummy-lw-sec',
        LW_SERVICE_ACCOUNT: 'dummy@example.com',
        LW_PRIVATE_KEY: 'dummy-key',
        LW_BOT_ID: '12345',
        LW_REMINDER_TARGET_ID: 'dummy-channel',
      };
      state.triggers = [
        { getHandlerFunction: () => 'runScheduledFacilityMasterSync' },
        { getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
        { getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
      ];
      const ssHealth = new MockSpreadsheet();
      state.activeSpreadsheet = ssHealth;
      sandbox.setupAllSheets();
      const hcBefore = sandbox.runSystemHealthCheck(ssHealth);
      assert.strictEqual(hcBefore.ok, true);
      assert(hcBefore.reportText.includes('✅ 正常（全項目クリア）'));

      sandbox.getOrCreateSyncMetaSheet(ssHealth);
      sandbox.writeSyncPreviewSheet(ssHealth, []);
      sandbox.appendSyncAuditLogRows(ssHealth, [{ timestamp: '2026-10-01 09:00:00', recordId: '1', fieldCodes: fc.OUR_DOCTOR, operation: '基準作成', method: '手動' }]);
      const hcAfter = sandbox.runSystemHealthCheck(ssHealth);
      assert.strictEqual(hcAfter.ok, true);
      assert.strictEqual(hcAfter.reportText, hcBefore.reportText, '新3シート追加後もヘルスチェック結果が完全一致すること');
    } finally {
      state.props = savedProps;
      state.triggers = savedTriggers;
    }

    // (d) onOpen 新サブメニュー4項目順厳密一致＆マニュアル新章記載確認
    state.menuEntries = [];
    state.menuItems = [];
    state.subMenus = [];
    sandbox.onOpen();
    assert.deepStrictEqual(
      state.menuEntries.filter((e) => e.menu === '🔄 台帳→kintone同期'),
      [
        { menu: '🔄 台帳→kintone同期', kind: 'item', label: '🔍 kintone項目定義チェック（読み取り専用）', fnName: 'checkKintoneFormFieldsManual' },
        { menu: '🔄 台帳→kintone同期', kind: 'item', label: '👀 台帳→kintone差分プレビュー（書き込みなし）', fnName: 'previewLedgerSyncManual' },
        { menu: '🔄 台帳→kintone同期', kind: 'item', label: '📌 同期の基準を作成（一致した行のみ）', fnName: 'createLedgerSyncBaselineManual' },
        { menu: '🔄 台帳→kintone同期', kind: 'item', label: '🔄 台帳の修正をkintoneへ同期（担当医・返書ステータス・備考）', fnName: 'runLedgerSyncManual' },
        { menu: '🔄 台帳→kintone同期', kind: 'item', label: '🌙 夜間自動同期をON（毎日1時台）', fnName: 'enableLedgerSyncNightlyTriggerMenu' },
        { menu: '🔄 台帳→kintone同期', kind: 'item', label: '🌙 夜間自動同期をOFF', fnName: 'disableLedgerSyncNightlyTriggerMenu' },
      ],
      '新サブメニュー「🔄 台帳→kintone同期」の既存4項目＋末尾2項目と順序・関数名が完全一致すること'
    );
    const manualText = ss
      .getSheetByName(SH.MANUAL)
      .getRange(1, 1, ss.getSheetByName(SH.MANUAL).getLastRow(), 2)
      .getValues()
      .map((r) => `${r[0]}\t${r[1]}`)
      .join('\n');
    [
      'c0516aa',
      'C・D・E・G・H・I・J・K・O・Q列',
      '作成・送付完了',
      '薄黄色',
      '夜間の自動実行',
      '非表示の管理用シート',
      '表示・共有しないでください',
    ].forEach((kw) => assert(manualText.includes(kw), `マニュアルに必須記載「${kw}」が含まれること`));

    recordPass(
      '台帳同期⑧ 項目定義チェック（一致/不一致・403非停止・レコード非読取）・過去移行除外・ヘルスチェック不変・新メニュー＆マニュアル一致',
      '項目定義チェックがレコードを読まず403も安全案内し、新3シートはA1:D5来院日不在＆過去移行除外＆ヘルスチェック不変で、新サブメニュー4項目とマニュアル記載が完全一致すること'
    );
  }

  // ⑨ UNVERIFIED由来の保留が3回目・4回目の手動同期でも送信されず、4項目一致で基準更新＋保留解消後に通常同期へ戻ること
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
    // 初期状態: 基準・kintone は「内科 / 大江健介」、台帳を「脳神経内科外科 / 田中淳」へ修正
    ledger.getRange(2, 1, 1, 19).setValues([
      makeLedgerRow('901', { ourDept: '脳神経内科外科', ourDoctor: '田中淳', remarks: '初回修正メモ' }),
    ]);
    const base = { ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' };
    const db = new Map([['901', { revision: '1', ...base }]]);
    seedBaselineRow(ss, '901', ledger.getName(), base, '1');

    // 1回目: PUT が 500 を返す → UNVERIFIED
    let putCount = 0;
    installMockKintoneDb(db, (url, options) => {
      if (String((options && options.method) || '').toLowerCase() === 'put') {
        putCount++;
        return { getResponseCode: () => 500, getContentText: () => '{"code":"GAIA_SV01"}' };
      }
      return { getResponseCode: () => 200, getContentText: () => '{}' };
    });
    try {
      state.uiAlertResponse = 'YES';
      const r1 = sandbox.runLedgerSyncManual({ ss });
      assert.strictEqual(putCount, 1, '1回目同期でPUTが1回試行されること');
      assert.strictEqual(r1.unverifiedCount, 1, '5xx応答でUNVERIFIEDが1件記録されること');
      assert.strictEqual(sandbox.readSyncMetaState(ss).metaMap.get('901').status, 'UNVERIFIED');

      // 2回目: kintone を読み直し台帳と不一致 → UNVERIFIED由来の保留へ移行（PUT=0）
      installMockKintoneDb(db);
      state.httpRequests.length = 0;
      state.uiAlertResponse = 'YES';
      const r2 = sandbox.runLedgerSyncManual({ ss });
      const puts2 = state.httpRequests.filter((r) => String((r.options && r.options.method) || '').toLowerCase() === 'put');
      assert.strictEqual(puts2.length, 0, '2回目同期でPUTが0件であること');
      assert.strictEqual(r2.heldCount, 1);
      const metaAfter2 = sandbox.readSyncMetaState(ss).metaMap.get('901');
      assert.strictEqual(metaAfter2.status, '保留');
      assert.strictEqual(metaAfter2.holdReason, '送信結果未確認（要確認）');

      // プレビュー確認: 送信予定ではなく保留分類（ルール保留）として表示されること
      state.uiAlertResponse = 'OK';
      const prevHeld = sandbox.previewLedgerSyncManual({ ss });
      assert.strictEqual(prevHeld.counts['送信予定'], 0, 'UNVERIFIED由来保留行がプレビューで送信予定にならないこと');
      assert.strictEqual(prevHeld.counts['ルール保留（要確認）'], 1, 'UNVERIFIED由来保留行がプレビューでルール保留になること');
      const prevSh = ss.getSheetByName(SH.SYNC_PREVIEW);
      const prevRow2 = prevSh.getRange(2, 1, 1, 6).getValues()[0];
      assert.strictEqual(prevRow2[4], 'ルール保留（要確認）');
      assert.strictEqual(prevRow2[5], '送信結果未確認（要確認）');

      // 3回目手動同期: PUT=0 のまま保留維持
      state.httpRequests.length = 0;
      state.uiAlertResponse = 'YES';
      const r3 = sandbox.runLedgerSyncManual({ ss });
      const puts3 = state.httpRequests.filter((r) => String((r.options && r.options.method) || '').toLowerCase() === 'put');
      assert.strictEqual(puts3.length, 0, '3回目同期でもPUTが0件のままであること');
      assert.strictEqual(r3.syncedCount, 0);
      assert.strictEqual(sandbox.readSyncMetaState(ss).metaMap.get('901').status, '保留');
      assert.strictEqual(sandbox.readSyncMetaState(ss).metaMap.get('901').holdReason, '送信結果未確認（要確認）');

      // 4回目手動同期（台帳を別の不一致値に変えても同様）: PUT=0 のまま保留維持
      ledger.getRange(2, 18).setValue('別の不一致メモ');
      state.httpRequests.length = 0;
      state.uiAlertResponse = 'YES';
      const r4 = sandbox.runLedgerSyncManual({ ss });
      const puts4 = state.httpRequests.filter((r) => String((r.options && r.options.method) || '').toLowerCase() === 'put');
      assert.strictEqual(puts4.length, 0, '4回目同期でもPUTが0件のままであること');
      assert.strictEqual(r4.syncedCount, 0);
      assert.strictEqual(sandbox.readSyncMetaState(ss).metaMap.get('901').status, '保留');
      assert.strictEqual(sandbox.readSyncMetaState(ss).metaMap.get('901').holdReason, '送信結果未確認（要確認）');

      // 人が確認し、台帳を kintone と同じ値へそろえる
      ledger.getRange(2, 12).setValue('内科');
      ledger.getRange(2, 13).setValue('大江健介');
      ledger.getRange(2, 18).setValue('');

      // プレビューでは基準更新の候補になり、メタ・監査ログには書き込まないこと
      const auditCountBeforePrev = ss.getSheetByName(SH.AUDIT_LOG).getLastRow();
      state.uiAlertResponse = 'OK';
      const prevAligned = sandbox.previewLedgerSyncManual({ ss });
      assert.strictEqual(prevAligned.counts['基準更新の候補'], 1, '4項目一致後にプレビューで基準更新の候補になること');
      assert.strictEqual(prevAligned.counts['送信予定'], 0);
      assert.strictEqual(sandbox.readSyncMetaState(ss).metaMap.get('901').status, '保留', 'プレビューでは保留を書き換えないこと');
      assert.strictEqual(ss.getSheetByName(SH.AUDIT_LOG).getLastRow(), auditCountBeforePrev, 'プレビューでは監査ログに書かないこと');

      // 5回目手動同期: PUT=0 で基準更新＋保留解消 → 同期済＆A列警告解除
      state.httpRequests.length = 0;
      state.uiAlertResponse = 'YES';
      const r5 = sandbox.runLedgerSyncManual({ ss });
      const puts5 = state.httpRequests.filter((r) => String((r.options && r.options.method) || '').toLowerCase() === 'put');
      assert.strictEqual(puts5.length, 0, '保留解消時はPUTを送らず基準更新のみ行うこと');
      assert.strictEqual(r5.baselineUpdatedCount, 1);
      const metaAfter5 = sandbox.readSyncMetaState(ss).metaMap.get('901');
      assert.strictEqual(metaAfter5.status, '同期済', '4項目一致後の同期で同期済へ復帰すること');
      assert.strictEqual(metaAfter5.holdReason, '');
      assert.strictEqual(ledger.getRange(2, 1).getNote(), '', '保留解消でA列メモがクリアされること');
      const auditOps = ss
        .getSheetByName(SH.AUDIT_LOG)
        .getRange(2, 1, ss.getSheetByName(SH.AUDIT_LOG).getLastRow() - 1, 5)
        .getValues()
        .map((r) => r[3]);
      assert(auditOps.includes('基準更新'), '監査ログに「基準更新」が記録されること');
      assert(auditOps.includes('保留解消'), '監査ログに「保留解消」が記録されること');

      // 保留解消後、改めて台帳側だけを変更すると通常どおり送信予定になりPUT送信できること
      ledger.getRange(2, 12).setValue('整形外科');
      ledger.getRange(2, 13).setValue('矢野勝巳');
      state.uiAlertResponse = 'OK';
      const prevNext = sandbox.previewLedgerSyncManual({ ss });
      assert.strictEqual(prevNext.counts['送信予定'], 1, '保留解消後の台帳側変更が通常どおり送信予定になること');

      state.httpRequests.length = 0;
      state.uiAlertResponse = 'YES';
      const r6 = sandbox.runLedgerSyncManual({ ss });
      const puts6 = state.httpRequests.filter((r) => String((r.options && r.options.method) || '').toLowerCase() === 'put');
      assert.strictEqual(puts6.length, 1, '保留解消後の台帳側変更が通常どおりPUT送信されること');
      assert.strictEqual(r6.syncedCount, 1);
      assert.strictEqual(db.get('901').ourDoctor, '矢野勝巳');
      assert.strictEqual(sandbox.readSyncMetaState(ss).metaMap.get('901').status, '同期済');

      // マニュアル本文にも送信結果未確認保留の説明が追記されていること
      sandbox.setupManualSheet(ss);
      const manualAllText = ss
        .getSheetByName(SH.MANUAL)
        .getRange(1, 1, ss.getSheetByName(SH.MANUAL).getLastRow(), 2)
        .getValues()
        .map((r) => `${r[0]}\t${r[1]}`)
        .join('\n');
      assert(
        manualAllText.includes('送信結果未確認（UNVERIFIED）から保留になった行は、台帳と kintone の L・M・N・R を同じ値にそろえて基準を作り直すまで送られません'),
        'マニュアルに送信結果未確認保留の解除条件が記載されていること'
      );
    } finally {
      resetKintoneMockHandlers();
    }

    recordPass(
      '台帳同期⑨ UNVERIFIED由来保留の永続抑止（3回目・4回目PUTゼロ）＆4項目一致による保留解消→通常同期復帰',
      'UNVERIFIED→保留の行がプレビューで保留分類となり3回目・4回目の手動同期でもPUT 0件を維持し、台帳とkintoneを4項目一致させた後に基準更新＋保留解消で同期済へ戻り、その後の変更が通常同期できること'
    );
  }

  // ⑩ 基準作成のスクリプトロック排他＆確実解放・項目定義チェックのSANTE_CONFIG.PHASES(6分類)動的比較
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
    ledger.getRange(2, 1, 1, 19).setValues([
      makeLedgerRow('951', { ourDept: '内科', ourDoctor: '大江健介', remarks: '一致メモ' }),
    ]);
    const db = new Map([
      ['951', { revision: '1', ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '一致メモ' }],
    ]);
    installMockKintoneDb(db);
    try {
      // (a) 基準作成: ロック取得不可時は何も書かず・PUTもせず終了すること
      state.lockBusy = true;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      state.httpRequests.length = 0;
      state.uiAlertResponse = 'YES';
      const busyRes = sandbox.createLedgerSyncBaselineManual({ ss });
      assert.strictEqual(busyRes.created, false);
      assert.strictEqual(busyRes.reason, 'LOCK_BUSY', '基準作成でロック取得不可時はLOCK_BUSYで終了すること');
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 0);
      assert.strictEqual(
        state.httpRequests.filter((r) => String((r.options && r.options.method) || '').toLowerCase() === 'put').length,
        0,
        'ロック取得不可時はkintoneへ書き込まないこと'
      );
      assert.strictEqual(ss.getSheetByName(SH.SYNC_META), null, 'ロック取得不可時は同期メタを作成・書込しないこと');

      // (b) 基準作成: NO時はロックを取らず、YES完了時は finally で必ず解放されること
      state.lockBusy = false;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      state.uiAlertResponse = 'NO';
      const cancelRes = sandbox.createLedgerSyncBaselineManual({ ss });
      assert.strictEqual(cancelRes.reason, 'CANCELLED');
      assert.strictEqual(state.lockTryCount, 0, 'キャンセル終了時はロックを取得しないこと');
      assert.strictEqual(state.lockReleaseCount, 0);

      state.uiAlertResponse = 'YES';
      const okRes = sandbox.createLedgerSyncBaselineManual({ ss });
      assert.strictEqual(okRes.created, true);
      assert.strictEqual(okRes.createdCount, 1);
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 1, '正常完了時もfinallyでロック解放されること');
    } finally {
      state.lockBusy = false;
      resetKintoneMockHandlers();
    }

    // (c) 項目定義チェック: PHASE / DIRECTION が SANTE_CONFIG.PHASES（6分類）から動的生成され、旧4択しかないkintoneでは不足2選択肢を検知すること
    const oldFourPhaseOpts = {
      '前方（紹介・受入）': {},
      '後方（逆紹介・送出）': {},
      '返書（経過・結果報告）': {},
      'その他（介護連携・対診）': {},
    };
    const mockPropsFourPhase = {
      [fc.OUR_DEPT]: { type: 'DROP_DOWN', options: Object.fromEntries(santeConfig.KINTONE.OUR_DEPT_OPTIONS.map((v) => [v, { label: v }])) },
      [fc.OUR_DOCTOR]: { type: 'DROP_DOWN', options: Object.fromEntries(santeConfig.KINTONE.OUR_DOCTOR_OPTIONS.map((v) => [v, { label: v }])) },
      [fc.REPLY_STATUS]: { type: 'DROP_DOWN', options: Object.fromEntries(Object.values(RS).map((v) => [v, { label: v }])) },
      [fc.REMARKS]: { type: 'MULTI_LINE_TEXT' },
      [fc.VISIT_DATE]: { type: 'DATE' },
      [fc.PATIENT_ID]: { type: 'SINGLE_LINE_TEXT' },
      [fc.PATIENT_NAME]: { type: 'SINGLE_LINE_TEXT' },
      [fc.PHASE]: { type: 'DROP_DOWN', options: oldFourPhaseOpts },
      [fc.DIRECTION]: { type: 'DROP_DOWN', options: oldFourPhaseOpts },
      [fc.VISIT_TYPE]: { type: 'DROP_DOWN', options: Object.fromEntries(Object.values(santeConfig.VISIT_TYPES).map((v) => [v, { label: v }])) },
      [fc.LOOKUP_KEY]: { type: 'SINGLE_LINE_TEXT' },
      [fc.FACILITY_NAME]: { type: 'SINGLE_LINE_TEXT' },
      [fc.FACILITY_DEPT]: { type: 'SINGLE_LINE_TEXT' },
      [fc.REFERRAL_DEPT]: { type: 'DROP_DOWN', options: Object.fromEntries(santeConfig.KINTONE.REFERRAL_DEPT_OPTIONS.map((v) => [v, { label: v }])) },
      [fc.FACILITY_DOCTOR]: { type: 'SINGLE_LINE_TEXT' },
      [fc.REPLY_DATE]: { type: 'DATE' },
      [fc.FIRST_REPORT_URL]: { type: 'LINK' },
      [fc.FAX_STATUS]: { type: 'DROP_DOWN', options: Object.fromEntries(Object.values(santeConfig.FAX_STATUS).map((v) => [v, { label: v }])) },
    };
    state.kintoneFormFieldsHandler = () => ({
      getResponseCode: () => 200,
      getContentText: () => JSON.stringify({ properties: mockPropsFourPhase, revision: '11' }),
    });
    try {
      state.uiAlertResponse = 'OK';
      const checkRes = sandbox.checkKintoneFormFieldsManual({ ss });
      assert.strictEqual(checkRes.ok, true);
      assert.strictEqual(checkRes.matchedCount, 16, 'PHASE・DIRECTIONの2項目が6分類との差分で不一致になること');
      assert.strictEqual(checkRes.mismatchedCount, 2);
      const phaseDetail = checkRes.details.find((d) => d.fieldCode === fc.PHASE);
      const dirDetail = checkRes.details.find((d) => d.fieldCode === fc.DIRECTION);
      assert(phaseDetail && !phaseDetail.matched && phaseDetail.summary.includes('報告書・お手紙') && phaseDetail.summary.includes('教示依頼（照会）'));
      assert(dirDetail && !dirDetail.matched && dirDetail.summary.includes('報告書・お手紙') && dirDetail.summary.includes('教示依頼（照会）'));
    } finally {
      resetKintoneMockHandlers();
    }

    recordPass(
      '台帳同期⑩ 基準作成のスクリプトロック排他＆確実解放・項目定義チェックのSANTE_CONFIG.PHASES(6分類)動的比較',
      'createLedgerSyncBaselineManualがロック取得不可時に基準を書かず解放保証し、checkKintoneFormFieldsManualがSANTE_CONFIG.PHASES(6分類)から想定選択肢を動的生成して旧4択との差分を検知すること'
    );
  }

  // ============================================================================
  // 4.8 台帳→kintone 夜間自動同期トリガー（毎日1時台・件数上限・ON/OFF・通知・ヘルスチェック）
  // ============================================================================

  // ① ON/OFF・重複防止・非YES/UI不可保護・既存トリガー温存・onOpen/setupAllSheets非登録
  {
    const savedTriggers = (state.triggers || []).slice();
    try {
      const ss = new MockSpreadsheet();
      state.activeSpreadsheet = ss;
      state.triggers = [
        { handlerFunction: 'runScheduledFacilityMasterSync', getHandlerFunction: () => 'runScheduledFacilityMasterSync' },
        { handlerFunction: 'runScheduledUnrepliedReminder', getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
        { handlerFunction: 'runScheduledUnrepliedReminder', getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
      ];

      // onOpen と setupAllSheets でトリガーが増えないこと
      sandbox.onOpen();
      sandbox.setupAllSheets();
      assert.strictEqual(state.triggers.length, 3, 'onOpen/setupAllSheetsでトリガーが増えないこと');

      // NO・CLOSE・UI不可・getUi例外では登録されないこと
      ['NO', 'CLOSE'].forEach((btn) => {
        state.uiAlertResponse = btn;
        const r = sandbox.enableLedgerSyncNightlyTriggerMenu();
        assert.strictEqual(r.enabled, false, `${btn}時は登録されないこと`);
        assert.strictEqual(state.triggers.length, 3);
      });
      state.uiUnavailable = true;
      try {
        const rUi = sandbox.enableLedgerSyncNightlyTriggerMenu();
        assert.strictEqual(rUi.enabled, false);
        assert.strictEqual(rUi.reason, 'UI_UNAVAILABLE');
        assert.strictEqual(state.triggers.length, 3);
      } finally {
        state.uiUnavailable = false;
      }
      state.throwOnGetUi = true;
      try {
        const rThrow = sandbox.enableLedgerSyncNightlyTriggerMenu();
        assert.strictEqual(rThrow.enabled, false);
        assert.strictEqual(rThrow.reason, 'UI_UNAVAILABLE');
        assert.strictEqual(state.triggers.length, 3);
      } finally {
        state.throwOnGetUi = false;
      }

      // YES で毎日1時台の夜間トリガーがちょうど1件登録され、確認文に必須説明があること
      state.uiAlerts = [];
      state.uiAlertResponse = 'YES';
      const on1 = sandbox.enableLedgerSyncNightlyTriggerMenu();
      assert.strictEqual(on1.enabled, true);
      assert.strictEqual(on1.triggerCount, 1);
      assert(state.uiAlerts.length >= 1);
      const confirmPrompt = state.uiAlerts[state.uiAlerts.length - 1].prompt;
      assert(confirmPrompt.includes('1時台') && confirmPrompt.includes('20件') && confirmPrompt.includes('基準'));
      const nightlyAfter1 = state.triggers.filter((t) => t.getHandlerFunction() === 'runScheduledLedgerSyncNightly');
      assert.strictEqual(nightlyAfter1.length, 1);
      assert.strictEqual(nightlyAfter1[0].everyDaysCount, 1, '毎日(everyDays(1))設定であること');
      assert.strictEqual(nightlyAfter1[0].hour, 1, '1時台(atHour(1))設定であること');

      // 2回連続 ON しても重複せずちょうど1件のままであること
      state.uiAlertResponse = 'YES';
      const on2 = sandbox.enableLedgerSyncNightlyTriggerMenu();
      assert.strictEqual(on2.enabled, true);
      const nightlyAfter2 = state.triggers.filter((t) => t.getHandlerFunction() === 'runScheduledLedgerSyncNightly');
      assert.strictEqual(nightlyAfter2.length, 1, '2回ONしても重複せず1件であること');
      assert.strictEqual(state.triggers.length, 4, '既存3トリガー＋夜間1トリガー＝4件であること');

      // OFF で夜間トリガーだけが消え、施設マスター1件＋未返書リマインド2件は残ること
      const offRes = sandbox.disableLedgerSyncNightlyTriggerMenu();
      assert.strictEqual(offRes.disabled, true);
      assert.strictEqual(offRes.deletedCount, 1);
      assert.strictEqual(
        state.triggers.filter((t) => t.getHandlerFunction() === 'runScheduledLedgerSyncNightly').length,
        0
      );
      assert.strictEqual(
        state.triggers.filter((t) => t.getHandlerFunction() === 'runScheduledFacilityMasterSync').length,
        1,
        '施設マスター同期トリガー1件が残ること'
      );
      assert.strictEqual(
        state.triggers.filter((t) => t.getHandlerFunction() === 'runScheduledUnrepliedReminder').length,
        2,
        '未返書リマインドトリガー2件が残ること'
      );
    } finally {
      state.triggers = savedTriggers;
    }

    recordPass(
      '夜間自動同期① ON/OFF・重複防止・非YES/UI不可保護・既存トリガー温存・onOpen/setupAllSheets非登録',
      'ONのYES時のみ毎日1時台でちょうど1件登録され2回押しても重複せず、NO/CLOSE/UI不可やonOpen/setupAllSheetsでは増えず、OFFで夜間トリガーのみ消去され既存3トリガーが温存されること'
    );
  }

  // ② 件数上限（21件超過で停止＆PUT0件・メタ/台帳/A列不変・件数のみ通知 / 上限ちょうど20件は送信・カーソル後判定）
  {
    const savedSlackUrl = state.props.SLACK_WEBHOOK_URL;
    state.props.SLACK_WEBHOOK_URL = 'https://hooks.slack.com/services/T000/B000/NIGHTLY';
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
    const base = { ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' };
    const db = new Map();
    const rows = [];
    // 21件を台帳側のみ変更（上限20件超過）＋1件(ID=99)をkintone側変更（上限超過時に保留記録もされないことの確認用）
    for (let i = 1; i <= 21; i++) {
      const id = String(i);
      rows.push(makeLedgerRow(id, { ourDept: '脳神経内科外科', ourDoctor: '田中淳', remarks: `ダミー夜間修正_${id}` }));
      db.set(id, { revision: '1', ...base });
      seedBaselineRow(ss, id, ledger.getName(), base, '1');
    }
    rows.push(makeLedgerRow('99', { ourDept: '内科', ourDoctor: '大江健介', remarks: '' }));
    db.set('99', { revision: '2', ourDept: '内科', ourDoctor: '村山賢一郎', replyStatus: RS.UNCREATED, remarks: 'kintone側変更' });
    seedBaselineRow(ss, '99', ledger.getName(), base, '1');
    ledger.getRange(2, 1, rows.length, 19).setValues(rows);

    installMockKintoneDb(db);
    try {
      const metaBefore = JSON.stringify(Array.from(sandbox.readSyncMetaState(ss).metaMap.entries()));
      const ledgerColABefore = ledger.getRange(2, 1, rows.length, 1).getNotes();
      state.httpRequests.length = 0;

      const overRes = sandbox.runScheduledLedgerSyncNightly({ ss });
      assert.strictEqual(overRes.executed, false);
      assert.strictEqual(overRes.reason, 'STOPPED_OVER_LIMIT');
      assert.strictEqual(overRes.status, '停止（件数超過）');
      assert.strictEqual(overRes.plannedSendCount, 21);
      assert.strictEqual(overRes.maxSendCount, 20);
      const putOver = state.httpRequests.filter((r) => String((r.options && r.options.method) || '').toLowerCase() === 'put');
      assert.strictEqual(putOver.length, 0, '上限超過時はPUTが0件であること');
      assert.strictEqual(
        JSON.stringify(Array.from(sandbox.readSyncMetaState(ss).metaMap.entries())),
        metaBefore,
        '上限超過時は🔒 同期メタが一切変わらないこと'
      );
      assert.deepStrictEqual(
        ledger.getRange(2, 1, rows.length, 1).getNotes(),
        ledgerColABefore,
        '上限超過時は台帳A列メモ（警告）も一切変わらないこと'
      );
      const slackOver = state.httpRequests.filter((r) => r.url.includes('hooks.slack.com'));
      assert.strictEqual(slackOver.length, 1, '上限超過時にSlack通知が1件送られること');
      const slackOverStr = JSON.stringify(slackOver[0].parsedPayload);
      assert(slackOverStr.includes('停止（件数超過）') && slackOverStr.includes('21件') && slackOverStr.includes('20件'));
      assert(!slackOverStr.includes('田中淳') && !slackOverStr.includes('ダミー夜間修正'), '通知に医師名・備考が含まれないこと');
      const auditRowsOver = ss.getSheetByName(SH.AUDIT_LOG).getRange(2, 1, ss.getSheetByName(SH.AUDIT_LOG).getLastRow() - 1, 5).getValues();
      assert.strictEqual(auditRowsOver.length, 1);
      assert.strictEqual(auditRowsOver[0][3], '停止（件数超過）');
      assert.strictEqual(auditRowsOver[0][4], '夜間自動');

      // 1件を元に戻して送信予定ちょうど20件（上限ちょうど）＋カーソル後ちょうど20件なら送信されること
      ledger.getRange(22, 12).setValue('内科'); // row 22 = ID 21
      ledger.getRange(22, 13).setValue('大江健介');
      ledger.getRange(22, 18).setValue('');
      state.httpRequests.length = 0;

      const exactRes = sandbox.runScheduledLedgerSyncNightly({ ss });
      assert.strictEqual(exactRes.executed, true);
      assert.strictEqual(exactRes.reason, 'OK');
      assert.strictEqual(exactRes.syncedCount, 20, '上限ちょうど20件は送信されること');
      assert.strictEqual(exactRes.heldCount, 1, 'kintone側変更(ID=99)は保留記録されること');
      assert.strictEqual(db.get('1').ourDoctor, '田中淳');
      assert.strictEqual(db.get('20').ourDoctor, '田中淳');
      assert.strictEqual(db.get('99').ourDoctor, '村山賢一郎', '保留行は上書きされないこと');

      // カーソル後件数判定: 全25件送信予定でも L2='5'（カーソル後20件）なら送信、L2='4'（カーソル後21件）なら停止
      const ssCur = new MockSpreadsheet();
      state.activeSpreadsheet = ssCur;
      const ledgerCur = sandbox.getOrCreateLedgerSheet(2026, ssCur);
      const dbCur = new Map();
      const rowsCur = [];
      for (let i = 1; i <= 25; i++) {
        const id = String(i);
        rowsCur.push(makeLedgerRow(id, { ourDept: '整形外科', ourDoctor: '矢野勝巳' }));
        dbCur.set(id, { revision: '1', ...base });
        seedBaselineRow(ssCur, id, ledgerCur.getName(), base, '1');
      }
      ledgerCur.getRange(2, 1, rowsCur.length, 19).setValues(rowsCur);
      installMockKintoneDb(dbCur);
      const metaCurSh = ssCur.getSheetByName(SH.SYNC_META);
      metaCurSh.getRange(2, 12, 1, 2).setValues([['4', '2026-10-01 01:05:00']]); // カーソル後21件 > 20
      const curOver = sandbox.runScheduledLedgerSyncNightly({ ss: ssCur });
      assert.strictEqual(curOver.reason, 'STOPPED_OVER_LIMIT');
      assert.strictEqual(curOver.plannedSendCount, 21);

      metaCurSh.getRange(2, 12, 1, 2).setValues([['5', '2026-10-01 01:05:00']]); // カーソル後20件 === 20
      const curOk = sandbox.runScheduledLedgerSyncNightly({ ss: ssCur });
      assert.strictEqual(curOk.executed, true);
      assert.strictEqual(curOk.syncedCount, 20, 'カーソル後ちょうど20件なら送信されること');
      assert.strictEqual(dbCur.get('5').ourDoctor, '大江健介', 'カーソル以前(ID<=5)は送信されないこと');
      assert.strictEqual(dbCur.get('6').ourDoctor, '矢野勝巳');
      assert.strictEqual(dbCur.get('25').ourDoctor, '矢野勝巳');
    } finally {
      state.props.SLACK_WEBHOOK_URL = savedSlackUrl;
      resetKintoneMockHandlers();
    }

    recordPass(
      '夜間自動同期② 件数上限（21件超過で停止＆PUT0件・メタ/台帳/A列不変・件数のみ通知 / 上限ちょうど20件は送信・カーソル後判定）',
      '送信予定が上限20件を超えるとPUT0件かつ同期メタ/台帳/A列を変更せず停止（件数超過）＋件数のみSlack通知となり、カーソル後ちょうど20件では正常送信されること'
    );
  }

  // ③ ロック排他＆見送り通知＆二重ロックなし・UNVERIFIED/由来保留非送信・基準未作成スキップ
  {
    const savedSlackUrl = state.props.SLACK_WEBHOOK_URL;
    state.props.SLACK_WEBHOOK_URL = 'https://hooks.slack.com/services/T000/B000/NIGHTLY';
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
    const base = { ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' };
    // 701: UNVERIFIED（kintone不一致 → 夜間1回目で送信結果未確認保留へ移行、PUT=0）
    // 702: すでにUNVERIFIED由来保留（送信結果未確認（要確認））→ 夜間でもPUT=0かつ重複監査ログなし
    // 703: 基準未作成・一致 → 夜間では基準登録も送信もしない
    // 704: 基準未作成・不一致 → 夜間では基準登録も送信もしない
    ledger.getRange(2, 1, 4, 19).setValues([
      makeLedgerRow('701', { ourDept: '脳神経内科外科', ourDoctor: '田中淳' }),
      makeLedgerRow('702', { ourDept: '脳神経内科外科', ourDoctor: '田中淳' }),
      makeLedgerRow('703', { ourDept: '内科', ourDoctor: '大江健介' }),
      makeLedgerRow('704', { ourDept: '整形外科', ourDoctor: '矢野勝巳' }),
    ]);
    const db = new Map([
      ['701', { revision: '1', ...base }],
      ['702', { revision: '1', ...base }],
      ['703', { revision: '1', ...base }],
      ['704', { revision: '1', ...base }],
    ]);
    seedBaselineRow(ss, '701', ledger.getName(), base, '1');
    seedBaselineRow(ss, '702', ledger.getName(), base, '1');
    const metaSh = ss.getSheetByName(SH.SYNC_META);
    metaSh.getRange(2, 9, 1, 2).setValues([['UNVERIFIED', '送信結果未確認（HTTP 500, code: GAIA_SV01）']]);
    metaSh.getRange(3, 9, 1, 2).setValues([['保留', '送信結果未確認（要確認）']]);

    installMockKintoneDb(db);
    try {
      // (a) ロック取得不可: 何も送らず見送り通知し、二重ロックしない
      state.lockBusy = true;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      state.httpRequests.length = 0;
      const busyRes = sandbox.runScheduledLedgerSyncNightly({ ss });
      assert.strictEqual(busyRes.reason, 'LOCK_BUSY');
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 0);
      assert.strictEqual(
        state.httpRequests.filter((r) => r.url.includes('/k/v1/records.json')).length,
        0,
        'ロック取得不可時はkintone通信ゼロであること'
      );
      const slackBusy = state.httpRequests.filter((r) => r.url.includes('hooks.slack.com'));
      assert.strictEqual(slackBusy.length, 1);
      assert(JSON.stringify(slackBusy[0].parsedPayload).includes('ロック使用中のため見送り'));

      // (b) ロック取得可能: ロック1回取得＆1回解放、UNVERIFIED/由来保留はPUT=0、基準未作成703/704は未登録・未送信
      state.lockBusy = false;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      state.httpRequests.length = 0;
      const n1 = sandbox.runScheduledLedgerSyncNightly({ ss });
      assert.strictEqual(state.lockTryCount, 1, 'ロックを二重に取得しないこと');
      assert.strictEqual(state.lockReleaseCount, 1, '処理後に必ずロックを解放すること');
      assert.strictEqual(
        state.httpRequests.filter((r) => String((r.options && r.options.method) || '').toLowerCase() === 'put').length,
        0,
        'UNVERIFIED・由来保留・基準未作成に対しPUT=0であること'
      );
      assert.strictEqual(n1.heldCount, 1, '701がUNVERIFIEDから保留へ移行し1件計上、既保留702は重複計上されないこと');
      const metaAfter1 = sandbox.readSyncMetaState(ss).metaMap;
      assert.strictEqual(metaAfter1.get('701').status, '保留');
      assert.strictEqual(metaAfter1.get('701').holdReason, '送信結果未確認（要確認）');
      assert.strictEqual(metaAfter1.get('702').status, '保留');
      assert.strictEqual(metaAfter1.has('703'), false, '基準未作成(一致)703の基準を自動作成しないこと');
      assert.strictEqual(metaAfter1.has('704'), false, '基準未作成(不一致)704の基準を自動作成しないこと');

      // (c) 翌夜（状態変化なし）: 701/702とも同じ保留理由のまま → PUT=0・監査ログ増加0・Slack通知0
      const auditCountBeforeN2 = ss.getSheetByName(SH.AUDIT_LOG).getLastRow();
      state.httpRequests.length = 0;
      const n2 = sandbox.runScheduledLedgerSyncNightly({ ss });
      assert.strictEqual(n2.notified, false, '既保留のまま変化がない夜はSlack通知しないこと');
      assert.strictEqual(state.httpRequests.filter((r) => r.url.includes('hooks.slack.com')).length, 0);
      assert.strictEqual(
        state.httpRequests.filter((r) => String((r.options && r.options.method) || '').toLowerCase() === 'put').length,
        0
      );
      assert.strictEqual(
        ss.getSheetByName(SH.AUDIT_LOG).getLastRow(),
        auditCountBeforeN2,
        'すでに同じ理由で保留になっている行を毎晩監査ログへ書き足さないこと'
      );
    } finally {
      state.lockBusy = false;
      state.props.SLACK_WEBHOOK_URL = savedSlackUrl;
      resetKintoneMockHandlers();
    }

    recordPass(
      '夜間自動同期③ ロック排他＆見送り通知＆二重ロックなし・UNVERIFIED/由来保留非送信・基準未作成スキップ・既保留の毎晩重複記録抑止',
      'ロック使用中時は通信ゼロで見送り通知、通常時はロック1回取得・解放、UNVERIFIED/由来保留/基準未作成は送信・基準作成されず、既保留は毎晩監査ログや通知を繰り返さないこと'
    );
  }

  // ④ 画面なし環境（getUi例外・toast/alertゼロ）・静かな夜非通知・通知/ログ非露出（医師名・備考・レコードID・応答本文ゼロ）・監査ログ実行方法
  {
    const savedSlackUrl = state.props.SLACK_WEBHOOK_URL;
    state.props.SLACK_WEBHOOK_URL = 'https://hooks.slack.com/services/T000/B000/NIGHTLY';
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
    const base = { ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' };
    ledger.getRange(2, 1, 1, 19).setValues([
      makeLedgerRow('88776', { ourDept: '内科', ourDoctor: '大江健介', remarks: '' }),
    ]);
    const db = new Map([['88776', { revision: '1', ...base }]]);
    seedBaselineRow(ss, '88776', ledger.getName(), base, '1');

    installMockKintoneDb(db);
    state.throwOnGetUi = true;
    try {
      // (a) 何も変化がない静かな夜: getUi例外環境でも完走、toast/alertゼロ、Slack通知ゼロ
      ss.toasts = [];
      state.uiAlerts = [];
      state.httpRequests.length = 0;
      const quietRes = sandbox.runScheduledLedgerSyncNightly({ year: 2026, month: 12, hour: 1 }); // GAS時間トリガーイベント想定
      assert.strictEqual(quietRes.notified, false);
      assert.strictEqual(ss.toasts.length, 0, '夜間処理でtoastを呼ばないこと');
      assert.strictEqual(state.uiAlerts.length, 0, '夜間処理でui.alertを呼ばないこと');
      assert.strictEqual(state.httpRequests.filter((r) => r.url.includes('hooks.slack.com')).length, 0, '変化なしの夜はSlack通知しないこと');

      // (b) 1件変更あり＋SlackがHTTP 500＆機密応答本文を返す異常系: 医師名・備考・レコードID・応答本文が通知にもLoggerにも一切出ないこと
      ledger.getRange(2, 12).setValue('脳神経内科外科');
      ledger.getRange(2, 13).setValue('田中淳');
      ledger.getRange(2, 18).setValue('秘密ダミー備考XYZ123');
      state.logs = [];
      state.httpRequests.length = 0;
      state.slackWebhookHandler = () => ({
        getResponseCode: () => 500,
        getContentText: () => 'SENSITIVE-SLACK-RESPONSE-BODY-999',
      });
      const activeRes = sandbox.runScheduledLedgerSyncNightly({ year: 2026, month: 12, hour: 1 });
      assert.strictEqual(activeRes.executed, true);
      assert.strictEqual(activeRes.syncedCount, 1);
      assert.strictEqual(activeRes.notified, true);
      assert.strictEqual(ss.toasts.length, 0, '夜間処理でtoastを呼ばないこと');
      assert.strictEqual(state.uiAlerts.length, 0, '夜間処理でui.alertを呼ばないこと');

      const slackReqs = state.httpRequests.filter((r) => r.url.includes('hooks.slack.com'));
      assert.strictEqual(slackReqs.length, 1);
      const allNotifyAndLogs = JSON.stringify(slackReqs[0].parsedPayload) + '\n' + state.logs.join('\n');
      ['田中淳', '秘密ダミー備考XYZ123', '88776', 'SENSITIVE-SLACK-RESPONSE-BODY-999'].forEach((secret) => {
        assert(!allNotifyAndLogs.includes(secret), `Slack通知およびログに「${secret}」が含まれないこと`);
      });

      // 監査ログの実行方法が「夜間自動」で値が書かれないこと
      const auditSh = ss.getSheetByName(SH.AUDIT_LOG);
      const auditRow = auditSh.getRange(auditSh.getLastRow(), 1, 1, 5).getValues()[0];
      assert.strictEqual(auditRow[1], '88776');
      assert.strictEqual(auditRow[3], '送信');
      assert.strictEqual(auditRow[4], '夜間自動');
      const auditText = auditRow.join('\t');
      assert(!auditText.includes('田中淳') && !auditText.includes('秘密ダミー備考XYZ123'));

      // (c) 手動同期は引き続き「手動」のままであること
      state.throwOnGetUi = false;
      ledger.getRange(2, 18).setValue('手動確認ダミー備考');
      state.uiAlertResponse = 'YES';
      const manRes = sandbox.runLedgerSyncManual({ ss });
      assert.strictEqual(manRes.syncedCount, 1);
      const auditRowManual = auditSh.getRange(auditSh.getLastRow(), 1, 1, 5).getValues()[0];
      assert.strictEqual(auditRowManual[4], '手動', '手動同期の監査ログ実行方法は「手動」のままであること');

      // (d) スプレッドシート取得不可時も例外停止せず状態のみ通知すること
      state.throwOnGetUi = true;
      state.activeSpreadsheet = null;
      state.httpRequests.length = 0;
      const noSsRes = sandbox.runScheduledLedgerSyncNightly();
      assert.strictEqual(noSsRes.reason, 'NO_SPREADSHEET');
      assert.strictEqual(state.httpRequests.filter((r) => r.url.includes('hooks.slack.com')).length, 1);
    } finally {
      state.throwOnGetUi = false;
      state.slackWebhookHandler = null;
      state.activeSpreadsheet = ss;
      state.props.SLACK_WEBHOOK_URL = savedSlackUrl;
      resetKintoneMockHandlers();
    }

    recordPass(
      '夜間自動同期④ 画面なし環境（getUi例外・toast/alertゼロ）・静かな夜非通知・通知/ログ非露出・監査ログ実行方法(夜間自動/手動)',
      'getUi例外環境でtoast/alertゼロのまま完走し、変化なしの夜は非通知、通知・ログに医師名/備考/レコードID/応答本文が出ず、監査ログの実行方法が夜間自動・手動で正しく記録されること'
    );
  }

  // ⑤ 270秒超過時の L2:M2 中断保存＆翌日夜間での続き処理（続き用トリガー非作成）
  {
    const savedTriggers = (state.triggers || []).slice();
    const savedSlackUrl = state.props.SLACK_WEBHOOK_URL;
    state.props.SLACK_WEBHOOK_URL = 'https://hooks.slack.com/services/T000/B000/NIGHTLY';
    state.triggers = [];
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
    const base = { ourDept: '内科', ourDoctor: '大江健介', replyStatus: RS.UNCREATED, remarks: '' };
    const db = new Map();
    const rows = [];
    ['801', '802', '803', '804'].forEach((id) => {
      rows.push(makeLedgerRow(id, { ourDept: '整形外科', ourDoctor: '矢野勝巳' }));
      db.set(id, { revision: '1', ...base });
      seedBaselineRow(ss, id, ledger.getName(), base, '1');
    });
    ledger.getRange(2, 1, rows.length, 19).setValues(rows);

    let putCallCount = 0;
    let fakeClock = 1700000000000;
    installMockKintoneDb(db, (url, options, parsedPayload) => {
      if (String((options && options.method) || '').toLowerCase() === 'put') {
        putCallCount++;
        const recs = (parsedPayload && parsedPayload.records) || [];
        const respRecs = recs.map((item) => {
          const cur = db.get(String(item.id));
          cur.ourDept = item.record[fc.OUR_DEPT].value;
          cur.ourDoctor = item.record[fc.OUR_DOCTOR].value;
          cur.remarks = item.record[fc.REMARKS].value;
          cur.revision = String(Number(cur.revision) + 1);
          return { id: String(item.id), revision: cur.revision };
        });
        // 1チャンク目完了後に270秒超過させる
        fakeClock += 280000;
        return { getResponseCode: () => 200, getContentText: () => JSON.stringify({ records: respRecs }) };
      }
      return { getResponseCode: () => 200, getContentText: () => '{}' };
    });
    try {
      // 1夜目: 2件送信して270秒超過 → L2:M2 へ '802' を保存し、続き用トリガーは一切作らない
      const night1 = sandbox.runScheduledLedgerSyncNightly({
        ss,
        chunkSize: 2,
        nowFn: () => fakeClock,
      });
      assert.strictEqual(night1.interrupted, true);
      assert.strictEqual(night1.syncedCount, 2);
      assert.strictEqual(night1.remainingCount, 2);
      assert.strictEqual(night1.resumeCursor, '802');
      assert.strictEqual(sandbox.readSyncMetaState(ss).resumeAfterId, '802');
      assert.strictEqual(state.triggers.length, 0, '270秒中断時に続き用の1回きりトリガーを作成しないこと');

      // 2夜目（翌日夜間想定）: 続き(803, 804)のみ送信し、完了後にカーソルをクリア
      const night2Clock = 1700086400000;
      putCallCount = 0;
      const night2 = sandbox.runScheduledLedgerSyncNightly({
        ss,
        chunkSize: 2,
        nowFn: () => night2Clock,
      });
      assert.strictEqual(night2.interrupted, false);
      assert.strictEqual(night2.syncedCount, 2, '2夜目で残り2件(803, 804)のみ送信されること');
      assert.strictEqual(putCallCount, 1);
      assert.strictEqual(sandbox.readSyncMetaState(ss).resumeAfterId, '', '完走後にL2カーソルがクリアされること');
      assert.strictEqual(db.get('801').revision, '2', '1夜目送信済の801が再送されないこと');
      assert.strictEqual(db.get('804').revision, '2', '2夜目の804が送信完了していること');
      assert.strictEqual(state.triggers.length, 0, '2夜目完了後もトリガーを作成しないこと');
    } finally {
      state.triggers = savedTriggers;
      state.props.SLACK_WEBHOOK_URL = savedSlackUrl;
      resetKintoneMockHandlers();
    }

    recordPass(
      '夜間自動同期⑤ 270秒超過時のL2:M2中断保存＆翌日夜間での続き処理（続き用トリガー非作成）',
      '270秒超過時に🔒 同期メタL2:M2へ途中位置を保存して1回きりトリガーを作らず終了し、翌日の夜間実行で続きのレコードのみ処理してカーソルをクリアすること'
    );
  }

  // ⑥ ヘルスチェック（夜間0件OFF正常・1件ON正常・2件重複警告・既存2トリガー判定不変）＆マニュアル夜間説明確認
  {
    const savedProps = { ...state.props };
    const savedTriggers = (state.triggers || []).slice();
    try {
      state.props = {
        KINTONE_DOMAIN: 'dummy-clinic.cybozu.com',
        KINTONE_APP_ID: '195',
        KINTONE_MASTER_APP_ID: '175',
        KINTONE_API_TOKEN: 'dummy-token-195',
        KINTONE_API_TOKEN_MASTER: 'dummy-token-175',
        REPORT_TEMPLATE_DOC_ID: 'dummy-tpl-001',
        REPORT_OUTPUT_FOLDER_ID: 'dummy-folder-001',
        SLACK_WEBHOOK_URL: 'https://hooks.slack.com/services/T000/B000/DUMMY',
        LW_CLIENT_ID: 'dummy-lw-id',
        LW_CLIENT_SECRET: 'dummy-lw-sec',
        LW_SERVICE_ACCOUNT: 'dummy@example.com',
        LW_PRIVATE_KEY: 'dummy-key',
        LW_BOT_ID: '12345',
        LW_REMINDER_TARGET_ID: 'dummy-channel',
      };
      const ssHc = new MockSpreadsheet();
      state.activeSpreadsheet = ssHc;
      sandbox.setupAllSheets();

      // (a) 夜間0件: OFF（未登録）で ✅ 正常
      state.triggers = [
        { getHandlerFunction: () => 'runScheduledFacilityMasterSync' },
        { getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
        { getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
      ];
      const hc0 = sandbox.runSystemHealthCheck(ssHc);
      assert.strictEqual(hc0.ok, true);
      assert.strictEqual(hc0.triggers.ledgerSyncNightly.count, 0);
      assert.strictEqual(hc0.triggers.ledgerSyncNightly.status, 'OFF（未登録）');
      assert(hc0.reportText.includes('✅ 正常（全項目クリア）') && hc0.reportText.includes('OFF（未登録）'));

      // (b) 夜間1件: ON（登録済・1件）で ✅ 正常
      state.triggers.push({ getHandlerFunction: () => 'runScheduledLedgerSyncNightly' });
      const hc1 = sandbox.runSystemHealthCheck(ssHc);
      assert.strictEqual(hc1.ok, true);
      assert.strictEqual(hc1.triggers.ledgerSyncNightly.count, 1);
      assert.strictEqual(hc1.triggers.ledgerSyncNightly.status, 'ON（登録済・1件）');
      assert(hc1.reportText.includes('✅ 正常（全項目クリア）') && hc1.reportText.includes('ON（登録済・1件）'));

      // (c) 夜間2件: 要確認（重複の可能性・2件）で ⚠ 要確認項目あり (ok: false)
      state.triggers.push({ getHandlerFunction: () => 'runScheduledLedgerSyncNightly' });
      const hc2 = sandbox.runSystemHealthCheck(ssHc);
      assert.strictEqual(hc2.ok, false);
      assert.strictEqual(hc2.triggers.ledgerSyncNightly.count, 2);
      assert.strictEqual(hc2.triggers.ledgerSyncNightly.status, '要確認（重複の可能性・2件）');
      assert(hc2.reportText.includes('⚠ 要確認項目あり') && hc2.reportText.includes('要確認（重複の可能性・2件）'));

      // (d) 既存トリガー0件のままなら夜間0件でも ok: false が維持されること
      state.triggers = [];
      const hcNone = sandbox.runSystemHealthCheck(ssHc);
      assert.strictEqual(hcNone.ok, false);
      assert.strictEqual(hcNone.triggers.ledgerSyncNightly.status, 'OFF（未登録）');

      // (e) マニュアル本文に夜間自動同期の必須記載と新2メニュー名が含まれ、A1:D5に「来院日」がないこと
      const manualSh = ssHc.getSheetByName(SH.MANUAL);
      const manualStr = manualSh
        .getRange(1, 1, manualSh.getLastRow(), 2)
        .getValues()
        .map((r) => `${r[0]}\t${r[1]}`)
        .join('\n');
      [
        '14b7cf9',
        '🌙 夜間自動同期をON（毎日1時台）',
        '🌙 夜間自動同期をOFF',
        '毎日1時台',
        '20件',
        '翌日の夜間に続きから処理',
        'kintone から台帳への取り込みはありません',
      ].forEach((kw) => assert(manualStr.includes(kw), `マニュアルに夜間同期記載「${kw}」が含まれること`));
    } finally {
      state.props = savedProps;
      state.triggers = savedTriggers;
    }

    recordPass(
      '夜間自動同期⑥ ヘルスチェック（0件OFF正常・1件ON正常・2件重複警告・既存判定不変）＆マニュアル夜間記載確認',
      'ヘルスチェックで夜間自動同期が0件OFF/1件ONなら正常・2件以上で要確認となり、既存トリガー判定が不変で、マニュアルにも夜間自動同期の説明と新2メニューが正確に記載されていること'
    );
  }
}

// ============================================================================
// 4-19. 改善対応第1回: 施設マスター同期（App 175）安全ガード・$id ページング・ロック（1-1〜1-6）
// ============================================================================
{
  const santeConfigB1 = vm.runInContext('SANTE_CONFIG', sandbox);
  const prevMasterTokenB1 = state.props.KINTONE_API_TOKEN_MASTER;
  const prevMasterAppIdB1 = state.props.KINTONE_MASTER_APP_ID;
  const prevKintoneGetHandlerB1 = state.kintoneGetHandler;
  const prevLockBusyB1 = state.lockBusy;

  try {
    state.props.KINTONE_API_TOKEN_MASTER = 'dummy-master-token-batch1';
    delete state.props.KINTONE_MASTER_APP_ID;

    // ------------------------------------------------------------------------
    // 1-1. 同時実行ロック: tryLock(10000) 失敗時に無変更中断、正常・例外とも releaseLock() を1回実行
    // ------------------------------------------------------------------------
    {
      state.activeSpreadsheet = new MockSpreadsheet();
      sandbox.setupAllSheets();
      const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
      const protectedRow = ['FAC-LOCK-01', 'ダミーロック保護病院', 'ダミー保護住所', '0952-10-0001', 'ロック保護', '', ''];
      masterSheet.getRange(2, 1, 1, 7).setValues([protectedRow]);

      let kintoneCalledWhenBusy = 0;
      state.kintoneGetHandler = () => {
        kintoneCalledWhenBusy++;
        return {
          getResponseCode: () => 200,
          getContentText: () =>
            JSON.stringify({
              records: [
                {
                  $id: { value: '1' },
                  更新用キー: { value: 'FAC-NEW' },
                  施設名: { value: 'ダミー上書き病院' },
                  住所: { value: 'ダミー新住所' },
                  FAX番号: { value: '0952-10-9999' },
                },
              ],
            }),
        };
      };

      // (a) tryLock === false（手動実行）: kintone・シートに触らず中断し、toastで知らせる
      state.lockBusy = true;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      state.lastLockTimeoutMs = 0;
      state.activeSpreadsheet.toasts.length = 0;
      state.logs.length = 0;

      const busyManualRes = sandbox.syncFacilityMasterFromKintoneManual();
      assert.strictEqual(busyManualRes.synced, false);
      assert.strictEqual(busyManualRes.reason, 'LOCK_BUSY');
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lastLockTimeoutMs, 10000, 'tryLock(10000) が呼ばれること');
      assert.strictEqual(state.lockReleaseCount, 0, 'ロック未取得時は releaseLock() を呼ばないこと');
      assert.strictEqual(kintoneCalledWhenBusy, 0, 'ロック未取得時は kintone にアクセスしないこと');
      assert.deepStrictEqual(
        masterSheet.getRange(2, 1, 1, 7).getValues()[0],
        protectedRow,
        'ロック未取得時はシートが一切書き換わらないこと'
      );
      assert(
        state.activeSpreadsheet.toasts.length === 1 &&
          state.activeSpreadsheet.toasts[0].msg.includes('別の処理が実行中'),
        '手動実行でロック取得失敗時は toast で知らせること'
      );

      // (b) tryLock === false（自動実行）: kintone・シート・toastに触らずログに状態だけ残す
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      state.activeSpreadsheet.toasts.length = 0;
      state.logs.length = 0;
      state.throwOnGetUi = true;
      const busyAutoRes = sandbox.syncFacilityMasterFromKintone({ isManual: false });
      state.throwOnGetUi = false;
      assert.strictEqual(busyAutoRes.synced, false);
      assert.strictEqual(busyAutoRes.reason, 'LOCK_BUSY');
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 0);
      assert.strictEqual(kintoneCalledWhenBusy, 0);
      assert.strictEqual(state.activeSpreadsheet.toasts.length, 0, '自動実行時は toast を出さないこと');
      assert(
        state.logs.some((l) => l.includes('ロック取得不可') && l.includes('scheduled')),
        '自動実行でロック取得失敗時はログに状態を残すこと'
      );

      // (c) 正常時: finally で releaseLock() が1回呼ばれること
      state.lockBusy = false;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      const okRes = sandbox.syncFacilityMasterFromKintone({ isManual: false });
      assert.strictEqual(okRes.synced, true);
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 1, '正常完了時に releaseLock() が1回呼ばれること');

      // (d) 途中で例外が発生しても finally で releaseLock() が1回呼ばれること
      masterSheet.getRange(2, 1, 1, 7).setValues([protectedRow]);
      state.kintoneGetHandler = () => ({
        getResponseCode: () => 500,
        getContentText: () => JSON.stringify({ code: 'GAIA_SV01', message: 'internal error' }),
      });
      state.lockBusy = false;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      let thrownErr = null;
      try {
        sandbox.syncFacilityMasterFromKintone({ isManual: false });
      } catch (e) {
        thrownErr = e;
      }
      assert(thrownErr, 'APIエラー時に例外が送出されること');
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 1, '例外発生時でも finally で releaseLock() が1回呼ばれること');
      assert.deepStrictEqual(
        masterSheet.getRange(2, 1, 1, 7).getValues()[0],
        protectedRow,
        '例外発生時にシートが変わらないこと'
      );

      recordPass(
        '改善1-1 施設マスター同期のスクリプトロック排他・例外時確実解放',
        'tryLock(10000)失敗時はkintone・シートに触らず中断（手動toast/自動ログのみ）し、正常時・例外時ともfinallyでreleaseLock()が1回呼ばれること'
      );
    }

    // ------------------------------------------------------------------------
    // 1-2. 0件ガード: 手動仮登録行が残っていても kintone 有効件数が 0 ならシートを保護する
    // ------------------------------------------------------------------------
    {
      state.activeSpreadsheet = new MockSpreadsheet();
      sandbox.setupAllSheets();
      const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
      const initialRows = [
        ['FAC-VALID-01', 'ダミー通常病院1', 'ダミー住所1', '0952-20-0001', '通常略称1', '', ''],
        ['FAC-VALID-02', 'ダミー通常病院2', 'ダミー住所2', '0952-20-0002', '通常略称2', '', ''],
        ['', 'ダミー手動仮登録診療所', '手動住所', '0952-20-9999', '手動略称', '', ''],
      ];
      masterSheet.getRange(2, 1, initialRows.length, 7).setValues(initialRows);

      // kintone レスポンスは非空だが全件キー空／施設名空で有効件数が0件
      state.kintoneGetHandler = () => ({
        getResponseCode: () => 200,
        getContentText: () =>
          JSON.stringify({
            records: [
              { $id: { value: '1' }, 更新用キー: { value: '' }, 施設名: { value: 'キー欠落ダミー病院' }, 住所: { value: '' }, FAX番号: { value: '' } },
              { $id: { value: '2' }, 更新用キー: { value: 'FAC-NONAME' }, 施設名: { value: '' }, 住所: { value: '' }, FAX番号: { value: '' } },
            ],
          }),
      });

      const zeroValidRes = sandbox.syncFacilityMasterFromKintoneManual();
      assert.strictEqual(zeroValidRes.synced, false, 'kintone有効0件時は synced: false で中断されること');
      assert.strictEqual(zeroValidRes.reason, 'NO_VALID_KINTONE_RECORDS');
      assert.strictEqual(zeroValidRes.addedCount, 0);
      assert.strictEqual(zeroValidRes.updatedCount, 0);
      assert.strictEqual(zeroValidRes.skippedKintoneCount, 2);
      assert.strictEqual(masterSheet.getLastRow(), 4, '既存3行（ヘッダ含め4行）が1行も消えないこと');
      assert.deepStrictEqual(
        masterSheet.getRange(2, 1, initialRows.length, 7).getValues(),
        initialRows,
        '空キー手動行が存在しても kintone 有効0件なら既存通常行を含め全行が保護されること'
      );

      recordPass(
        '改善1-2 0件ガードのkintone由来有効件数判定',
        '既存の通常行とキー空欄の手動仮登録行がある状態で、kintone有効件数が0件のときシートを一切書き換えずに中断・保護すること'
      );
    }

    // ------------------------------------------------------------------------
    // 1-3. 急減ガードと削除件数カウント（既存20→5で中断＆Slack件数状態のみ通知 / 既存20→18で更新＆deletedCount=2 / 既存9→2は初期状態非誤停止）
    // ------------------------------------------------------------------------
    {
      const makeSheetRows = (count) =>
        Array.from({ length: count }, (_, i) => {
          const n = String(i + 1).padStart(2, '0');
          return [`FAC-D${n}`, `ダミー保護病院${n}`, `ダミー保護住所${n}`, `0952-30-00${n}`, `保護略称${n}`, '', ''];
        });
      const makeKintoneValidRecs = (count) =>
        Array.from({ length: count }, (_, i) => {
          const n = String(i + 1).padStart(2, '0');
          return {
            $id: { value: String(i + 1) },
            更新用キー: { value: `FAC-D${n}` },
            施設名: { value: `ダミー保護病院${n}` },
            住所: { value: `ダミー保護住所${n}` },
            FAX番号: { value: `0952-30-00${n}` },
          };
        });

      // (a) 既存キー付き20件、kintone有効5件 → 急減ガードで中断・無変更・Slackへ件数と状態のみ（施設名非出力）
      state.activeSpreadsheet = new MockSpreadsheet();
      sandbox.setupAllSheets();
      const masterSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
      const rows20 = makeSheetRows(20);
      masterSheet.getRange(2, 1, 20, 7).setValues(rows20);

      state.httpRequests.length = 0;
      state.logs.length = 0;
      state.kintoneGetHandler = () => ({
        getResponseCode: () => 200,
        getContentText: () => JSON.stringify({ records: makeKintoneValidRecs(5) }),
      });

      const dropRes = sandbox.syncFacilityMasterFromKintone({ isManual: false });
      assert.strictEqual(dropRes.synced, false, '既存20件→kintone5件は急減ガードで中断されること');
      assert.strictEqual(dropRes.reason, 'SUDDEN_DROP_GUARD');
      assert.strictEqual(dropRes.existingKeyedCount, 20);
      assert.strictEqual(dropRes.deletedCount, 15);
      assert.strictEqual(masterSheet.getLastRow(), 21, '急減中断時は既存20行が減らないこと');
      assert.deepStrictEqual(
        masterSheet.getRange(2, 1, 20, 7).getValues(),
        rows20,
        '急減中断時は既存シートが1セルも書き換わらないこと'
      );

      const dropSlackReqs = state.httpRequests.filter(
        (r) => r.url.includes('hooks.slack.com') && JSON.stringify(r.parsedPayload).includes('ABORTED_SUDDEN_DROP')
      );
      assert.strictEqual(dropSlackReqs.length, 1, '急減中断時にSlackへ警告通知が1件送信されること');
      const dropSlackStr = JSON.stringify(dropSlackReqs[0].parsedPayload);
      assert(
        dropSlackStr.includes('20') && dropSlackStr.includes('5') && dropSlackStr.includes('15'),
        'Slack通知に件数（既存20・取得5・削除見込15）が含まれること'
      );
      assert(!dropSlackStr.includes('ダミー保護病院'), 'Slack通知に施設名が一切含まれないこと');
      assert(
        state.logs.every((l) => !l.includes('ダミー保護病院')),
        'ログにも施設名が一切含まれないこと'
      );

      // (b) 既存キー付き20件、kintone有効18件 → 通常更新され deletedCount === 2 が記録される
      state.httpRequests.length = 0;
      state.kintoneGetHandler = () => ({
        getResponseCode: () => 200,
        getContentText: () => JSON.stringify({ records: makeKintoneValidRecs(18) }),
      });

      const normalDropRes = sandbox.syncFacilityMasterFromKintone({ isManual: false });
      assert.strictEqual(normalDropRes.synced, true, '既存20件→kintone18件は正常更新されること');
      assert.strictEqual(normalDropRes.updatedCount, 18);
      assert.strictEqual(normalDropRes.deletedCount, 2, '削除件数 2 が stats に記録されること');
      assert.strictEqual(normalDropRes.totalCount, 18);
      assert.strictEqual(masterSheet.getLastRow(), 19, '余剰2行がクリアされ18行（ヘッダ含め19行）になること');

      // (c) 既存キー付き9件（10件未満）、kintone有効2件 → 初期状態として誤って止めない
      state.activeSpreadsheet = new MockSpreadsheet();
      sandbox.setupAllSheets();
      const smallSheet = state.activeSpreadsheet.getSheetByName('施設マスター');
      smallSheet.getRange(2, 1, 9, 7).setValues(makeSheetRows(9));
      state.kintoneGetHandler = () => ({
        getResponseCode: () => 200,
        getContentText: () => JSON.stringify({ records: makeKintoneValidRecs(2) }),
      });
      const smallRes = sandbox.syncFacilityMasterFromKintone({ isManual: false });
      assert.strictEqual(smallRes.synced, true, '既存キー付き10件未満の初期状態では誤って中断しないこと');
      assert.strictEqual(smallRes.deletedCount, 7);

      // (d) 境界値: 既存キー付き10件 → kintone4件（半分未満）で中断、5件（ちょうど半分）は更新
      state.activeSpreadsheet = new MockSpreadsheet();
      sandbox.setupAllSheets();
      const boundarySheet = state.activeSpreadsheet.getSheetByName('施設マスター');
      boundarySheet.getRange(2, 1, 10, 7).setValues(makeSheetRows(10));
      state.kintoneGetHandler = () => ({
        getResponseCode: () => 200,
        getContentText: () => JSON.stringify({ records: makeKintoneValidRecs(4) }),
      });
      const boundaryAbortRes = sandbox.syncFacilityMasterFromKintone({ isManual: false });
      assert.strictEqual(boundaryAbortRes.synced, false, '既存10件→kintone4件（半分未満）は中断されること');
      assert.strictEqual(boundaryAbortRes.reason, 'SUDDEN_DROP_GUARD');

      state.kintoneGetHandler = () => ({
        getResponseCode: () => 200,
        getContentText: () => JSON.stringify({ records: makeKintoneValidRecs(5) }),
      });
      const boundaryPassRes = sandbox.syncFacilityMasterFromKintone({ isManual: false });
      assert.strictEqual(boundaryPassRes.synced, true, '既存10件→kintone5件（ちょうど半分）は更新されること');
      assert.strictEqual(boundaryPassRes.deletedCount, 5);

      recordPass(
        '改善1-3 取得件数急減ガード・削除件数カウント・Slack件数状態のみ通知',
        '既存キー付き20件→kintone有効5件で無変更中断＆Slackへ件数と状態のみ通知（施設名非出力）、20件→18件では更新＆deletedCount=2、10件未満の初期状態では誤停止しないこと'
      );
    }

    // ------------------------------------------------------------------------
    // 1-4. $id ページングと重複判定: レコード番号がアプリコード付き（FAC-501等）でも正常動作
    // ------------------------------------------------------------------------
    {
      const makePrefixedRec = (idNum, overrides) => ({
        $id: { value: String(idNum) },
        レコード番号: { value: `FAC-${idNum}` },
        更新用キー: { value: `KEY-APP-${String(idNum).padStart(4, '0')}` },
        施設名: { value: `ダミーアプリコード病院${idNum}` },
        住所: { value: `ダミー住所${idNum}` },
        FAX番号: { value: `0952-40-${String(idNum).padStart(4, '0')}` },
        ...(overrides || {}),
      });

      const page1 = Array.from({ length: 500 }, (_, i) => makePrefixedRec(i + 1));
      // 2ページ目には FAC-501 / FAC-505 / FAC-502 を配置し、同一キー重複時に大きい $id (505) が採られることも確認
      const page2 = [
        makePrefixedRec(501, { 更新用キー: { value: 'KEY-DUP-APP' }, 施設名: { value: 'ダミー旧重複病院501' } }),
        makePrefixedRec(505, { 更新用キー: { value: 'KEY-DUP-APP' }, 施設名: { value: 'ダミー最新重複病院505' } }),
        makePrefixedRec(502, { 更新用キー: { value: 'KEY-DUP-APP' }, 施設名: { value: 'ダミー中間重複病院502' } }),
      ];
      let prefCalls = 0;
      state.kintoneGetHandler = (url) => {
        prefCalls++;
        const decodedUrl = decodeURIComponent(url);
        if (prefCalls === 1) {
          assert(decodedUrl.includes('$id > 0 order by $id asc limit 500'));
          return { getResponseCode: () => 200, getContentText: () => JSON.stringify({ records: page1 }) };
        }
        if (prefCalls === 2) {
          assert(decodedUrl.includes('$id > 500 order by $id asc limit 500'));
          return { getResponseCode: () => 200, getContentText: () => JSON.stringify({ records: page2 }) };
        }
        return { getResponseCode: () => 200, getContentText: () => JSON.stringify({ records: [] }) };
      };

      const fetched = sandbox.fetchAllFacilityMasterRecordsFromKintone();
      assert.strictEqual(prefCalls, 2, 'レコード番号が FAC-501 形式でも $id で2ページ目を取得できること');
      assert.strictEqual(fetched.length, 503);
      assert.strictEqual(fetched[500].recordId, '501');

      const merged = sandbox.mergeFacilityMasterRows([], fetched);
      const dupRow = merged.rows.find((r) => r[0] === 'KEY-DUP-APP');
      assert(dupRow, '重複キー KEY-DUP-APP の統合行が存在すること');
      assert.strictEqual(dupRow[1], 'ダミー最新重複病院505', '重複キーでは順序に依らず大きい $id (505) が採用されること');

      // 生APIオブジェクトを直接 mergeFacilityMasterRows へ渡した場合も $id 優先で比較されること
      const rawMerged = sandbox.mergeFacilityMasterRows([], [
        makePrefixedRec(505, { 更新用キー: { value: 'KEY-RAW-DUP' }, 施設名: { value: '生API最新病院505' } }),
        makePrefixedRec(501, { 更新用キー: { value: 'KEY-RAW-DUP' }, 施設名: { value: '生API旧病院501' } }),
      ]);
      assert.strictEqual(rawMerged.rows.length, 1);
      assert.strictEqual(rawMerged.rows[0][1], '生API最新病院505', '生API形式でもアプリコード付きレコード番号に邪魔されず大きい $id を採ること');

      recordPass(
        '改善1-4 $idページングとアプリコード付きレコード番号時の重複最新採用',
        'モックのレコード番号がFAC-501形式でも$idクエリで2ページ目を取得し、重複キーでは$idが大きいレコードを正しく採用すること'
      );
    }

    // ------------------------------------------------------------------------
    // 1-5. 手動仮登録行統合時の住所・FAX引き継ぎ（kintone側が空なら引き継ぎ、値があればkintone優先）
    // ------------------------------------------------------------------------
    {
      const existingRows = [
        ['', 'ダミー引継クリニック', '手動ダミー住所1', '0952-88-1111', '引継略称1', '引継略称2', ''],
        ['', 'ダミー優先クリニック', '手動ダミー住所2', '0952-88-2222', '優先略称1', '', ''],
      ];
      const kintoneRecs = [
        {
          $id: { value: '601' },
          更新用キー: { value: 'KEY-INH-01' },
          施設名: { value: '医療法人ダミー会 ダミー引継クリニック' },
          住所: { value: '' },
          FAX番号: { value: '' },
        },
        {
          $id: { value: '602' },
          更新用キー: { value: 'KEY-INH-02' },
          施設名: { value: '医療法人ダミー会 ダミー優先クリニック' },
          住所: { value: 'kintone正式住所2' },
          FAX番号: { value: '0952-77-2222' },
        },
      ];

      const merged = sandbox.mergeFacilityMasterRows(existingRows, kintoneRecs);
      assert.strictEqual(merged.rows.length, 2, '手動仮登録2行がそれぞれ統合され重複解消されること');
      assert.deepStrictEqual(
        Array.from(merged.rows[0]),
        ['KEY-INH-01', '医療法人ダミー会 ダミー引継クリニック', '手動ダミー住所1', '0952-88-1111', '引継略称1', '引継略称2', ''],
        'kintone側の住所・FAXが空のとき、手動行の住所・FAX・別名の3つとも残ること'
      );
      assert.deepStrictEqual(
        Array.from(merged.rows[1]),
        ['KEY-INH-02', '医療法人ダミー会 ダミー優先クリニック', 'kintone正式住所2', '0952-77-2222', '優先略称1', '', ''],
        'kintone側に住所・FAXがあるときはkintone側を優先し、手動行の別名は引き継がれること'
      );

      recordPass(
        '改善1-5 手動仮登録行統合時の住所・FAX引き継ぎとkintone優先',
        '手動行（住所・FAX・別名あり）と住所・FAX空のkintone行の統合で3項目すべてが残り、kintone側に値がある場合はkintone側が優先されること'
      );
    }

    // ------------------------------------------------------------------------
    // 1-6. 取得項目から使っていない「法人名・会社名」を除外（定数自体は後方互換のため維持）
    // ------------------------------------------------------------------------
    {
      let capturedDecodedUrl = '';
      state.kintoneGetHandler = (url) => {
        capturedDecodedUrl = decodeURIComponent(url);
        return {
          getResponseCode: () => 200,
          getContentText: () =>
            JSON.stringify({
              records: [
                {
                  $id: { value: '701' },
                  更新用キー: { value: 'KEY-NOCORP-01' },
                  施設名: { value: 'ダミー法人除外病院' },
                  住所: { value: 'ダミー住所701' },
                  FAX番号: { value: '0952-70-0701' },
                },
              ],
            }),
        };
      };

      const recs = sandbox.fetchAllFacilityMasterRecordsFromKintone();
      assert.strictEqual(recs.length, 1);
      assert.strictEqual(recs[0].lookupKey, 'KEY-NOCORP-01');
      assert(!capturedDecodedUrl.includes('法人名・会社名'), '取得URLに「法人名・会社名」が含まれないこと');
      assert(!capturedDecodedUrl.includes('fields[5]='), '不要な6項目目が指定されないこと');
      ['fields[0]=$id', 'fields[1]=更新用キー', 'fields[2]=施設名', 'fields[3]=住所', 'fields[4]=FAX番号'].forEach(
        (pair) => {
          assert(capturedDecodedUrl.includes(pair), `取得URLに必要な項目 ${pair} が含まれること`);
        }
      );
      assert.strictEqual(
        santeConfigB1.KINTONE.MASTER_FIELD_CODES.CORP_NAME,
        '法人名・会社名',
        'MASTER_FIELD_CODES.CORP_NAME 定数自体は後方互換のため残っていること'
      );

      recordPass(
        '改善1-6 施設マスター取得fieldsからの「法人名・会社名」除外',
        '取得URLに「法人名・会社名」が含まれず必要5項目（$id・更新用キー・施設名・住所・FAX番号）のみで取得でき、定数自体は維持されること'
      );
    }
  } finally {
    state.lockBusy = prevLockBusyB1;
    state.kintoneGetHandler = prevKintoneGetHandlerB1;
    if (prevMasterTokenB1 !== undefined) state.props.KINTONE_API_TOKEN_MASTER = prevMasterTokenB1;
    else delete state.props.KINTONE_API_TOKEN_MASTER;
    if (prevMasterAppIdB1 !== undefined) state.props.KINTONE_MASTER_APP_ID = prevMasterAppIdB1;
    else delete state.props.KINTONE_MASTER_APP_ID;
  }
}

// ============================================================================
// 4-20. 改善対応第2回: 台帳→kintone 同期・夜間自動同期仕上げ＋施設マスター急減安全通知（2-1〜2-6）
// ============================================================================
{
  const santeConfigB2 = vm.runInContext('SANTE_CONFIG', sandbox);
  const fcB2 = santeConfigB2.KINTONE.FIELD_CODES;
  const rsB2 = santeConfigB2.REPLY_STATUS;
  const shB2 = santeConfigB2.SHEETS;

  const makeRowB2 = (recordId, opts) => {
    const o = opts || {};
    return [
      String(recordId),
      o.visitDate || '2026/10/10',
      'P-DUMMY-B2',
      'ダミー患者B2',
      '前方（紹介・受入）',
      '外来',
      'FAC-DUMMY-B2',
      'ダミー連携先病院',
      '内科',
      '',
      'ダミー相手医師',
      o.ourDept !== undefined ? o.ourDept : '内科',
      o.ourDoctor !== undefined ? o.ourDoctor : '大江健介',
      o.replyStatus !== undefined ? o.replyStatus : rsB2.UNCREATED,
      '',
      '',
      '',
      o.remarks !== undefined ? o.remarks : '',
      '2026-10-10 09:00:00',
    ];
  };

  const seedMetaB2 = (ss, recId, sheetName, base, rev) => {
    const prev = sandbox.readSyncMetaState(ss);
    const map = new Map(prev.metaMap);
    map.set(String(recId), {
      recordId: String(recId),
      ledgerSheetName: sheetName,
      ourDept: base.ourDept,
      ourDoctor: base.ourDoctor,
      replyStatus: base.replyStatus,
      remarks: base.remarks,
      revision: String(rev || '1'),
      syncedAt: '2026-10-10 09:00:00',
      status: '同期済',
      holdReason: '',
    });
    sandbox.writeSyncMetaRecordsAndCursor(ss, map, prev.resumeAfterId, prev.resumeTimestamp);
  };

  const installKintoneDbB2 = (db, onPut, onGet) => {
    state.kintoneGetHandler = (url) => {
      if (typeof onGet === 'function') onGet(url);
      const m = decodeURIComponent(url).match(/\$id in \(([^)]+)\)/);
      const ids = m ? m[1].split(',').map((s) => s.trim().replace(/^"|"$/g, '')) : [];
      const records = [];
      ids.forEach((id) => {
        const rec = db.get(id);
        if (!rec) return;
        records.push({
          $id: { value: id },
          $revision: { value: String(rec.revision || '1') },
          [fcB2.OUR_DEPT]: { value: rec.ourDept || '' },
          [fcB2.OUR_DOCTOR]: { value: rec.ourDoctor || '' },
          [fcB2.REPLY_STATUS]: { value: rec.replyStatus || '' },
          [fcB2.REMARKS]: { value: rec.remarks || '' },
        });
      });
      return {
        getResponseCode: () => 200,
        getContentText: () => JSON.stringify({ records }),
      };
    };
    state.kintoneCustomHandler = (url, options, parsedPayload) => {
      if (String((options && options.method) || '').toLowerCase() === 'put') {
        if (typeof onPut === 'function') {
          return onPut(url, options, parsedPayload, db);
        }
        const respRecs = ((parsedPayload && parsedPayload.records) || []).map((item) => {
          const cur = db.get(String(item.id));
          if (cur) {
            if (item.record[fcB2.OUR_DEPT]) cur.ourDept = item.record[fcB2.OUR_DEPT].value;
            if (item.record[fcB2.OUR_DOCTOR]) cur.ourDoctor = item.record[fcB2.OUR_DOCTOR].value;
            if (item.record[fcB2.REPLY_STATUS]) cur.replyStatus = item.record[fcB2.REPLY_STATUS].value;
            if (item.record[fcB2.REMARKS]) cur.remarks = item.record[fcB2.REMARKS].value;
            cur.revision = String(Number(cur.revision || '1') + 1);
          }
          return { id: String(item.id), revision: cur ? cur.revision : '2' };
        });
        return {
          getResponseCode: () => 200,
          getContentText: () => JSON.stringify({ records: respRecs }),
        };
      }
      return { getResponseCode: () => 200, getContentText: () => '{}' };
    };
  };

  const resetHandlersB2 = () => {
    state.kintoneGetHandler = null;
    state.kintoneCustomHandler = null;
    state.slackWebhookHandler = null;
    state.onUiAlert = null;
    state.lockBusy = false;
    state.throwOnGetUi = false;
  };

  // --------------------------------------------------------------------------
  // 2-1. 夜間自動同期 ON/OFF のスクリプトロック排他＆例外時確実解放
  // --------------------------------------------------------------------------
  {
    const savedTriggers = (state.triggers || []).slice();
    const origNewTrigger = sandbox.ScriptApp.newTrigger;
    const origDeleteTrigger = sandbox.ScriptApp.deleteTrigger;
    try {
      const ss = new MockSpreadsheet();
      state.activeSpreadsheet = ss;
      state.triggers = [
        { handlerFunction: 'runScheduledFacilityMasterSync', getHandlerFunction: () => 'runScheduledFacilityMasterSync' },
        { handlerFunction: 'runScheduledUnrepliedReminder', getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
        { handlerFunction: 'runScheduledUnrepliedReminder', getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
      ];

      // (a) ON: tryLock === false のとき LOCK_BUSY でトリガー不変（確認画面後にロック試行）
      state.lockBusy = true;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      state.uiAlertResponse = 'YES';
      const busyOn = sandbox.enableLedgerSyncNightlyTrigger({ ss });
      assert.strictEqual(busyOn.enabled, false);
      assert.strictEqual(busyOn.reason, 'LOCK_BUSY');
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 0);
      assert.strictEqual(state.triggers.length, 3, 'ロック取得不可時は夜間トリガーを作らず既存3件も変えないこと');

      // (b) ON: NO のときはロックを取らない
      state.lockBusy = false;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      state.uiAlertResponse = 'NO';
      const cancelOn = sandbox.enableLedgerSyncNightlyTrigger({ ss });
      assert.strictEqual(cancelOn.reason, 'CANCELLED');
      assert.strictEqual(state.lockTryCount, 0, '確認画面でNOのときはロックを取得しないこと');

      // (c) ON: 正常時はロック取得・解放が各1回で夜間トリガー1件、既存他トリガー3件不変
      state.lockBusy = false;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      state.uiAlertResponse = 'YES';
      const okOn = sandbox.enableLedgerSyncNightlyTrigger({ ss });
      assert.strictEqual(okOn.enabled, true);
      assert.strictEqual(okOn.triggerCount, 1);
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 1);
      assert.strictEqual(
        state.triggers.filter((t) => t.getHandlerFunction() === 'runScheduledLedgerSyncNightly').length,
        1
      );
      assert.strictEqual(state.triggers.length, 4);

      // (d) ON: newTrigger で例外が起きても finally でロックが1回解放されること
      sandbox.ScriptApp.newTrigger = () => {
        throw new Error('Simulated trigger create error');
      };
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      state.uiAlertResponse = 'YES';
      let onErr = null;
      try {
        sandbox.enableLedgerSyncNightlyTrigger({ ss });
      } catch (e) {
        onErr = e;
      }
      sandbox.ScriptApp.newTrigger = origNewTrigger;
      assert(onErr, 'トリガー作成例外が送出されること');
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 1, 'ON処理で例外が起きてもfinallyでロック解放されること');

      // 再度正常 ON して夜間トリガー1件ある状態にしてから OFF を検証
      state.uiAlertResponse = 'YES';
      sandbox.enableLedgerSyncNightlyTrigger({ ss });
      assert.strictEqual(
        state.triggers.filter((t) => t.getHandlerFunction() === 'runScheduledLedgerSyncNightly').length,
        1
      );

      // (e) OFF: tryLock === false のとき LOCK_BUSY でトリガーを消さない
      state.lockBusy = true;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      const busyOff = sandbox.disableLedgerSyncNightlyTrigger({ ss });
      assert.strictEqual(busyOff.disabled, false);
      assert.strictEqual(busyOff.deletedCount, 0);
      assert.strictEqual(busyOff.reason, 'LOCK_BUSY');
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 0);
      assert.strictEqual(
        state.triggers.filter((t) => t.getHandlerFunction() === 'runScheduledLedgerSyncNightly').length,
        1,
        'OFFでロック取得不可時は夜間トリガーを消さないこと'
      );

      // (f) OFF: deleteTrigger で例外が起きても finally でロック解放されること
      state.lockBusy = false;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      sandbox.ScriptApp.deleteTrigger = () => {
        throw new Error('Simulated trigger delete error');
      };
      let offErr = null;
      try {
        sandbox.disableLedgerSyncNightlyTrigger({ ss });
      } catch (e) {
        offErr = e;
      }
      sandbox.ScriptApp.deleteTrigger = origDeleteTrigger;
      assert(offErr);
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 1, 'OFF処理で例外が起きてもfinallyでロック解放されること');

      // (g) OFF: 正常時はロック1回取得・解放、夜間のみ削除・他3件温存
      state.lockBusy = false;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      const okOff = sandbox.disableLedgerSyncNightlyTrigger({ ss });
      assert.strictEqual(okOff.disabled, true);
      assert.strictEqual(okOff.deletedCount, 1);
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 1);
      assert.strictEqual(state.triggers.length, 3, '施設マスター1件＋リマインド2件が温存されること');
    } finally {
      sandbox.ScriptApp.newTrigger = origNewTrigger;
      sandbox.ScriptApp.deleteTrigger = origDeleteTrigger;
      state.triggers = savedTriggers;
      resetHandlersB2();
    }

    recordPass(
      '改善2-1 夜間自動同期ON/OFFのスクリプトロック排他・例外時解放',
      'ON/OFFともtryLock失敗時はLOCK_BUSYでトリガー不変、正常時はロック取得・解放各1回、例外時もfinallyで解放され既存他トリガーに触れないこと'
    );
  }

  // --------------------------------------------------------------------------
  // 2-2. 夜間自動同期異常終了時のSlack通知から includeStack を除外
  // --------------------------------------------------------------------------
  {
    const savedSlackUrl = state.props.SLACK_WEBHOOK_URL;
    try {
      state.props.SLACK_WEBHOOK_URL = 'https://hooks.slack.com/services/T000/B000/NIGHTLY-B2';
      state.httpRequests.length = 0;
      state.logs.length = 0;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;

      const brokenSs = {
        getSheets: () => {
          const e = new Error('DUMMY_INTERNAL_ERR_SECRET_PATIENT_999');
          e.stack = 'Error: DUMMY_INTERNAL_ERR_SECRET_PATIENT_999\n    at brokenGetSheets (Code.js:1:1)';
          throw e;
        },
        getSheetByName: () => null,
      };
      const errRes = sandbox.runScheduledLedgerSyncNightly({ ss: brokenSs });
      assert.strictEqual(errRes.reason, 'UNEXPECTED_ERROR');
      assert.strictEqual(errRes.notified, true);
      assert.strictEqual(state.lockReleaseCount, 1, '異常終了時もロック解放されること');

      const slackReqs = state.httpRequests.filter((r) => r.url.includes('hooks.slack.com'));
      assert.strictEqual(slackReqs.length, 1, 'sendLedgerSyncNightlySlackSafe で異常終了通知が1件送られること');
      const payloadStr = JSON.stringify(slackReqs[0].parsedPayload);
      assert(
        payloadStr.includes('夜間自動同期の処理中に予期せぬエラーが発生したため停止しました（詳細は管理者が確認してください）。'),
        '異常終了通知の本文が平易な案内文になっていること'
      );
      assert(!payloadStr.includes('includeStack'), '異常終了通知本文に includeStack が含まれないこと');
      assert(
        !payloadStr.includes('DUMMY_INTERNAL_ERR_SECRET_PATIENT_999') && !payloadStr.includes('at brokenGetSheets'),
        '通知に例外メッセージ・スタックトレース・患者情報が含まれないこと'
      );
      const logStr = state.logs.join('\n');
      assert(!logStr.includes('DUMMY_INTERNAL_ERR_SECRET_PATIENT_999') && !logStr.includes('at brokenGetSheets'));
    } finally {
      state.props.SLACK_WEBHOOK_URL = savedSlackUrl;
      resetHandlersB2();
    }

    recordPass(
      '改善2-2 夜間自動同期異常終了Slack通知からのincludeStack除去',
      '異常終了時のSlack通知がsendLedgerSyncNightlySlackSafeで1件送信され、本文にincludeStack・スタック・応答本文・患者情報が含まれないこと'
    );
  }

  // --------------------------------------------------------------------------
  // 2-3. 基準作成・手動同期: YES後にロック取得→最新再読込→書込/送信→解放（確認中の変更に対応）
  // --------------------------------------------------------------------------
  {
    try {
      // (A) createLedgerSyncBaselineManual
      const ssBase = new MockSpreadsheet();
      state.activeSpreadsheet = ssBase;
      const ledgerBase = sandbox.getOrCreateLedgerSheet(2026, ssBase);
      ledgerBase.getRange(2, 1, 1, 19).setValues([
        makeRowB2('2301', { ourDept: '内科', ourDoctor: '大江健介', remarks: '一致メモ' }),
      ]);
      const dbBase = new Map([
        ['2301', { revision: '1', ourDept: '内科', ourDoctor: '大江健介', replyStatus: rsB2.UNCREATED, remarks: '一致メモ' }],
      ]);
      installKintoneDbB2(dbBase);

      // (A-1) 確認画面時点ではロック未取得、NO では tryLock 0 回
      let lockTryAtAlertBase = -1;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      state.uiAlertResponse = 'NO';
      state.onUiAlert = () => {
        lockTryAtAlertBase = state.lockTryCount;
      };
      const baseNo = sandbox.createLedgerSyncBaselineManual({ ss: ssBase });
      assert.strictEqual(baseNo.reason, 'CANCELLED');
      assert.strictEqual(lockTryAtAlertBase, 0, '基準作成の確認画面表示時点でロック未取得であること');
      assert.strictEqual(state.lockTryCount, 0, '基準作成でNOのときはtryLockが呼ばれないこと');

      // (A-2) YES のあとロック取得不可時は LOCK_BUSY で同期メタ未書込
      state.lockBusy = true;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      state.onUiAlert = () => {
        lockTryAtAlertBase = state.lockTryCount;
      };
      state.uiAlertResponse = 'YES';
      const baseBusy = sandbox.createLedgerSyncBaselineManual({ ss: ssBase });
      assert.strictEqual(baseBusy.reason, 'LOCK_BUSY');
      assert.strictEqual(lockTryAtAlertBase, 0);
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 0);
      assert.strictEqual(ssBase.getSheetByName(shB2.SYNC_META), null, 'LOCK_BUSY時は同期メタを書かないこと');

      // (A-3) 確認画面の間に台帳が編集されて不一致に変わった場合、YES後の再読込で登録せず上書きしない
      state.lockBusy = false;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      state.uiAlertResponse = 'YES';
      state.onUiAlert = () => {
        assert.strictEqual(state.lockTryCount, 0, '確認画面時点ではロック未取得であること');
        ledgerBase.getRange(2, 18).setValue('確認中に変更されたメモ');
      };
      const baseChanged = sandbox.createLedgerSyncBaselineManual({ ss: ssBase });
      assert.strictEqual(baseChanged.created, false);
      assert.strictEqual(baseChanged.reason, 'NO_CANDIDATES', '確認中に不一致へ変わった行を古い結果で基準登録しないこと');
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 1);
      assert.strictEqual(ssBase.getSheetByName(shB2.SYNC_META), null);

      // (A-4) 一致状態に戻して正常 YES → 確認時は未取得、YES後にロック取得・再読込・登録・解放
      ledgerBase.getRange(2, 18).setValue('一致メモ');
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      let getCountBeforeAlert = 0;
      let getCountTotal = 0;
      installKintoneDbB2(dbBase, null, () => {
        getCountTotal++;
      });
      state.onUiAlert = () => {
        assert.strictEqual(state.lockTryCount, 0);
        getCountBeforeAlert = getCountTotal;
      };
      state.uiAlertResponse = 'YES';
      const baseOk = sandbox.createLedgerSyncBaselineManual({ ss: ssBase });
      assert.strictEqual(baseOk.created, true);
      assert.strictEqual(baseOk.createdCount, 1);
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 1);
      assert(getCountTotal > getCountBeforeAlert, 'YES・ロック取得後に最新状態を読み直していること');

      // (B) runLedgerSyncManual
      const ssMan = new MockSpreadsheet();
      state.activeSpreadsheet = ssMan;
      const ledgerMan = sandbox.getOrCreateLedgerSheet(2026, ssMan);
      const baseVal = { ourDept: '内科', ourDoctor: '大江健介', replyStatus: rsB2.UNCREATED, remarks: '' };
      ledgerMan.getRange(2, 1, 1, 19).setValues([
        makeRowB2('2311', { ourDept: '脳神経内科外科', ourDoctor: '田中淳', remarks: '手動修正' }),
      ]);
      const dbMan = new Map([['2311', { revision: '1', ...baseVal }]]);
      seedMetaB2(ssMan, '2311', ledgerMan.getName(), baseVal, '1');
      installKintoneDbB2(dbMan);

      // (B-1) 確認画面時点でロック未取得、NO では tryLock 0 回・PUT 0 回
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      state.httpRequests.length = 0;
      let lockTryAtAlertMan = -1;
      state.onUiAlert = () => {
        lockTryAtAlertMan = state.lockTryCount;
      };
      state.uiAlertResponse = 'NO';
      const manNo = sandbox.runLedgerSyncManual({ ss: ssMan });
      assert.strictEqual(manNo.reason, 'CANCELLED');
      assert.strictEqual(lockTryAtAlertMan, 0);
      assert.strictEqual(state.lockTryCount, 0, '手動同期でNOのときはtryLockが呼ばれないこと');
      assert.strictEqual(
        state.httpRequests.filter((r) => String((r.options && r.options.method) || '').toLowerCase() === 'put').length,
        0
      );

      // (B-2) YES 後にロック不可 → LOCK_BUSY・PUT 0 回
      state.lockBusy = true;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      state.httpRequests.length = 0;
      state.onUiAlert = () => {
        assert.strictEqual(state.lockTryCount, 0);
      };
      state.uiAlertResponse = 'YES';
      const manBusy = sandbox.runLedgerSyncManual({ ss: ssMan });
      assert.strictEqual(manBusy.reason, 'LOCK_BUSY');
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 0);
      assert.strictEqual(
        state.httpRequests.filter((r) => String((r.options && r.options.method) || '').toLowerCase() === 'put').length,
        0
      );

      // (B-3) 確認画面の間に別プロセスが先に同期完了（基準＋kintone更新済）→ YES後の再読込で NO_ACTION_NEEDED・PUT 0 回
      state.lockBusy = false;
      state.lockTryCount = 0;
      state.lockReleaseCount = 0;
      state.httpRequests.length = 0;
      state.onUiAlert = () => {
        assert.strictEqual(state.lockTryCount, 0);
        const syncedState = { ourDept: '脳神経内科外科', ourDoctor: '田中淳', replyStatus: rsB2.UNCREATED, remarks: '手動修正' };
        dbMan.set('2311', { revision: '2', ...syncedState });
        seedMetaB2(ssMan, '2311', ledgerMan.getName(), syncedState, '2');
      };
      state.uiAlertResponse = 'YES';
      const manAlreadyDone = sandbox.runLedgerSyncManual({ ss: ssMan });
      assert.strictEqual(manAlreadyDone.reason, 'NO_ACTION_NEEDED', '確認中に他処理が基準とkintoneを更新済みなら古い結果で再送しないこと');
      assert.strictEqual(state.lockTryCount, 1);
      assert.strictEqual(state.lockReleaseCount, 1);
      assert.strictEqual(
        state.httpRequests.filter((r) => String((r.options && r.options.method) || '').toLowerCase() === 'put').length,
        0
      );
    } finally {
      resetHandlersB2();
    }

    recordPass(
      '改善2-3 基準作成・手動同期のYES後ロック取得・最新再読込・解放',
      '確認画面時点ではロック未取得・NOではtryLock不呼出・YES後にロック取得不可時はLOCK_BUSYで無書込/無送信・確認中に状態が変わってもYES後の再読込結果で判断しfinallyで解放されること'
    );
  }

  // --------------------------------------------------------------------------
  // 2-4. 手動同期の270秒計測開始をYES後（ロック取得直後）に移動
  // --------------------------------------------------------------------------
  {
    try {
      const ss = new MockSpreadsheet();
      state.activeSpreadsheet = ss;
      const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
      const base = { ourDept: '内科', ourDoctor: '大江健介', replyStatus: rsB2.UNCREATED, remarks: '' };
      ledger.getRange(2, 1, 2, 19).setValues([
        makeRowB2('2401', { ourDept: '脳神経内科外科', ourDoctor: '田中淳', remarks: '計測テスト1' }),
        makeRowB2('2402', { ourDept: '脳神経内科外科', ourDoctor: '田中淳', remarks: '計測テスト2' }),
      ]);
      const db = new Map([
        ['2401', { revision: '1', ...base }],
        ['2402', { revision: '1', ...base }],
      ]);
      seedMetaB2(ss, '2401', ledger.getName(), base, '1');
      seedMetaB2(ss, '2402', ledger.getName(), base, '1');
      installKintoneDbB2(db);

      // (a) 確認画面の間に300秒進めても、YES後に計測開始されるため時間切れせず全2件送信されること
      let fakeNow = 2000000;
      state.onUiAlert = () => {
        fakeNow += 300 * 1000; // 300秒経過（270秒超過相当）
      };
      state.uiAlertResponse = 'YES';
      const resNoTimeout = sandbox.runLedgerSyncManual({ ss, nowFn: () => fakeNow, chunkSize: 1 });
      assert.strictEqual(resNoTimeout.interrupted, false, '確認画面で300秒経過してもYES後の送信が時間切れにならないこと');
      assert.strictEqual(resNoTimeout.syncedCount, 2);
      assert.strictEqual(resNoTimeout.reason, 'OK');

      // (b) YES後の送信中に275秒進めたときは従来どおり270秒中断して再開位置を保存すること
      ledger.getRange(2, 18).setValue('再開テスト1');
      ledger.getRange(3, 18).setValue('再開テスト2');
      state.onUiAlert = null;
      fakeNow = 3000000;
      installKintoneDbB2(db, (url, options, parsedPayload, map) => {
        fakeNow += 275 * 1000;
        const respRecs = parsedPayload.records.map((item) => {
          const cur = map.get(String(item.id));
          cur.remarks = item.record[fcB2.REMARKS].value;
          cur.revision = String(Number(cur.revision) + 1);
          return { id: String(item.id), revision: cur.revision };
        });
        return { getResponseCode: () => 200, getContentText: () => JSON.stringify({ records: respRecs }) };
      });
      state.uiAlertResponse = 'YES';
      const resTimeout = sandbox.runLedgerSyncManual({ ss, nowFn: () => fakeNow, chunkSize: 1 });
      assert.strictEqual(resTimeout.interrupted, true, 'YES後に270秒を超えたら中断すること');
      assert.strictEqual(resTimeout.reason, 'INTERRUPTED_TIME_BUDGET');
      assert.strictEqual(resTimeout.syncedCount, 1);
      assert.strictEqual(resTimeout.remainingCount, 1);
      assert.strictEqual(sandbox.readSyncMetaState(ss).resumeAfterId, '2401', '再開位置がL2に保存されること');
    } finally {
      resetHandlersB2();
    }

    recordPass(
      '改善2-4 手動同期の270秒計測開始をYES後へ移動',
      '確認画面中に300秒経過してもYES後の送信が時間切れにならず、YES後に270秒を超過したときは従来どおり中断して再開位置を保存すること'
    );
  }

  // --------------------------------------------------------------------------
  // 2-5. チャンク送信直前の台帳読み直しを対象行のみに限定（行ずれ・重複ID増加時は安全フォールバック）
  // --------------------------------------------------------------------------
  {
    try {
      // (a) 通常時: ずれなし・重複なしなら対象行だけ全列読取し、全件フォールバックせずに正しく送信する
      const ss = new MockSpreadsheet();
      state.activeSpreadsheet = ss;
      const ledger = sandbox.getOrCreateLedgerSheet(2026, ss);
      const base = { ourDept: '内科', ourDoctor: '大江健介', replyStatus: rsB2.UNCREATED, remarks: '' };
      ledger.getRange(2, 1, 5, 19).setValues([
        makeRowB2('2501', base),
        makeRowB2('2502', { ourDept: '脳神経内科外科', ourDoctor: '田中淳', remarks: '対象行のみ送信' }),
        makeRowB2('2503', base),
        makeRowB2('2504', base),
        makeRowB2('2505', base),
      ]);
      const db = new Map();
      ['2501', '2502', '2503', '2504', '2505'].forEach((id) => {
        db.set(id, { revision: '1', ...base });
        seedMetaB2(ss, id, ledger.getName(), base, '1');
      });

      // readFreshLedgerSyncRowsForChunk 単体検証（全列読取は row 3 の1行だけ）
      const rangeReads = [];
      const origGetRange = ledger.getRange.bind(ledger);
      ledger.getRange = (r, c, nr, nc) => {
        if (typeof r === 'number') {
          rangeReads.push({ r, c, nr: nr || 1, nc: nc || 1 });
        }
        return origGetRange(r, c, nr, nc);
      };
      const directFresh = sandbox.readFreshLedgerSyncRowsForChunk(ss, [
        { rowEntry: { sheetName: ledger.getName(), rowNumber: 3, recordId: '2502' } },
      ]);
      ledger.getRange = origGetRange;

      assert.strictEqual(directFresh.usedFullScanFallback, false, '通常時は全件スキャンへフォールバックしないこと');
      assert(directFresh.rowByIdMap.has('2502'));
      const fullWidthReads = rangeReads.filter((x) => x.nc > 1);
      assert.strictEqual(fullWidthReads.length, 1, '全列読取は対象行の1回だけであること');
      assert.strictEqual(fullWidthReads[0].r, 3, '対象行(3行目)のみ読むこと');
      assert.strictEqual(fullWidthReads[0].nr, 1, '1行分だけ読むこと');

      // E2E 手動同期でも正常に 2502 が送信されること
      installKintoneDbB2(db);
      state.uiAlertResponse = 'YES';
      const normalRes = sandbox.runLedgerSyncManual({ ss });
      assert.strictEqual(normalRes.syncedCount, 1);
      assert.strictEqual(db.get('2502').ourDoctor, '田中淳');

      // (b) 行ずれ: 対象行(row 3)のA列が別ID('2505')へずれたとき、全件フォールバックして別行の値を誤送信しない
      const ssShift = new MockSpreadsheet();
      state.activeSpreadsheet = ssShift;
      const ledgerShift = sandbox.getOrCreateLedgerSheet(2026, ssShift);
      ledgerShift.getRange(2, 1, 2, 19).setValues([
        makeRowB2('2511', { ourDept: '脳神経内科外科', ourDoctor: '田中淳', remarks: '2511の修正' }),
        makeRowB2('2512', { ourDept: '整形外科', ourDoctor: '矢野勝巳', remarks: '2512の別データ' }),
      ]);
      const dbShift = new Map([
        ['2511', { revision: '1', ...base }],
        ['2512', { revision: '1', ...base }],
      ]);
      seedMetaB2(ssShift, '2511', ledgerShift.getName(), base, '1');
      seedMetaB2(ssShift, '2512', ledgerShift.getName(), base, '1');

      // row 2 に本来 2511 があったが、直前に 2511 が消えて 2512 が row 2 へ詰まった状態を模す
      const shiftRowsBefore = ledgerShift.getRange(2, 1, 2, 19).getValues();
      ledgerShift.getRange(2, 1, 1, 19).setValues([shiftRowsBefore[1]]); // row 2 = 2512
      ledgerShift.getRange(3, 1, 1, 19).clearContent();
      const shiftCheck = sandbox.readFreshLedgerSyncRowsForChunk(ssShift, [
        { rowEntry: { sheetName: ledgerShift.getName(), rowNumber: 2, recordId: '2511' } },
      ]);
      assert.strictEqual(shiftCheck.usedFullScanFallback, true, 'A列ID不一致の行ずれ時は全件フォールバックすること');
      assert.strictEqual(shiftCheck.fallbackReason, 'ROW_ID_MISMATCH');
      assert.strictEqual(shiftCheck.rowByIdMap.has('2511'), false, 'ずれた別行(2512)を2511として返さないこと');

      // 送信直前（チャンク再読込の直前）に行がずれても 2512 の値を 2511 へ誤送信しないこと（E2E）
      ledgerShift.getRange(2, 1, 2, 19).setValues(shiftRowsBefore);
      let getStep = 0;
      installKintoneDbB2(dbShift, null, () => {
        getStep++;
        // 1回目=確認前、2回目=YES後再読込、3回目=チャンク直前kintone GET（直前の台帳読込より前→2回目の直後にずらす）
        if (getStep === 2) {
          ledgerShift.getRange(2, 1, 1, 19).setValues([shiftRowsBefore[1]]);
          ledgerShift.getRange(3, 1, 1, 19).clearContent();
        }
      });
      state.uiAlertResponse = 'YES';
      const shiftE2e = sandbox.runLedgerSyncManual({ ss: ssShift });
      assert.strictEqual(dbShift.get('2511').ourDoctor, '大江健介', '行ずれで消えた2511へ別行2512の値を誤送信しないこと');
      assert.strictEqual(shiftE2e.heldCount >= 1, true, '行ずれで消えた2511は保留になること');

      // (c) 送信直前に同じレコードIDの行が別行へ増えたとき: 送らず保留になること
      const ssDup = new MockSpreadsheet();
      state.activeSpreadsheet = ssDup;
      const ledgerDup = sandbox.getOrCreateLedgerSheet(2026, ssDup);
      ledgerDup.getRange(2, 1, 2, 19).setValues([
        makeRowB2('2521', { ourDept: '脳神経内科外科', ourDoctor: '田中淳', remarks: '重複対象' }),
        makeRowB2('2522', { ourDept: '整形外科', ourDoctor: '矢野勝巳', remarks: '正常対象' }),
      ]);
      const dbDup = new Map([
        ['2521', { revision: '1', ...base }],
        ['2522', { revision: '1', ...base }],
      ]);
      seedMetaB2(ssDup, '2521', ledgerDup.getName(), base, '1');
      seedMetaB2(ssDup, '2522', ledgerDup.getName(), base, '1');

      let dupGetStep = 0;
      installKintoneDbB2(dbDup, null, () => {
        dupGetStep++;
        if (dupGetStep === 2) {
          // YES後再読込の直後・チャンク送信直前に同一ID '2521' の行を末尾へ追加
          ledgerDup.getRange(4, 1, 1, 19).setValues([
            makeRowB2('2521', { ourDept: '内科', ourDoctor: '村山賢一郎', remarks: '後発重複行' }),
          ]);
        }
      });
      state.uiAlertResponse = 'YES';
      const dupE2e = sandbox.runLedgerSyncManual({ ss: ssDup });
      assert.strictEqual(dbDup.get('2521').ourDoctor, '大江健介', '送信前に重複IDが増えた2521は送信されないこと');
      assert.strictEqual(dbDup.get('2522').ourDoctor, '矢野勝巳', '重複していない2522は正常送信されること');
      assert.strictEqual(dupE2e.syncedCount, 1);
      assert.strictEqual(dupE2e.heldCount, 1, '重複IDが増えた2521は保留になること');
      assert.strictEqual(sandbox.readSyncMetaState(ssDup).metaMap.get('2521').status, '保留');
    } finally {
      resetHandlersB2();
    }

    recordPass(
      '改善2-5 チャンク直前の対象行ピンポイント再読込・行ずれ/重複ID安全フォールバック',
      '通常時は対象行のみ全列読取で正しく送信し、行ずれ時はID照合で全件フォールバックして誤送信を防ぎ、送信前に同一ID行が増えた場合は送らず保留になること'
    );
  }

  // --------------------------------------------------------------------------
  // 2-6. 施設マスター急減警告の安全Slack送信（HTTPエラー応答本文・例外メッセージ非出力）
  // --------------------------------------------------------------------------
  {
    const prevMasterToken = state.props.KINTONE_API_TOKEN_MASTER;
    const prevSlackUrl = state.props.SLACK_WEBHOOK_URL;
    try {
      state.props.KINTONE_API_TOKEN_MASTER = 'dummy-master-token-b2-6';
      state.props.SLACK_WEBHOOK_URL = 'https://hooks.slack.com/services/T000/B000/FAC-B2';

      const makeRows20 = () =>
        Array.from({ length: 20 }, (_, i) => {
          const n = String(i + 1).padStart(2, '0');
          return [`FAC-S${n}`, `ダミー安全保護病院${n}`, `ダミー住所${n}`, `0952-60-00${n}`, `安全略称${n}`, '', ''];
        });
      const makeRecs5 = () =>
        Array.from({ length: 5 }, (_, i) => {
          const n = String(i + 1).padStart(2, '0');
          return {
            $id: { value: String(i + 1) },
            更新用キー: { value: `FAC-S${n}` },
            施設名: { value: `ダミー安全保護病院${n}` },
            住所: { value: `ダミー住所${n}` },
            FAX番号: { value: `0952-60-00${n}` },
          };
        });

      const ss = new MockSpreadsheet();
      state.activeSpreadsheet = ss;
      sandbox.setupAllSheets();
      const masterSheet = ss.getSheetByName('施設マスター');
      const rows20 = makeRows20();
      masterSheet.getRange(2, 1, 20, 7).setValues(rows20);

      state.kintoneGetHandler = () => ({
        getResponseCode: () => 200,
        getContentText: () => JSON.stringify({ records: makeRecs5() }),
      });

      // (a) Slack が HTTP 500 + ダミー応答本文を返してもログに応答本文が出ないこと
      state.httpRequests.length = 0;
      state.logs.length = 0;
      state.slackWebhookHandler = () => ({
        getResponseCode: () => 500,
        getContentText: () => 'DUMMY_SLACK_ERROR_BODY',
      });

      const dropRes = sandbox.syncFacilityMasterFromKintone({ isManual: false, ss });
      assert.strictEqual(dropRes.synced, false);
      assert.strictEqual(dropRes.reason, 'SUDDEN_DROP_GUARD');
      assert.deepStrictEqual(
        masterSheet.getRange(2, 1, 20, 7).getValues(),
        rows20,
        '急減中断時に既存シートが変わらないこと'
      );

      const slackReqs = state.httpRequests.filter((r) => r.url.includes('hooks.slack.com'));
      assert.strictEqual(slackReqs.length, 1, '急減警告のSlack通知が1件送られること');
      const slackPayloadStr = JSON.stringify(slackReqs[0].parsedPayload);
      assert(
        slackPayloadStr.includes('ABORTED_SUDDEN_DROP') &&
          slackPayloadStr.includes('20') &&
          slackPayloadStr.includes('5') &&
          slackPayloadStr.includes('15'),
        '急減警告Slack通知に状態(ABORTED_SUDDEN_DROP)と件数(20/5/15)が含まれること'
      );
      assert(!slackPayloadStr.includes('ダミー安全保護病院'), '通知に施設名が含まれないこと');

      const logsText500 = state.logs.join('\n');
      assert(!logsText500.includes('DUMMY_SLACK_ERROR_BODY'), 'Slackエラー応答本文がログに含まれないこと');
      assert(logsText500.includes('HTTP 500'), 'ログにはHTTPステータス番号のみ記録されること');

      // (b) Slack 送信時に例外が起きても、ログにはエラー名のみが出てメッセージやスタックは出ないこと
      state.logs.length = 0;
      state.slackWebhookHandler = () => {
        const e = new TypeError('DUMMY_SLACK_THROW_SECRET_MSG');
        e.stack = 'TypeError: DUMMY_SLACK_THROW_SECRET_MSG\n    at mockSlackThrow (mock:1:1)';
        throw e;
      };
      const dropThrowRes = sandbox.syncFacilityMasterFromKintone({ isManual: false, ss });
      assert.strictEqual(dropThrowRes.synced, false);
      assert.strictEqual(dropThrowRes.reason, 'SUDDEN_DROP_GUARD');
      const logsTextThrow = state.logs.join('\n');
      assert(logsTextThrow.includes('TypeError'), '例外時はエラー名がログに記録されること');
      assert(
        !logsTextThrow.includes('DUMMY_SLACK_THROW_SECRET_MSG') && !logsTextThrow.includes('at mockSlackThrow'),
        '例外メッセージやスタックがログに含まれないこと'
      );
    } finally {
      resetHandlersB2();
      if (prevMasterToken !== undefined) state.props.KINTONE_API_TOKEN_MASTER = prevMasterToken;
      else delete state.props.KINTONE_API_TOKEN_MASTER;
      if (prevSlackUrl !== undefined) state.props.SLACK_WEBHOOK_URL = prevSlackUrl;
      else delete state.props.SLACK_WEBHOOK_URL;
    }

    recordPass(
      '改善2-6 施設マスター急減警告の安全Slack送信（応答本文・例外詳細非出力）',
      '急減警告でSlackがHTTP 500応答本文や例外を返してもログに応答本文・例外メッセージ・スタックを出さず、通知内容は件数と状態（ABORTED_SUDDEN_DROP）のみで施設名を含まないこと'
    );
  }
}

// ============================================================================
// 4-21. 改善対応第3回: マニュアル医師人数表記・一括実行バッチ更新・重複/競合判定順（3-1〜3-3）
// ============================================================================
{
  const santeConfigB3 = vm.runInContext('SANTE_CONFIG', sandbox);
  const S_B3 = santeConfigB3.COLUMN_SYNC_STATUS;

  // --------------------------------------------------------------------------
  // 3-1. マニュアルの担当医師説明行から固定内訳「常勤7名＋非常勤6名」を除去し設定人数へ動的追従
  // --------------------------------------------------------------------------
  {
    const origDoctors = santeConfigB3.KINTONE.OUR_DOCTOR_OPTIONS;
    try {
      const rowsDefault = sandbox.buildManualSheetRows();
      const docRowDefault = rowsDefault.find((r) => String(r.colA) === '14行目: 担当医師');
      assert(docRowDefault, 'buildManualSheetRows に「14行目: 担当医師」行が存在すること');
      assert(
        !docRowDefault.colB.includes('常勤') && !docRowDefault.colB.includes('非常勤'),
        '担当医師の説明行に手書きの常勤・非常勤内訳が含まれないこと'
      );
      assert(
        docRowDefault.colB.includes(`現役${origDoctors.length}名のプルダウン。`),
        `担当医師の説明行に「現役${origDoctors.length}名のプルダウン。」が含まれること`
      );

      // 設定の医師配列を差し替えた場合も表示人数が差し替え後の人数に追従すること
      santeConfigB3.KINTONE.OUR_DOCTOR_OPTIONS = [
        'ダミー医師1',
        'ダミー医師2',
        'ダミー医師3',
        'ダミー医師4',
        'ダミー医師5',
      ];
      const rowsCustom = sandbox.buildManualSheetRows();
      const docRowCustom = rowsCustom.find((r) => String(r.colA) === '14行目: 担当医師');
      assert(
        docRowCustom && docRowCustom.colB.includes('現役5名のプルダウン。'),
        '設定の医師数を5名へ差し替えたとき「現役5名のプルダウン。」に自動追従すること'
      );
      assert(
        !docRowCustom.colB.includes('常勤') && !docRowCustom.colB.includes('非常勤'),
        '差し替え後も常勤・非常勤の固定内訳が含まれないこと'
      );
    } finally {
      santeConfigB3.KINTONE.OUR_DOCTOR_OPTIONS = origDoctors;
    }

    recordPass(
      '改善3-1 マニュアル担当医師説明行の手書き内訳除去と設定医師数への動的追従',
      'buildManualSheetRows()の担当医師説明行に常勤・非常勤の手書き内訳がなく、現役N名のプルダウン表示がSANTE_CONFIG.KINTONE.OUR_DOCTOR_OPTIONSの人数に動的追従すること'
    );
  }

  // --------------------------------------------------------------------------
  // 3-2. 一括実行 Step 2 / Step 3 のチャンク成功後入力シート更新を一括バッチ書き込み化
  // --------------------------------------------------------------------------
  {
    const setInputColB3 = (sheet, colNum, o) => {
      const vals = [
        [o.status !== undefined ? o.status : S_B3.PENDING],   // 4行目
        [o.visitDate || ''],                                   // 5行目
        [o.patientId || ''],                                   // 6行目
        [o.patientName || ''],                                 // 7行目
        [o.phase || ''],                                       // 8行目
        [o.visitType || '外来'],                               // 9行目
        [o.facilityName || ''],                                // 10行目
        [o.facilityDept || '内科'],                            // 11行目
        [o.facilityDoctor || 'ダミー医師A'],                   // 12行目
        [o.ourDept || '内科'],                                 // 13行目
        [o.ourDoctor || '大江健介'],                           // 14行目
        [Boolean(o.needFirstReport)],                          // 15行目
        [o.reportDocUrl || ''],                                // 16行目
        [Boolean(o.faxSent)],                                  // 17行目
        [o.targetRecordInfo || ''],                            // 18行目
        [o.remarks || ''],                                     // 19行目
        [o.referralDept || ''],                                // 20行目
      ];
      sheet.getRange(4, colNum, 17, 1).setValues(vals);
    };

    try {
      // (a) Step 2 (POST): 複数非連続列(C=3, E=5, F=6)を一括更新、中間列D=4は値・メモ・背景すべて不変、書き込み回数は定数回
      state.activeSpreadsheet = new MockSpreadsheet();
      sandbox.setupAllSheets();
      const ss2 = state.activeSpreadsheet;
      const input2 = ss2.getSheetByName('紹介・逆紹介入力');
      const master2 = ss2.getSheetByName('施設マスター');
      const ledger2 = ss2.getSheetByName(sandbox.getLedgerSheetName());
      master2.getRange(2, 1, 2, 7).setValues([
        ['FAC-B3-1', '○○中央病院', 'ダミー住所1', '03-0000-0001', '', '', ''],
        ['FAC-B3-2', '△△中央病院', 'ダミー住所2', '03-0000-0002', '', '', ''],
      ]);
      ledger2.getRange(2, 1, 1, 19).setValues([
        ['32001', '2026-10-01 09:00:00', '2026-10-01', 'P-3202', 'ダミー後方患者', '前方（紹介・受入）', '外来', 'FAC-B3-1', '○○中央病院', '内科', 'ダミー医師A', '内科', '大江健介', '未作成', '', '', '不要', '', '内科'],
      ]);

      // C列(3): 前方（部分一致「中央病院」→完了後もシートに残るので5行目メモ・4行目緑背景・メモ消去を確認可）
      setInputColB3(input2, 3, {
        visitDate: '2026-10-10',
        patientId: 'P-3201',
        patientName: 'ダミー前方患者C',
        phase: '前方（紹介・受入）',
        facilityName: '中央病院',
      });
      input2.getRange(4, 3).setNote('消去されるべき事前メモC');

      // D列(4): チャンクに含まれない中間列（送信結果未確認で保護された列 → 値・メモ・背景が変わらないこと）
      setInputColB3(input2, 4, {
        status: S_B3.TRANSMISSION_UNCERTAIN,
        visitDate: '2026-10-10',
        patientId: 'P-3209',
        patientName: 'ダミー非対象患者D',
        phase: '前方（紹介・受入）',
        facilityName: '○○中央病院',
      });
      input2.getRange(4, 4).setBackground('#f4cccc').setNote('非対象4行目メモD');
      input2.getRange(5, 4).setNote('非対象5行目メモD');

      // E列(5): 消込先あり後方（Step 2 完了時点で「⏳ 返書消込待ち（POST済）」になること）
      setInputColB3(input2, 5, {
        visitDate: '2026-10-12',
        patientId: 'P-3202',
        patientName: 'ダミー後方患者',
        phase: '後方（逆紹介・送出）',
        facilityName: '○○中央病院',
        targetRecordInfo: 'kintone#32001 (2026-10-01受診分)',
      });
      input2.getRange(4, 5).setNote('消去されるべき事前メモE');

      // F列(6): 前方（部分一致「中央病院」→完了後もシートに残る）
      setInputColB3(input2, 6, {
        visitDate: '2026-10-11',
        patientId: 'P-3203',
        patientName: 'ダミー前方患者F',
        phase: '前方（紹介・受入）',
        facilityName: '中央病院',
      });
      input2.getRange(4, 6).setNote('消去されるべき事前メモF');

      // Step 2 完了直後に270秒境界で安全中断させ、Step 2 の書き込み結果・回数と E列の消込待ち状態を直接確認
      let fakeNow2 = 5000000;
      let step2Active = false;
      const step2WriteCounts = { setValue: 0, setNote: 0, setBackground: 0, clearNote: 0, setValues: 0, setNotes: 0, setBackgrounds: 0 };
      const origGetRange2 = input2.getRange.bind(input2);
      input2.getRange = (...args) => {
        const rng = origGetRange2(...args);
        ['setValue', 'setNote', 'setBackground', 'clearNote', 'setValues', 'setNotes', 'setBackgrounds'].forEach((m) => {
          const origFn = rng[m].bind(rng);
          rng[m] = (...fnArgs) => {
            if (step2Active) step2WriteCounts[m]++;
            return origFn(...fnArgs);
          };
        });
        return rng;
      };
      state.kintoneCustomHandler = (url, options) => {
        if (String((options && options.method) || '').toLowerCase() === 'post') {
          step2Active = true;
          fakeNow2 += 280 * 1000; // POST 1チャンク目完了後に270秒境界で中断しStep 3へ進まないようにする
          return {
            getResponseCode: () => 200,
            getContentText: () => JSON.stringify({ ids: ['32101', '32102', '32103'], revisions: ['1', '1', '1'] }),
          };
        }
        return { getResponseCode: () => 200, getContentText: () => '{}' };
      };
      const origFlush2 = sandbox.SpreadsheetApp.flush;
      sandbox.SpreadsheetApp.flush = () => {
        step2Active = false;
        return origFlush2();
      };
      try {
        const res2 = sandbox.executeBatchProcess({ ss: ss2, nowFn: () => fakeNow2 });
        assert.strictEqual(res2.kintonePosted, 3);
        assert.strictEqual(res2.interrupted, true, 'Step 2直後に安全中断してStep 2結果を検証できること');
      } finally {
        sandbox.SpreadsheetApp.flush = origFlush2;
        input2.getRange = origGetRange2;
        state.kintoneCustomHandler = null;
      }

      // 書き込み回数が列数(3列)に比例せず定数回（単一セルAPI 0回、バッチAPIのみ）であること
      assert.strictEqual(step2WriteCounts.setValue, 0, 'Step 2 onChunkSuccess で列ごとの setValue を使わないこと');
      assert.strictEqual(step2WriteCounts.setNote, 0, 'Step 2 onChunkSuccess で列ごとの setNote を使わないこと');
      assert.strictEqual(step2WriteCounts.setBackground, 0, 'Step 2 onChunkSuccess で列ごとの setBackground を使わないこと');
      assert.strictEqual(step2WriteCounts.clearNote, 0, 'Step 2 onChunkSuccess で列ごとの clearNote を使わないこと');
      assert.strictEqual(step2WriteCounts.setValues, 1, 'Step 2 でステータス行 setValues はチャンク1回のみ');
      assert.strictEqual(step2WriteCounts.setBackgrounds, 1, 'Step 2 でステータス行 setBackgrounds はチャンク1回のみ');
      assert.strictEqual(step2WriteCounts.setNotes, 2, 'Step 2 で setNotes は5行目・4行目の計2回のみ');

      // C列・F列（通常新規POST完了）
      assert(input2.getRange(5, 3).getNote().includes('kintone登録済: レコードID #32101'));
      assert.strictEqual(input2.getRange(4, 3).getValue(), S_B3.SYNCED);
      assert.strictEqual(input2.getRange(4, 3).getBackground().toLowerCase(), '#d9ead3');
      assert.strictEqual(input2.getRange(4, 3).getNote(), '');
      assert(input2.getRange(5, 6).getNote().includes('kintone登録済: レコードID #32103'));
      assert.strictEqual(input2.getRange(4, 6).getValue(), S_B3.SYNCED);
      assert.strictEqual(input2.getRange(4, 6).getBackground().toLowerCase(), '#d9ead3');
      assert.strictEqual(input2.getRange(4, 6).getNote(), '');

      // E列（消込先あり後方 → POST済・返書消込待ち）
      assert(input2.getRange(5, 5).getNote().includes('kintone登録済: レコードID #32102'));
      assert.strictEqual(input2.getRange(4, 5).getValue(), S_B3.POSTED_AWAITING_REPLY_PUT);
      assert.strictEqual(
        input2.getRange(4, 5).getBackground().toLowerCase(),
        String(sandbox.getInputStatusCellBackground(S_B3.POSTED_AWAITING_REPLY_PUT) || '').toLowerCase()
      );
      assert.strictEqual(input2.getRange(4, 5).getNote(), '');

      // 中間列 D列(4) は値・メモ・背景色が一切変わっていないこと
      assert.strictEqual(input2.getRange(4, 4).getValue(), S_B3.TRANSMISSION_UNCERTAIN);
      assert.strictEqual(input2.getRange(4, 4).getBackground().toLowerCase(), '#f4cccc');
      assert.strictEqual(input2.getRange(4, 4).getNote(), '非対象4行目メモD');
      assert.strictEqual(input2.getRange(5, 4).getNote(), '非対象5行目メモD');

      // (b) Step 3 (PUT): 複数非連続列(C=3, E=5)を一括更新、中間列D=4は値・メモ・背景すべて不変、書き込み回数は定数回
      state.activeSpreadsheet = new MockSpreadsheet();
      sandbox.setupAllSheets();
      const ss3 = state.activeSpreadsheet;
      const input3 = ss3.getSheetByName('紹介・逆紹介入力');
      const master3 = ss3.getSheetByName('施設マスター');
      const ledger3 = ss3.getSheetByName(sandbox.getLedgerSheetName());
      master3.getRange(2, 1, 2, 7).setValues([
        ['FAC-B3-1', '○○中央病院', 'ダミー住所1', '03-0000-0001', '', '', ''],
        ['FAC-B3-2', '△△中央病院', 'ダミー住所2', '03-0000-0002', '', '', ''],
      ]);
      ledger3.getRange(2, 1, 2, 19).setValues([
        ['32201', '2026-10-01 09:00:00', '2026-10-01', 'P-3221', 'ダミー返書患者C', '前方（紹介・受入）', '外来', 'FAC-B3-1', '○○中央病院', '内科', 'ダミー医師A', '内科', '大江健介', '未作成', '', '', '不要', '', '内科'],
        ['32202', '2026-10-02 09:00:00', '2026-10-02', 'P-3222', 'ダミー返書患者E', '前方（紹介・受入）', '外来', 'FAC-B3-2', '△△中央病院', '内科', 'ダミー医師B', '内科', '大江健介', '未作成', '', '', '不要', '', '内科'],
      ]);

      // C列(3)とE列(5)は施設名「中央病院」(partial)にして完了後もシートに残して確認可能にする
      setInputColB3(input3, 3, {
        visitDate: '2026-10-15',
        patientId: 'P-3221',
        patientName: 'ダミー返書患者C',
        phase: '返書（経過・結果報告）',
        facilityName: '中央病院',
        targetRecordInfo: 'kintone#32201 (2026-10-01受診分)',
      });
      input3.getRange(18, 3).setNote('事前18行目メモC').setBackground('#fff2cc');
      input3.getRange(4, 3).setNote('消去対象4行目メモC');

      // D列(4): チャンクに含まれない中間列
      setInputColB3(input3, 4, {
        status: S_B3.TRANSMISSION_UNCERTAIN,
        visitDate: '2026-10-15',
        patientId: 'P-3229',
        patientName: 'ダミー非対象患者D3',
        phase: '返書（経過・結果報告）',
        facilityName: '中央病院',
        targetRecordInfo: 'kintone#99999 (2026-10-01受診分)',
      });
      input3.getRange(4, 4).setBackground('#f4cccc').setNote('非対象4行目メモD3');
      input3.getRange(18, 4).setBackground('#cfe2f3').setNote('非対象18行目メモD3');

      setInputColB3(input3, 5, {
        visitDate: '2026-10-16',
        patientId: 'P-3222',
        patientName: 'ダミー返書患者E',
        phase: '返書（経過・結果報告）',
        facilityName: '中央病院',
        targetRecordInfo: 'kintone#32202 (2026-10-02受診分)',
      });
      input3.getRange(18, 5).setNote('事前18行目メモE').setBackground('#fff2cc');
      input3.getRange(4, 5).setNote('消去対象4行目メモE');

      let step3Active = false;
      const step3WriteCounts = { setValue: 0, setNote: 0, setBackground: 0, clearNote: 0, setValues: 0, setNotes: 0, setBackgrounds: 0 };
      const origGetRange3 = input3.getRange.bind(input3);
      input3.getRange = (...args) => {
        const rng = origGetRange3(...args);
        ['setValue', 'setNote', 'setBackground', 'clearNote', 'setValues', 'setNotes', 'setBackgrounds'].forEach((m) => {
          const origFn = rng[m].bind(rng);
          rng[m] = (...fnArgs) => {
            if (step3Active) step3WriteCounts[m]++;
            return origFn(...fnArgs);
          };
        });
        return rng;
      };
      state.kintoneCustomHandler = (url, options, parsedPayload) => {
        if (String((options && options.method) || '').toLowerCase() === 'put') {
          step3Active = true;
          return {
            getResponseCode: () => 200,
            getContentText: () =>
              JSON.stringify({
                records: ((parsedPayload && parsedPayload.records) || []).map((r) => ({ id: String(r.id), revision: '2' })),
              }),
          };
        }
        return { getResponseCode: () => 200, getContentText: () => '{}' };
      };
      const origFlush3 = sandbox.SpreadsheetApp.flush;
      sandbox.SpreadsheetApp.flush = () => {
        step3Active = false;
        return origFlush3();
      };
      try {
        const res3 = sandbox.executeBatchProcess({ ss: ss3 });
        assert.strictEqual(res3.kintonePutUpdated, 2);
      } finally {
        sandbox.SpreadsheetApp.flush = origFlush3;
        input3.getRange = origGetRange3;
        state.kintoneCustomHandler = null;
      }

      assert.strictEqual(step3WriteCounts.setValue, 0);
      assert.strictEqual(step3WriteCounts.setNote, 0);
      assert.strictEqual(step3WriteCounts.setBackground, 0);
      assert.strictEqual(step3WriteCounts.clearNote, 0);
      assert.strictEqual(step3WriteCounts.setValues, 1);
      assert.strictEqual(step3WriteCounts.setNotes, 2, 'Step 3 で setNotes は18行目・4行目の計2回のみ');
      assert.strictEqual(step3WriteCounts.setBackgrounds, 2, 'Step 3 で setBackgrounds は18行目・4行目の計2回のみ');

      // C列(3)・E列(5)（partial かつ D列残存のため左詰めされても C=3, D=4, E=5 のまま残存）
      [3, 5].forEach((col, i) => {
        const expectedId = i === 0 ? '32201' : '32202';
        const expectedPrev = i === 0 ? '事前18行目メモC' : '事前18行目メモE';
        const note18 = input3.getRange(18, col).getNote();
        assert(note18.includes(expectedPrev) && note18.includes(`[消込完了] kintone#${expectedId}`), `col ${col} の18行目に[消込完了]が追記されること`);
        assert.strictEqual(input3.getRange(18, col).getBackground(), '', `col ${col} の18行目背景色が外れること`);
        assert.strictEqual(input3.getRange(4, col).getValue(), S_B3.SYNCED);
        assert.strictEqual(input3.getRange(4, col).getBackground().toLowerCase(), '#d9ead3');
        assert.strictEqual(input3.getRange(4, col).getNote(), '');
      });
      // 中間列 D列(4) は値・メモ・背景色が一切変わっていないこと
      assert.strictEqual(input3.getRange(4, 4).getValue(), S_B3.TRANSMISSION_UNCERTAIN);
      assert.strictEqual(input3.getRange(4, 4).getBackground().toLowerCase(), '#f4cccc');
      assert.strictEqual(input3.getRange(4, 4).getNote(), '非対象4行目メモD3');
      assert.strictEqual(input3.getRange(18, 4).getBackground().toLowerCase(), '#cfe2f3');
      assert.strictEqual(input3.getRange(18, 4).getNote(), '非対象18行目メモD3');

      // (c) バッチ反映途中で例外が起きたとき「送信結果未確認」になること（Step 2 setNotes 失敗）
      state.activeSpreadsheet = new MockSpreadsheet();
      sandbox.setupAllSheets();
      const ssErr = state.activeSpreadsheet;
      const inputErr = ssErr.getSheetByName('紹介・逆紹介入力');
      const masterErr = ssErr.getSheetByName('施設マスター');
      masterErr.getRange(2, 1, 1, 7).setValues([['FAC-B3-1', '○○中央病院', 'ダミー住所', '03-0000-0001', '', '', '']]);
      setInputColB3(inputErr, 3, {
        visitDate: '2026-10-18',
        patientId: 'P-3299',
        patientName: 'ダミー例外患者',
        phase: '前方（紹介・受入）',
        facilityName: '○○中央病院',
      });
      let failOnceNotes = true;
      const origGetRangeErr = inputErr.getRange.bind(inputErr);
      inputErr.getRange = (...args) => {
        const rng = origGetRangeErr(...args);
        const origSetNotes = rng.setNotes.bind(rng);
        rng.setNotes = (m) => {
          if (failOnceNotes && args[0] === 5) {
            failOnceNotes = false;
            throw new Error('Simulated batch setNotes failure');
          }
          return origSetNotes(m);
        };
        return rng;
      };
      state.kintoneCustomHandler = (url, options) => {
        if (String((options && options.method) || '').toLowerCase() === 'post') {
          return { getResponseCode: () => 200, getContentText: () => JSON.stringify({ ids: ['32999'], revisions: ['1'] }) };
        }
        return { getResponseCode: () => 200, getContentText: () => '{}' };
      };
      let caughtBatchErr = null;
      try {
        sandbox.executeBatchProcess({ ss: ssErr });
      } catch (e) {
        caughtBatchErr = e;
      } finally {
        inputErr.getRange = origGetRangeErr;
        state.kintoneCustomHandler = null;
      }
      assert(caughtBatchErr && caughtBatchErr.isPostSendReflectionError, 'バッチ反映途中エラーで送信後反映例外が送出されること');
      assert.strictEqual(inputErr.getRange(4, 3).getValue(), S_B3.TRANSMISSION_UNCERTAIN, '対象列が送信結果未確認になること');
    } finally {
      state.kintoneCustomHandler = null;
    }

    recordPass(
      '改善3-2 一括実行Step2/Step3チャンク成功後のバッチ書き込み化・非対象列保護・途中失敗時未確認化',
      'Step2/Step3ともバッチAPIで定数回書き込みし、結果（値・メモ・背景・消込待ち・[消込完了]）が従来と同一、中間非対象列が無変更、反映途中エラー時は送信結果未確認となること'
    );
  }

  // --------------------------------------------------------------------------
  // 3-3. 一括実行 Step 0 で重複チェックを同一消込先ID競合チェックより先に実施
  // --------------------------------------------------------------------------
  {
    const setColB3_3 = (sheet, colNum, o) => {
      const vals = [
        [o.status !== undefined ? o.status : S_B3.PENDING],
        [o.visitDate || ''],
        [o.patientId || ''],
        [o.patientName || ''],
        [o.phase || ''],
        [o.visitType || '外来'],
        [o.facilityName || ''],
        [o.facilityDept || '内科'],
        [o.facilityDoctor || 'ダミー医師A'],
        [o.ourDept || '内科'],
        [o.ourDoctor || '大江健介'],
        [false],
        [''],
        [false],
        [o.targetRecordInfo || ''],
        [o.remarks || ''],
        [o.referralDept || ''],
      ];
      sheet.getRange(4, colNum, 17, 1).setValues(vals);
    };

    try {
      // (a) 左が重複停止の後方、右が同じ消込先IDを指す正常な返書 → 右は競合停止にならず正常消込される
      state.activeSpreadsheet = new MockSpreadsheet();
      sandbox.setupAllSheets();
      const ssA = state.activeSpreadsheet;
      const inputA = ssA.getSheetByName('紹介・逆紹介入力');
      const masterA = ssA.getSheetByName('施設マスター');
      const ledgerA = ssA.getSheetByName(sandbox.getLedgerSheetName());
      masterA.getRange(2, 1, 1, 7).setValues([
        ['FAC-B3-1', '○○中央病院', 'ダミー住所', '03-0000-0001', '', '', ''],
      ]);
      ledgerA.getRange(2, 1, 2, 19).setValues([
        // 3301: 未返書前方（消込先）
        ['3301', '2026-10-01 09:00:00', '2026-10-01', 'P-3301', 'ダミー重複競合患者', '前方（紹介・受入）', '外来', 'FAC-B3-1', '○○中央病院', '内科', 'ダミー医師A', '内科', '大江健介', '未作成', '', '', '不要', '', '内科'],
        // 3302: すでに登録済みの後方（左列 C列と完全重複）
        ['3302', '2026-10-10 09:00:00', '2026-10-10', 'P-3301', 'ダミー重複競合患者', '後方（逆紹介・送出）', '外来', 'FAC-B3-1', '○○中央病院', '内科', 'ダミー医師A', '内科', '大江健介', '対象外', '', '', '不要', '', ''],
      ]);

      // C列(3): 重複停止になる後方（同じ消込先 kintone#3301 を持つ）
      setColB3_3(inputA, 3, {
        visitDate: '2026-10-10',
        patientId: 'P-3301',
        patientName: 'ダミー重複競合患者',
        phase: '後方（逆紹介・送出）',
        facilityName: '○○中央病院',
        targetRecordInfo: 'kintone#3301 (2026-10-01受診分)',
      });
      // D列(4): 同じ消込先 kintone#3301 を指す正常な返書
      setColB3_3(inputA, 4, {
        visitDate: '2026-10-12',
        patientId: 'P-3301',
        patientName: 'ダミー重複競合患者',
        phase: '返書（経過・結果報告）',
        facilityName: '○○中央病院',
        targetRecordInfo: 'kintone#3301 (2026-10-01受診分)',
      });

      const putIdsA = [];
      state.kintoneCustomHandler = (url, options, parsedPayload) => {
        const m = String((options && options.method) || '').toLowerCase();
        if (m === 'put') {
          ((parsedPayload && parsedPayload.records) || []).forEach((r) => putIdsA.push(String(r.id)));
          return {
            getResponseCode: () => 200,
            getContentText: () =>
              JSON.stringify({
                records: ((parsedPayload && parsedPayload.records) || []).map((r) => ({ id: String(r.id), revision: '2' })),
              }),
          };
        }
        return { getResponseCode: () => 200, getContentText: () => JSON.stringify({ ids: ['99999'], revisions: ['1'] }) };
      };
      const resA = sandbox.executeBatchProcess({ ss: ssA });
      assert.strictEqual(resA.kintonePosted, 0, '重複停止の左列(後方)はPOSTされないこと');
      assert.strictEqual(resA.kintonePutUpdated, 1, '右列の正常な返書は競合停止にならず消込PUTされること');
      assert.deepStrictEqual(putIdsA, ['3301']);
      assert(
        String(inputA.getRange(4, 3).getValue()).startsWith(S_B3.DUPLICATE_PREFIX),
        '左列は重複停止のままシートに残ること'
      );
      assert.strictEqual(inputA.getRange(4, 4).getValue(), '', '正常に消込完了した右列はクリアされていること');
      assert.strictEqual(ledgerA.getRange(2, 14).getValue(), '作成・送付完了');
      assert.strictEqual(ledgerA.getRange(2, 15).getValue(), '2026-10-12');

      // (b) 両方とも重複でない2列が同じ消込先IDを指すとき → これまでどおり右が競合停止になる
      state.activeSpreadsheet = new MockSpreadsheet();
      sandbox.setupAllSheets();
      const ssB = state.activeSpreadsheet;
      const inputB = ssB.getSheetByName('紹介・逆紹介入力');
      const masterB = ssB.getSheetByName('施設マスター');
      const ledgerB = ssB.getSheetByName(sandbox.getLedgerSheetName());
      masterB.getRange(2, 1, 1, 7).setValues([
        ['FAC-B3-1', '○○中央病院', 'ダミー住所', '03-0000-0001', '', '', ''],
      ]);
      ledgerB.getRange(2, 1, 1, 19).setValues([
        ['3305', '2026-10-01 09:00:00', '2026-10-01', 'P-3305', 'ダミー通常競合患者', '前方（紹介・受入）', '外来', 'FAC-B3-1', '○○中央病院', '内科', 'ダミー医師A', '内科', '大江健介', '未作成', '', '', '不要', '', '内科'],
      ]);
      setColB3_3(inputB, 3, {
        visitDate: '2026-10-11',
        patientId: 'P-3305',
        patientName: 'ダミー通常競合患者',
        phase: '後方（逆紹介・送出）',
        facilityName: '○○中央病院',
        targetRecordInfo: 'kintone#3305 (2026-10-01受診分)',
      });
      setColB3_3(inputB, 4, {
        visitDate: '2026-10-13',
        patientId: 'P-3305',
        patientName: 'ダミー通常競合患者',
        phase: '返書（経過・結果報告）',
        facilityName: '○○中央病院',
        targetRecordInfo: 'kintone#3305 (2026-10-01受診分)',
      });
      const putIdsB = [];
      state.kintoneCustomHandler = (url, options, parsedPayload) => {
        const m = String((options && options.method) || '').toLowerCase();
        if (m === 'put') {
          ((parsedPayload && parsedPayload.records) || []).forEach((r) => putIdsB.push(String(r.id)));
          return {
            getResponseCode: () => 200,
            getContentText: () =>
              JSON.stringify({
                records: ((parsedPayload && parsedPayload.records) || []).map((r) => ({ id: String(r.id), revision: '2' })),
              }),
          };
        }
        return { getResponseCode: () => 200, getContentText: () => JSON.stringify({ ids: ['3309'], revisions: ['1'] }) };
      };
      const resB = sandbox.executeBatchProcess({ ss: ssB });
      assert.strictEqual(resB.kintonePosted, 1, '重複でない左列(後方)はPOSTされること');
      assert.strictEqual(resB.kintonePutUpdated, 1, '左列のみPUTされ右列は競合停止で二重PUTされないこと');
      assert.deepStrictEqual(putIdsB, ['3305']);
      // 完了した左列クリア後、競合停止の右列が左詰めされてC列に残っていること
      assert(
        String(inputB.getRange(4, 3).getValue()).startsWith(S_B3.TARGET_ID_CONFLICT_PREFIX),
        '両方非重複で同一消込先IDを指すとき右列が競合停止になること'
      );

      // (c) 🔓 重複確認済の列でも競合チェックがバイパスされないこと
      state.activeSpreadsheet = new MockSpreadsheet();
      sandbox.setupAllSheets();
      const ssC = state.activeSpreadsheet;
      const inputC = ssC.getSheetByName('紹介・逆紹介入力');
      const masterC = ssC.getSheetByName('施設マスター');
      const ledgerC = ssC.getSheetByName(sandbox.getLedgerSheetName());
      masterC.getRange(2, 1, 1, 7).setValues([
        ['FAC-B3-1', '○○中央病院', 'ダミー住所', '03-0000-0001', '', '', ''],
      ]);
      ledgerC.getRange(2, 1, 2, 19).setValues([
        ['3306', '2026-10-01 09:00:00', '2026-10-01', 'P-3306', 'ダミー解除競合患者', '前方（紹介・受入）', '外来', 'FAC-B3-1', '○○中央病院', '内科', 'ダミー医師A', '内科', '大江健介', '未作成', '', '', '不要', '', '内科'],
        ['3307', '2026-10-10 09:00:00', '2026-10-10', 'P-3306', 'ダミー解除競合患者', '後方（逆紹介・送出）', '外来', 'FAC-B3-1', '○○中央病院', '内科', 'ダミー医師A', '内科', '大江健介', '対象外', '', '', '不要', '', ''],
      ]);
      // 左(C列): 正常な返書（kintone#3306）
      setColB3_3(inputC, 3, {
        visitDate: '2026-10-11',
        patientId: 'P-3306',
        patientName: 'ダミー解除競合患者',
        phase: '返書（経過・結果報告）',
        facilityName: '○○中央病院',
        targetRecordInfo: 'kintone#3306 (2026-10-01受診分)',
      });
      // 右(D列): 🔓 重複確認済（有効ハッシュ付き）の後方で同じ kintone#3306 を指す → 競合チェックで必ず停止すること
      setColB3_3(inputC, 4, {
        status: S_B3.DUPLICATE_UNLOCKED,
        visitDate: '2026-10-10',
        patientId: 'P-3306',
        patientName: 'ダミー解除競合患者',
        phase: '後方（逆紹介・送出）',
        facilityName: '○○中央病院',
        targetRecordInfo: 'kintone#3306 (2026-10-01受診分)',
      });
      const unlockedCols = sandbox.readAllInputColumns(inputC);
      const col4Hash = sandbox.computeColumnDuplicateFingerprint(unlockedCols[1]);
      inputC.getRange(4, 4).setNote(sandbox.buildUnlockNote(col4Hash));

      const putIdsC = [];
      state.kintoneCustomHandler = (url, options, parsedPayload) => {
        const m = String((options && options.method) || '').toLowerCase();
        if (m === 'put') {
          ((parsedPayload && parsedPayload.records) || []).forEach((r) => putIdsC.push(String(r.id)));
          return {
            getResponseCode: () => 200,
            getContentText: () =>
              JSON.stringify({
                records: ((parsedPayload && parsedPayload.records) || []).map((r) => ({ id: String(r.id), revision: '2' })),
              }),
          };
        }
        return { getResponseCode: () => 200, getContentText: () => JSON.stringify({ ids: ['3310'], revisions: ['1'] }) };
      };
      const resC = sandbox.executeBatchProcess({ ss: ssC });
      assert.strictEqual(resC.kintonePutUpdated, 1, '左の正常返書のみPUTされること');
      assert.strictEqual(resC.kintonePosted, 0, '🔓重複確認済の右列は競合停止になるためPOST/PUTされないこと');
      assert.deepStrictEqual(putIdsC, ['3306']);
      assert(
        String(inputC.getRange(4, 3).getValue()).startsWith(S_B3.TARGET_ID_CONFLICT_PREFIX),
        '🔓重複確認済でも同一消込先ID競合チェックがバイパスされないこと'
      );
    } finally {
      state.kintoneCustomHandler = null;
    }

    recordPass(
      '改善3-3 一括実行Step0の重複チェック先行化（重複停止後方による誤競合防止）',
      '左列が重複停止の後方でも右列の同じ消込先の正常返書が競合停止にならず、両方非重複の同一消込先および🔓重複確認済列では従来どおり競合チェックが働くこと'
    );
  }
}

// ============================================================================
// 4-22. 改善対応第4回: ヘルスチェック区分・トリガー取得失敗・左詰め標準規則・白紙化重複削減・定数化（4-1〜4-5）
// ============================================================================
{
  const santeConfigB4 = vm.runInContext('SANTE_CONFIG', sandbox);
  const S_B4 = santeConfigB4.COLUMN_SYNC_STATUS;

  // --------------------------------------------------------------------------
  // 4-1. ヘルスチェック: 必須3項目・既定値2項目・任意9項目の区分と判定
  // --------------------------------------------------------------------------
  {
    const savedProps = { ...state.props };
    const savedTriggers = state.triggers ? [...state.triggers] : [];
    try {
      const ss = new MockSpreadsheet();
      state.activeSpreadsheet = ss;
      sandbox.setupAllSheets();
      state.triggers = [
        { getHandlerFunction: () => 'runScheduledFacilityMasterSync' },
        { getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
        { getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
      ];

      // (a) 必須3項目のみ設定し、既定値2項目・任意9項目はすべて未設定 → 総合判定は正常
      state.props = {
        KINTONE_DOMAIN: 'dummy-clinic-b4.cybozu.com',
        KINTONE_API_TOKEN: 'DUMMY_TOKEN_B4_REQUIRED',
        REPORT_TEMPLATE_DOC_ID: 'DUMMY_TPL_B4_REQUIRED',
      };
      const hcOptionalBlank = sandbox.runSystemHealthCheck(ss);
      assert.strictEqual(hcOptionalBlank.ok, true, '必須3項目が揃っていれば任意未設定でも総合判定が正常であること');
      assert(hcOptionalBlank.reportText.includes('✅ 正常（全項目クリア）'));
      ['KINTONE_APP_ID', 'KINTONE_MASTER_APP_ID'].forEach((k) => {
        const p = hcOptionalBlank.properties.find((x) => x.key === k);
        assert.strictEqual(p.status, '未設定（既定値使用）', `${k} は未設定（既定値使用）であること`);
        assert.strictEqual(p.required, false);
      });
      [
        'KINTONE_API_TOKEN_MASTER',
        'REPORT_OUTPUT_FOLDER_ID',
        'SLACK_WEBHOOK_URL',
        'LW_CLIENT_ID',
        'LW_CLIENT_SECRET',
        'LW_SERVICE_ACCOUNT',
        'LW_PRIVATE_KEY',
        'LW_BOT_ID',
        'LW_REMINDER_TARGET_ID',
      ].forEach((k) => {
        const p = hcOptionalBlank.properties.find((x) => x.key === k);
        assert.strictEqual(p.status, '未設定（任意）', `${k} は「未設定（任意）」と表示されること`);
        assert.strictEqual(p.required, false);
      });
      assert(
        !hcOptionalBlank.reportText.includes('DUMMY_TOKEN_B4_REQUIRED') &&
          !hcOptionalBlank.reportText.includes('dummy-clinic-b4.cybozu.com'),
        'ヘルスチェック出力に設定値が含まれないこと'
      );

      // (b) 必須の1つを未設定にすると要確認になること
      state.props = {
        KINTONE_DOMAIN: 'dummy-clinic-b4.cybozu.com',
        KINTONE_API_TOKEN: 'DUMMY_TOKEN_B4_REQUIRED',
        REPORT_TEMPLATE_DOC_ID: '',
      };
      const hcMissingRequired = sandbox.runSystemHealthCheck(ss);
      assert.strictEqual(hcMissingRequired.ok, false, '必須1項目が未設定なら ok: false であること');
      assert(hcMissingRequired.reportText.includes('⚠ 要確認項目あり'));
      const missingReqProp = hcMissingRequired.properties.find((x) => x.key === 'REPORT_TEMPLATE_DOC_ID');
      assert.strictEqual(missingReqProp.required, true);
      assert.strictEqual(missingReqProp.status, '未設定');

      // (c) 任意の項目に仮値が入っているときは要確認になること
      state.props = {
        KINTONE_DOMAIN: 'dummy-clinic-b4.cybozu.com',
        KINTONE_API_TOKEN: 'DUMMY_TOKEN_B4_REQUIRED',
        REPORT_TEMPLATE_DOC_ID: 'DUMMY_TPL_B4_REQUIRED',
        SLACK_WEBHOOK_URL: 'your-subdomain.cybozu.com',
      };
      const hcOptionalPlaceholder = sandbox.runSystemHealthCheck(ss);
      assert.strictEqual(hcOptionalPlaceholder.ok, false, '任意項目に仮値が入っている場合は要確認であること');
      assert(hcOptionalPlaceholder.reportText.includes('⚠ 要確認項目あり'));
      const placeholderOpt = hcOptionalPlaceholder.properties.find((x) => x.key === 'SLACK_WEBHOOK_URL');
      assert.strictEqual(placeholderOpt.status, '未設定（仮値）');
      assert.strictEqual(placeholderOpt.isPlaceholder, true);
    } finally {
      state.props = savedProps;
      state.triggers = savedTriggers;
    }

    recordPass(
      '改善4-1 ヘルスチェックの必須・任意設定区分（未設定（任意）と仮値・必須未設定の要確認判定）',
      '必須3項目のみ設定・任意9項目未設定で「未設定（任意）」＆総合判定正常となり、必須未設定や任意項目の仮値は要確認・設定値非出力であること'
    );
  }

  // --------------------------------------------------------------------------
  // 4-2. ヘルスチェック: トリガー取得失敗時に3トリガーすべて取得失敗表示＆総合判定要確認
  // --------------------------------------------------------------------------
  {
    const savedProps = { ...state.props };
    const savedTriggers = state.triggers ? [...state.triggers] : [];
    const origGetProjectTriggers = sandbox.ScriptApp.getProjectTriggers;
    try {
      const ss = new MockSpreadsheet();
      state.activeSpreadsheet = ss;
      sandbox.setupAllSheets();
      state.props = {
        KINTONE_DOMAIN: 'dummy-clinic-b4-2.cybozu.com',
        KINTONE_API_TOKEN: 'DUMMY_TOKEN_B4_2',
        REPORT_TEMPLATE_DOC_ID: 'DUMMY_TPL_B4_2',
      };

      // (a) getProjectTriggers が例外を投げた場合
      sandbox.ScriptApp.getProjectTriggers = () => {
        throw new Error('Simulated trigger permission error');
      };
      const hcFail = sandbox.runSystemHealthCheck(ss);
      assert.strictEqual(hcFail.ok, false, 'トリガー取得失敗時は総合判定が要確認であること');
      assert(hcFail.reportText.includes('⚠ 要確認項目あり'));
      ['facilityMasterSync', 'unrepliedReminder', 'ledgerSyncNightly'].forEach((k) => {
        assert.strictEqual(
          hcFail.triggers[k].status,
          '取得失敗（権限などを確認）',
          `${k} が「取得失敗（権限などを確認）」と表示されること`
        );
        assert.strictEqual(hcFail.triggers[k].fetchFailed, true);
      });
      assert(!hcFail.reportText.includes('未登録') && !hcFail.reportText.includes('OFF（未登録）'), '取得失敗時に未登録やOFFと誤表示しないこと');

      // (b) 例外が起きないときは従来どおりの表示・判定であること
      sandbox.ScriptApp.getProjectTriggers = origGetProjectTriggers;
      state.triggers = [
        { getHandlerFunction: () => 'runScheduledFacilityMasterSync' },
        { getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
        { getHandlerFunction: () => 'runScheduledUnrepliedReminder' },
      ];
      const hcOk = sandbox.runSystemHealthCheck(ss);
      assert.strictEqual(hcOk.ok, true);
      assert.strictEqual(hcOk.triggers.facilityMasterSync.status, '登録済（1件）');
      assert.strictEqual(hcOk.triggers.unrepliedReminder.status, '登録済（2件・曜日は未確認）');
      assert.strictEqual(hcOk.triggers.ledgerSyncNightly.status, 'OFF（未登録）');
      assert.strictEqual(hcOk.triggers.facilityMasterSync.fetchFailed, false);
    } finally {
      sandbox.ScriptApp.getProjectTriggers = origGetProjectTriggers;
      state.props = savedProps;
      state.triggers = savedTriggers;
    }

    recordPass(
      '改善4-2 ヘルスチェックのトリガー取得失敗と未登録の区別',
      'getProjectTriggers例外時に3トリガーすべて「取得失敗（権限などを確認）」かつ総合判定要確認となり、正常取得時は従来の表示が維持されること'
    );
  }

  // --------------------------------------------------------------------------
  // 4-3. 左詰め復元時に標準プルダウン5行（8/9/13/14/20行目）は最新の標準規則を優先
  // --------------------------------------------------------------------------
  {
    const ss = new MockSpreadsheet();
    state.activeSpreadsheet = ss;
    sandbox.setupAllSheets();
    const inputSheet = ss.getSheetByName('紹介・逆紹介入力');

    // C列(3)はクリア対象、D列(4)は残してC列へ左詰めする列
    inputSheet.getRange(4, 3, 17, 1).setValues([
      [S_B4.SYNCED], ['2026-10-01'], ['P-4301'], ['ダミー完了患者C'], ['前方（紹介・受入）'], ['外来'],
      ['○○中央病院'], ['内科'], ['ダミー医師C'], ['内科'], ['大江健介'], [false], [''], [false], [''], [''], ['内科'],
    ]);
    inputSheet.getRange(4, 4, 17, 1).setValues([
      [S_B4.PENDING], ['2026-10-02'], ['P-4302'], ['ダミー残存患者D'], ['前方（紹介・受入）'], ['入院'],
      ['○○中央病院'], ['内科'], ['ダミー医師D'], ['内科'], ['大江健介'], [true], [''], [true], [''], ['残存メモD'], ['内科'],
    ]);
    inputSheet.getRange(15, 4).insertCheckboxes().setValue(true);
    inputSheet.getRange(17, 4).insertCheckboxes().setValue(true);

    // D列の標準プルダウン5行（8, 9, 13, 14, 20行目）へ古い2択プルダウン規則を意図的に上書き
    const old2ChoiceRule = sandbox.SpreadsheetApp.newDataValidation()
      .requireValueInList(['旧選択肢A', '旧選択肢B'], true)
      .setAllowInvalid(true)
      .build();
    [8, 9, 13, 14, 20].forEach((r) => {
      inputSheet.getRange(r, 4).setDataValidation(old2ChoiceRule);
    });

    sandbox.clearSyncedInputColumnsAfterBatch(inputSheet, [3]);

    // 左詰めされた C列(3) で、標準プルダウン5行がすべて最新の標準規則へ更新されていること
    assert.strictEqual(inputSheet.getRange(7, 3).getValue(), 'ダミー残存患者D');
    assert.strictEqual(inputSheet.getRange(8, 3).getDataValidation().listValues.length, 6, '8行目が最新の6分類プルダウンになること');
    assert.strictEqual(inputSheet.getRange(9, 3).getDataValidation().listValues.length, 3, '9行目が最新の3択プルダウンになること');
    assert.strictEqual(inputSheet.getRange(13, 3).getDataValidation().listValues.length, 5, '13行目が最新の5択プルダウンになること');
    assert.strictEqual(
      inputSheet.getRange(14, 3).getDataValidation().listValues.length,
      santeConfigB4.KINTONE.OUR_DOCTOR_OPTIONS.length,
      '14行目が最新の現役医師プルダウンになること'
    );
    assert.strictEqual(inputSheet.getRange(20, 3).getDataValidation().listValues.length, 7, '20行目が最新の7択プルダウンになること');
    // 15・17行目のチェックボックスとチェック状態(true)が保たれること
    assert.strictEqual(inputSheet.getRange(15, 3).hasCheckbox(), true);
    assert.strictEqual(inputSheet.getRange(15, 3).getValue(), true);
    assert.strictEqual(inputSheet.getRange(17, 3).hasCheckbox(), true);
    assert.strictEqual(inputSheet.getRange(17, 3).getValue(), true);

    recordPass(
      '改善4-3 左詰め復元時の標準プルダウン最新規則優先とチェックボックス状態保持',
      '古い2択プルダウンが付いた列を左詰めしたとき8/9/13/14/20行目が最新の標準プルダウン規則になり、15/17行目のチェックボックスとチェック状態が保たれること'
    );
  }

  // --------------------------------------------------------------------------
  // 4-4. 全列リセット・左詰めでの白紙化重複削減（指定なし直接呼び出し時は従来どおりクリア）
  // --------------------------------------------------------------------------
  {
    const origClearFn = sandbox.clearInputColumnRangeCompletely;
    const clearCalls = [];
    sandbox.clearInputColumnRangeCompletely = (sheet, startCol, numCols) => {
      clearCalls.push({ startCol, numCols });
      return origClearFn(sheet, startCol, numCols);
    };
    try {
      // (a) 全列リセット: clearInputColumnRangeCompletely がちょうど1回だけ呼ばれ、結果は従来どおり
      const ssReset = new MockSpreadsheet();
      state.activeSpreadsheet = ssReset;
      sandbox.setupAllSheets();
      const inputReset = ssReset.getSheetByName('紹介・逆紹介入力');
      inputReset.getRange(4, 3, 17, 1).setValues([
        [S_B4.PENDING], ['2026-10-05'], ['P-4401'], ['ダミーリセット患者'], ['前方（紹介・受入）'], ['外来'],
        ['○○中央病院'], ['内科'], ['ダミー医師R'], ['内科'], ['大江健介'], [true], [''], [true], [''], ['リセットメモ'], ['内科'],
      ]);
      inputReset.getRange(4, 3).setBackground('#fff2cc').setNote('消えるべきメモ');
      inputReset.getRange(4, 13).setValue('拡張列Mデータ');

      clearCalls.length = 0;
      state.uiAlertResponse = 'YES';
      const resetRes = sandbox.resetInputSheetAllColumns(ssReset);
      assert.strictEqual(resetRes.reset, true);
      assert.strictEqual(clearCalls.length, 1, '全列リセットで clearInputColumnRangeCompletely が重複せず1回だけ呼ばれること');
      assert.strictEqual(inputReset.getRange(4, 3).getValue(), '');
      assert.strictEqual(inputReset.getRange(4, 3).getNote(), '');
      assert.strictEqual(inputReset.getRange(4, 3).getBackground(), '');
      assert.strictEqual(inputReset.getRange(15, 3).hasCheckbox(), true);
      assert.strictEqual(inputReset.getRange(15, 3).getValue(), false);
      assert.strictEqual(inputReset.getRange(8, 3).getDataValidation().listValues.length, 6);
      assert.strictEqual(inputReset.getRange(4, 13).getValue(), '', 'M列以降が白紙化されていること');
      assert.strictEqual(inputReset.getRange(15, 13).hasCheckbox(), false);

      // (b) 左詰め: clearInputColumnRangeCompletely がちょうど1回だけ呼ばれ、空き標準列もクリーン復元される
      const ssPack = new MockSpreadsheet();
      state.activeSpreadsheet = ssPack;
      sandbox.setupAllSheets();
      const inputPack = ssPack.getSheetByName('紹介・逆紹介入力');
      inputPack.getRange(4, 3, 17, 1).setValues([
        [S_B4.SYNCED], ['2026-10-06'], ['P-4402'], ['完了患者C'], ['前方（紹介・受入）'], ['外来'],
        ['○○中央病院'], ['内科'], ['ダミー医師P'], ['内科'], ['大江健介'], [false], [''], [false], [''], [''], ['内科'],
      ]);
      inputPack.getRange(4, 4, 17, 1).setValues([
        [S_B4.PENDING], ['2026-10-07'], ['P-4403'], ['残存患者D'], ['前方（紹介・受入）'], ['外来'],
        ['○○中央病院'], ['内科'], ['ダミー医師Q'], ['内科'], ['大江健介'], [true], [''], [false], [''], ['残存メモ'], ['内科'],
      ]);
      inputPack.getRange(15, 4).insertCheckboxes().setValue(true);

      clearCalls.length = 0;
      sandbox.clearSyncedInputColumnsAfterBatch(inputPack, [3]);
      assert.strictEqual(clearCalls.length, 1, '左詰めで clearInputColumnRangeCompletely が重複せず1回だけ呼ばれること');
      assert.strictEqual(inputPack.getRange(7, 3).getValue(), '残存患者D');
      assert.strictEqual(inputPack.getRange(15, 3).getValue(), true);
      assert.strictEqual(inputPack.getRange(7, 4).getValue(), '', '空いたD列の値が空であること');
      assert.strictEqual(inputPack.getRange(15, 4).hasCheckbox(), true, '空いたD列のチェックボックスが維持されること');
      assert.strictEqual(inputPack.getRange(15, 4).getValue(), false);
      assert.strictEqual(inputPack.getRange(8, 4).getDataValidation().listValues.length, 6);

      // (c) 指定なしで applyCleanStandardInputColumns を直接呼んだときは従来どおりクリアされる
      inputPack.getRange(7, 5).setValue('直接呼出前ダミー値');
      inputPack.getRange(4, 5).setBackground('#f4cccc').setNote('直接呼出前メモ');
      clearCalls.length = 0;
      sandbox.applyCleanStandardInputColumns(inputPack, 5, 1);
      assert.strictEqual(clearCalls.length, 1, 'skipClear未指定時は従来どおりクリアが1回呼ばれること');
      assert.strictEqual(inputPack.getRange(7, 5).getValue(), '');
      assert.strictEqual(inputPack.getRange(4, 5).getNote(), '');
      assert.strictEqual(inputPack.getRange(4, 5).getBackground(), '');
      assert.strictEqual(inputPack.getRange(15, 5).hasCheckbox(), true);
      assert.strictEqual(inputPack.getRange(15, 5).getValue(), false);
    } finally {
      sandbox.clearInputColumnRangeCompletely = origClearFn;
    }

    recordPass(
      '改善4-4 全列リセット・左詰めでの白紙化重複削減と直接呼出時の従来クリア維持',
      '全列リセット・左詰めともclearInputColumnRangeCompletelyが1回のみ呼ばれ結果が従来どおりであり、指定なし直接呼出時は従来どおりクリアされること'
    );
  }

  // --------------------------------------------------------------------------
  // 4-5. getInputStatusCellBackground の「消込先なし」判定を定数 S.REPLY_NO_FORWARD に置換
  // --------------------------------------------------------------------------
  {
    assert.strictEqual(
      sandbox.getInputStatusCellBackground('📌 消込先なし（単独報告／過去分）'),
      '#e8eaed',
      '標準の「📌 消込先なし（単独報告／過去分）」が #e8eaed になること'
    );
    assert.strictEqual(
      sandbox.getInputStatusCellBackground('📌 消込先なし（単独報告／過去分） 補足説明付き'),
      '#e8eaed',
      '後ろに説明が付いた表示でも startsWith(S.REPLY_NO_FORWARD) で #e8eaed になること'
    );
    const fnSrc = sandbox.getInputStatusCellBackground.toString();
    assert(!fnSrc.includes('📌 消込先なし'), 'getInputStatusCellBackground 内に直書きの「📌 消込先なし」が残らないこと');
    assert(fnSrc.includes('S.REPLY_NO_FORWARD'), '定数 S.REPLY_NO_FORWARD を参照していること');

    recordPass(
      '改善4-5 背景色判定getInputStatusCellBackgroundの「消込先なし」定数化',
      'getInputStatusCellBackgroundに直書き文字列が残らず、S.REPLY_NO_FORWARDおよび後ろに説明が付いた表示で従来どおり#e8eaedを返すこと'
    );
  }
}

// ============================================================================
// 5. コンプライアンス静的検証 ＆ バンドル同期確認
// ============================================================================
{
  const filesToScan = [
    ...MODULE_ORDER.map((f) => path.join(SRC_DIR, f)),
    path.join(ROOT_DIR, 'dist', 'SANTE_BRIDGE_BUNDLE.gs'),
    path.join(ROOT_DIR, 'README.md'),
    path.join(ROOT_DIR, 'docs', 'NOTION_SPECIFICATION.md'),
    path.join(ROOT_DIR, 'appsscript.json'),
  ];

  // バンドルファイルの構文チェックと src/ との完全一致確認
  const bundleContent = fs.readFileSync(path.join(ROOT_DIR, 'dist', 'SANTE_BRIDGE_BUNDLE.gs'), 'utf8');
  new vm.Script(bundleContent, { filename: 'dist/SANTE_BRIDGE_BUNDLE.gs' });

  const expectedBundleHeader = [
    '/**',
    ' * ============================================================================',
    ' * SANTE-BRIDGE (sante-bridge-liaison-hub) 本番コピペ用 全結合バンドルファイル',
    ' * 結合順序: Config.js -> LedgerMatcher.js -> DocGenerator.js -> KintoneClient.js -> ReminderService.js -> PastDataMigration.js -> Code.js',
    ' * ============================================================================',
    ' */',
  ].join('\n');
  const expectedBundleBody = MODULE_ORDER.map((file) => {
    const srcText = fs.readFileSync(path.join(SRC_DIR, file), 'utf8').trim();
    return [
      '// ============================================================================',
      `// FILE: src/${file}`,
      '// ============================================================================',
      srcText,
    ].join('\n');
  }).join('\n\n');
  const expectedBundle = `${expectedBundleHeader}\n${expectedBundleBody}\n`;
  assert.strictEqual(
    bundleContent.trim(),
    expectedBundle.trim(),
    'dist/SANTE_BRIDGE_BUNDLE.gs の中身が src/ 各ファイルの結合結果と完全に一致すること'
  );

  filesToScan.forEach((filePath) => {
    const content = fs.readFileSync(filePath, 'utf8');
    assert(
      !content.includes('generativelanguage.googleapis.com'),
      `${path.basename(filePath)} に generativelanguage.googleapis.com が含まれないこと`
    );
    assert(
      !/AIza[0-9A-Za-z_-]{20,}/.test(content),
      `${path.basename(filePath)} に AIza 形式のAPIキーが含まれないこと`
    );
  });

  recordPass(
    'コンプライアンス静的検証',
    '全ソースコード・設定ファイルに Google AI Studio エンドポイント（generativelanguage.googleapis.com）および AIza 形式のAPIキーが含まれていないこと'
  );
}

console.log('\n============================================================');
console.log(`🎉 全自動検証 完了: 全 ${results.length} 項目 PASS`);
console.log('============================================================');
