// Minimal Google Apps Script runtime mock for exercising camp-registration-system
const fs = require('fs'), path = require('path'), vm = require('vm');
let idSeq = 1;
const LOG = { mails: [], ui: [], triggers: [], files: [], forms: [], fetch: [] };
const chain = (obj) => new Proxy(obj, { get(t, k) { if (k in t) return t[k]; if (typeof k === 'symbol') return undefined; return (..._a) => chain(t); } });

class Range {
  constructor(sh, r, c, nr, nc) { Object.assign(this, { sh, r, c, nr, nc }); }
  _ensure() { this.sh._grow(this.r + this.nr - 1, this.c + this.nc - 1); }
  getValues() { const o = []; for (let i = 0; i < this.nr; i++) { const row = []; for (let j = 0; j < this.nc; j++) { const v = (this.sh.data[this.r - 1 + i] || [])[this.c - 1 + j]; row.push(v === undefined || v === null ? '' : v); } o.push(row); } return o; }
  getDisplayValues() { return this.getValues().map(r => r.map(v => v instanceof Date ? v.toISOString() : String(v))); }
  getValue() { return this.getValues()[0][0]; }
  setValues(vals) { if (vals.length !== this.nr || vals.some(r => r.length !== this.nc)) throw new Error(`setValues 尺寸不符: range ${this.nr}x${this.nc} data ${vals.length}x${vals[0] && vals[0].length}`); this._ensure(); vals.forEach((row, i) => row.forEach((v, j) => { this.sh.data[this.r - 1 + i][this.c - 1 + j] = v; })); return this; }
  setValue(v) { return this.setValues(Array.from({ length: this.nr }, () => Array(this.nc).fill(v))); }
  clear() { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) if (this.sh.data[this.r - 1 + i]) this.sh.data[this.r - 1 + i][this.c - 1 + j] = ''; return this; }
  clearContent() { return this.clear(); }
  isBlank() { return this.getValues().every(r => r.every(v => v === '' || v === null)); }
  getRow() { return this.r; } getColumn() { return this.c; } getNumRows() { return this.nr; } getNumColumns() { return this.nc; }
  getSheet() { return this.sh; }
  sort(spec) { const rows = this.getValues(); const specs = Array.isArray(spec) ? spec : [spec]; rows.sort((a, b) => { for (const s of specs) { const col = (typeof s === 'number' ? s : s.column) - this.c; const asc = typeof s === 'number' ? true : s.ascending !== false; const x = a[col], y = b[col]; if (x < y) return asc ? -1 : 1; if (x > y) return asc ? 1 : -1; } return 0; }); this.setValues(rows); return this; }
  getA1Notation() { return `R${this.r}C${this.c}`; }
}
for (const m of ['setNumberFormat','setNumberFormats','setHorizontalAlignment','setVerticalAlignment','setFontWeight','setFontSize','setFontFamily','setWrap','setBorder','setBackground','setBackgrounds','mergeAcross','merge','setFontColor','setDataValidation','activate','setNote','setWrapStrategy','setFontWeights','breakApart','setFontLine'])
  Range.prototype[m] = function () { return this; };

class Sheet {
  constructor(ss, name) { this.ss = ss; this.name = name; this.data = []; this.id = idSeq++; this.hidden = false; }
  _grow(r, c) { while (this.data.length < r) this.data.push([]); for (const row of this.data) while (row.length < c) row.push(''); }
  getName() { return this.name; } setName(n) { this.name = n; return this; }
  getSheetId() { return this.id; }
  getParent() { return this.ss; }
  getLastRow() { for (let i = this.data.length - 1; i >= 0; i--) if (this.data[i].some(v => v !== '' && v !== null && v !== undefined)) return i + 1; return 0; }
  getLastColumn() { let m = 0; for (const r of this.data) for (let j = r.length - 1; j >= 0; j--) if (r[j] !== '' && r[j] != null) { m = Math.max(m, j + 1); break; } return m; }
  getMaxRows() { return Math.max(this.data.length, 1000); } getMaxColumns() { return Math.max(...this.data.map(r => r.length), 26); }
  getRange(a, b, c, d) { if (typeof a === 'string') { const m = a.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/); const col = s => s.split('').reduce((x, ch) => x * 26 + ch.charCodeAt(0) - 64, 0); if (!m) throw new Error('A1 not supported: ' + a); const r1 = +m[2], c1 = col(m[1]); return new Range(this, r1, c1, m[3] ? +m[4] - r1 + 1 : 1, m[3] ? col(m[3]) - c1 + 1 : 1); } if (a < 1 || b < 1) throw new Error(`getRange 起點無效 (${a},${b})`); const nr = c === undefined ? 1 : c, nc = d === undefined ? 1 : d; if (nr < 1 || nc < 1) throw new Error(`getRange 列數或欄數必須至少為 1 (${a},${b},${nr},${nc})`); return new Range(this, a, b, nr, nc); }
  getDataRange() { return new Range(this, 1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); }
  appendRow(row) { const r = this.getLastRow() + 1; this._grow(r, row.length); row.forEach((v, j) => this.data[r - 1][j] = v); return this; }
  clear() { this.data = []; return this; } clearContents() { return this.clear(); }
  deleteRows(r, n) { this.data.splice(r - 1, n); return this; } deleteRow(r) { return this.deleteRows(r, 1); }
  deleteColumns(c, n) { this.data.forEach(row => row.splice(c - 1, n)); return this; }
  insertRowsAfter() { return this; } insertColumnsAfter() { return this; }
  hideSheet() { this.hidden = true; return this; } showSheet() { this.hidden = false; return this; } isSheetHidden() { return this.hidden; }
  getFormUrl() { return this.formUrl || null; }
  activate() { return this; }
}
for (const m of ['setColumnWidth','setColumnWidths','setRowHeight','setRowHeights','setFrozenRows','setFrozenColumns','autoResizeColumns','autoResizeColumn','setHiddenGridlines','setTabColor','protect','hideColumns','showColumns'])
  Sheet.prototype[m] = function () { return this; };

class Spreadsheet {
  constructor(name) { this.name = name; this.sheets = [new Sheet(this, '工作表1')]; this.id = 'SS' + (idSeq++); }
  getId() { return this.id; } getName() { return this.name; } getUrl() { return 'https://docs.google.com/spreadsheets/d/' + this.id; }
  getSheets() { return this.sheets.slice(); }
  getSheetByName(n) { return this.sheets.find(s => s.name === n) || null; }
  insertSheet(n, idx) { if (typeof n !== 'string') n = '工作表' + (this.sheets.length + 1); if (this.getSheetByName(n)) throw new Error('已有名為「' + n + '」的工作表'); const s = new Sheet(this, n); if (typeof idx === 'number') this.sheets.splice(idx, 0, s); else this.sheets.push(s); return s; }
  deleteSheet(s) { this.sheets = this.sheets.filter(x => x !== s); }
  getActiveSheet() { return this.sheets[0]; } setActiveSheet(s) { return s; }
  toast() {} getSpreadsheetTimeZone() { return 'Asia/Taipei'; }
  getSheetById(id) { return this.sheets.find(s => s.id === id) || null; }
}
let ACTIVE = new Spreadsheet('營隊報名管理（測試）');
const SPREADSHEETS = { [ACTIVE.id]: ACTIVE };

class Form {
  constructor(title) { this.title = title; this.id = 'FORM' + (idSeq++); this.items = []; LOG.forms.push(this); }
  getId() { return this.id; }
  getPublishedUrl() { return 'https://docs.google.com/forms/d/e/' + this.id + '/viewform'; }
  getEditUrl() { return 'https://docs.google.com/forms/d/' + this.id + '/edit'; }
  setDestination(type, ssId) { const ss = SPREADSHEETS[ssId] || ACTIVE; const s = ss.insertSheet('表單回應 ' + (ss.sheets.length + 1)); s.formUrl = this.getEditUrl(); s.appendRow(['時間戳記', '電子郵件地址', ...this.items.map(i => i.title)]); this.destSheet = s; return this; }
  _item(kind) { const it = chain({ kind, title: '', setTitle(t) { it.title = t; return it; } }); this.items.push(it); return it; }
  addTextItem() { return this._item('text'); } addMultipleChoiceItem() { return this._item('mc'); } addListItem() { return this._item('list'); } addParagraphTextItem() { return this._item('para'); }
  getItems() { return this.items; }
}
for (const m of ['setDescription','setCollectEmail','setLimitOneResponsePerUser','setAllowResponseEdits','setTitle','setConfirmationMessage','setRequireLogin','setShowLinkToRespondAgain','setAcceptingResponses'])
  Form.prototype[m] = function () { return this; };

const ctx = {
  console,
  Logger: { log: (...a) => { if (process.env.GASLOG) console.log('[Logger]', ...a); } },
  SpreadsheetApp: {
    getActive: () => ACTIVE, getActiveSpreadsheet: () => ACTIVE,
    openById: id => { if (!SPREADSHEETS[id]) throw new Error('找不到試算表 ' + id); return SPREADSHEETS[id]; },
    create: name => { const s = new Spreadsheet(name); SPREADSHEETS[s.id] = s; return s; },
    flush() {},
    getUi: () => chain({ alert: (...a) => { LOG.ui.push(a.filter(x => typeof x === 'string' && !['YES_NO','OK','OK_CANCEL'].includes(x)).join(' | ')); return a.includes('YES_NO') ? 'YES' : 'OK'; }, prompt: () => chain({ getResponseText: () => '', getSelectedButton: () => 'OK' }), createMenu: () => chain({}), ButtonSet: { OK: 'OK', YES_NO: 'YES_NO', OK_CANCEL: 'OK_CANCEL' }, Button: { OK: 'OK', YES: 'YES', NO: 'NO', CANCEL: 'CANCEL' } }),
    BorderStyle: {}, WrapStrategy: {},
  },
  FormApp: { create: t => new Form(t), DestinationType: { SPREADSHEET: 'SPREADSHEET' }, openById: id => LOG.forms.find(f => f.id === id) },
  DriveApp: {
    getFileById: id => chain({ getId: () => id, moveTo() {}, getParents: () => ({ hasNext: () => false }), getName: () => 'file', setSharing() {}, getUrl: () => 'https://drive.google.com/file/d/' + id }),
    getFoldersByName: () => ({ hasNext: () => false, next: () => null }),
    createFolder: n => chain({ getId: () => 'FOLDER' + (idSeq++), getName: () => n, createFile: b => { LOG.files.push(b); return chain({ getId: () => 'FILE' + (idSeq++), getUrl: () => 'https://drive.google.com/file/x' }); } }),
    getFolderById: id => chain({ getId: () => id, createFile: b => { LOG.files.push(b); return chain({ getId: () => 'FILE' + (idSeq++), getUrl: () => 'https://drive.google.com/file/x' }); } }),
  },
  MailApp: { sendEmail: (...a) => LOG.mails.push({ via: 'MailApp', a }), getRemainingDailyQuota: () => 100 },
  GmailApp: { sendEmail: (...a) => LOG.mails.push({ via: 'GmailApp', a }) },
  ScriptApp: {
    getProjectTriggers: () => LOG.triggers.slice(), deleteTrigger: t => { LOG.triggers = LOG.triggers.filter(x => x !== t); },
    newTrigger: fn => { const t = chain({ fn, getHandlerFunction: () => fn, getUniqueId: () => 'T' + (idSeq++), create: () => { LOG.triggers.push(t); return t; } }); return t; },
    getOAuthToken: () => 'TOKEN', EventType: {},
  },
  UrlFetchApp: { fetch: (u) => { LOG.fetch.push(u); return { getResponseCode: () => 200, getBlob: () => chain({ setName() { return this; } }), getContentText: () => '' }; } },
  Utilities: {
    sleep() {},
    formatDate: (d, tz, fmt) => { const t = new Date(d.getTime() + 8 * 3600e3); const p = n => String(n).padStart(2, '0'); return fmt.replace('yyyy', t.getUTCFullYear()).replace('MM', p(t.getUTCMonth() + 1)).replace('dd', p(t.getUTCDate())).replace('HH', p(t.getUTCHours())).replace('mm', p(t.getUTCMinutes())).replace('ss', p(t.getUTCSeconds())); },
    getUuid: () => 'uuid-' + (idSeq++), newBlob: (...a) => chain({ a }),
  },
  Session: { getScriptTimeZone: () => 'Asia/Taipei', getActiveUser: () => ({ getEmail: () => 'admin@example.org' }), getEffectiveUser: () => ({ getEmail: () => 'admin@example.org' }) },
  LockService: { getScriptLock: () => ({ waitLock() {}, tryLock: () => true, releaseLock() {} }), getDocumentLock: () => ({ waitLock() {}, tryLock: () => true, releaseLock() {} }) },
  PropertiesService: (() => { const store = {}; const p = { getProperty: k => store[k] ?? null, setProperty: (k, v) => { store[k] = String(v); return p; }, deleteProperty: k => { delete store[k]; return p; }, getProperties: () => ({ ...store }) }; return { getScriptProperties: () => p, getDocumentProperties: () => p, getUserProperties: () => p }; })(),
  CacheService: { getScriptCache: () => ({ get: () => null, put() {}, remove() {} }) },
  HtmlService: { createHtmlOutput: () => chain({}), createTemplateFromFile: () => chain({}) },
  Date, Math, JSON, Object, Array, String, Number, RegExp, Error, Set, Map, Boolean, parseInt, parseFloat, isNaN,
};
vm.createContext(ctx);
const dir = process.argv[2];
for (const f of fs.readdirSync(dir).filter(f => f.endsWith('.js')).sort()) vm.runInContext(fs.readFileSync(path.join(dir, f), 'utf8'), ctx, { filename: f });
module.exports = { ctx, LOG, SPREADSHEETS, reset() { ACTIVE = new Spreadsheet('新試算表'); SPREADSHEETS[ACTIVE.id] = ACTIVE; }, get ACTIVE() { return ACTIVE; } };
