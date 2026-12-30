// Local Google Apps Script runtime for running Code-download/*.js in Node.js.
// Provides mutable in-memory SpreadsheetApp / PropertiesService / CacheService /
// LockService / Utilities / ScriptApp / HtmlService / DriveApp / MailApp stubs
// seeded with realistic training data so all views work out of the box.
'use strict';

const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');

const CODE_DIR = path.join(__dirname, 'Code-download');

function colToLetter(col) {
  let n = Number(col);
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || 'A';
}

function letterToCol(letters) {
  let col = 0;
  const s = String(letters || '').toUpperCase();
  for (let i = 0; i < s.length; i++) {
    col = col * 26 + (s.charCodeAt(i) - 64);
  }
  return col;
}

function parseA1(a1) {
  const cleaned = String(a1 || '').trim().replace(/^.*!/, '').replace(/\$/g, '');
  const parts = cleaned.split(':');
  const startMatch = /^([A-Za-z]+)(\d+)$/.exec(parts[0]);
  if (!startMatch) throw new Error('Invalid A1 notation: ' + a1);
  const r1 = Number(startMatch[2]);
  const c1 = letterToCol(startMatch[1]);
  if (parts.length === 1) return { r: r1, c: c1, nr: 1, nc: 1 };
  const endMatch = /^([A-Za-z]+)(\d+)$/.exec(parts[1]);
  if (!endMatch) throw new Error('Invalid A1 range: ' + a1);
  const r2 = Number(endMatch[2]);
  const c2 = letterToCol(endMatch[1]);
  return {
    r: Math.min(r1, r2),
    c: Math.min(c1, c2),
    nr: Math.abs(r2 - r1) + 1,
    nc: Math.abs(c2 - c1) + 1,
  };
}

function formatDateInTz(dateInput, tz, fmt) {
  const d = dateInput instanceof Date ? dateInput : new Date(dateInput);
  if (isNaN(d.getTime())) return '';
  const timeZone = tz || 'Europe/Berlin';
  const parts = {};
  const formatter = new Intl.DateTimeFormat('en-GB', {
    timeZone,
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
    hour12: false,
  });
  for (const part of formatter.formatToParts(d)) {
    parts[part.type] = part.value;
  }
  const yyyy = parts.year || String(d.getFullYear());
  const MM = parts.month || String(d.getMonth() + 1).padStart(2, '0');
  const dd = parts.day || String(d.getDate()).padStart(2, '0');
  const HH = parts.hour === '24' ? '00' : (parts.hour || '00');
  const mm = parts.minute || '00';
  const ss = parts.second || '00';

  if (fmt === 'dd.MM.yyyy HH:mm') return `${dd}.${MM}.${yyyy} ${HH}:${mm}`;
  if (fmt === 'dd.MM.yyyy') return `${dd}.${MM}.${yyyy}`;
  if (fmt === 'yyyy-MM-dd') return `${yyyy}-${MM}-${dd}`;
  if (fmt === 'd') return String(Number(dd));
  if (fmt === 'M') return String(Number(MM));
  return String(fmt || 'yyyy-MM-dd')
    .replace(/yyyy/g, yyyy)
    .replace(/MM/g, MM)
    .replace(/dd/g, dd)
    .replace(/HH/g, HH)
    .replace(/mm/g, mm)
    .replace(/ss/g, ss);
}

function formatDisplayCell(val) {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date) return formatDateInTz(val, 'Europe/Berlin', 'dd.MM.yyyy');
  if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
  return String(val);
}

function trimLastRow(rows) {
  let last = 0;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (Array.isArray(r) && r.some(v => v !== '' && v !== null && v !== undefined)) {
      last = i + 1;
    }
  }
  return last;
}

function trimLastCol(rows, lastRow) {
  let last = 0;
  for (let i = 0; i < lastRow; i++) {
    const r = rows[i] || [];
    for (let j = 0; j < r.length; j++) {
      if (r[j] !== '' && r[j] !== null && r[j] !== undefined) {
        if (j + 1 > last) last = j + 1;
      }
    }
  }
  return last;
}

function makeRange(sheet, r, c, nr, nc) {
  const range = {
    getRow() { return r; },
    getColumn() { return c; },
    getNumRows() { return nr; },
    getNumColumns() { return nc; },
    getLastRow() { return r + nr - 1; },
    getLastColumn() { return c + nc - 1; },
    getSheet() { return sheet; },
    getA1Notation() {
      const start = colToLetter(c) + r;
      if (nr === 1 && nc === 1) return start;
      return start + ':' + colToLetter(c + nc - 1) + (r + nr - 1);
    },
    getValues() {
      const out = [];
      for (let i = 0; i < nr; i++) {
        const row = sheet.rows[r - 1 + i] || [];
        const copy = [];
        for (let j = 0; j < nc; j++) {
          const v = row[c - 1 + j];
          copy.push(v === undefined || v === null ? '' : v);
        }
        out.push(copy);
      }
      return out;
    },
    getDisplayValues() {
      return this.getValues().map(row => row.map(formatDisplayCell));
    },
    getValue() {
      return this.getValues()[0][0];
    },
    getDisplayValue() {
      return formatDisplayCell(this.getValue());
    },
    setValues(matrix) {
      if (!Array.isArray(matrix)) return this;
      for (let i = 0; i < matrix.length; i++) {
        const rowIdx = r - 1 + i;
        while (sheet.rows.length <= rowIdx) sheet.rows.push([]);
        const row = sheet.rows[rowIdx];
        const src = matrix[i] || [];
        for (let j = 0; j < src.length; j++) {
          const colIdx = c - 1 + j;
          while (row.length <= colIdx) row.push('');
          row[colIdx] = src[j] === undefined || src[j] === null ? '' : src[j];
        }
      }
      sheet._maxRows = Math.max(sheet._maxRows, r + matrix.length - 1);
      sheet._maxCols = Math.max(sheet._maxCols, c + nc - 1);
      return this;
    },
    setValue(val) {
      const v = val === undefined || val === null ? '' : val;
      for (let i = 0; i < nr; i++) {
        const rowIdx = r - 1 + i;
        while (sheet.rows.length <= rowIdx) sheet.rows.push([]);
        const row = sheet.rows[rowIdx];
        for (let j = 0; j < nc; j++) {
          const colIdx = c - 1 + j;
          while (row.length <= colIdx) row.push('');
          row[colIdx] = v;
        }
      }
      sheet._maxRows = Math.max(sheet._maxRows, r + nr - 1);
      sheet._maxCols = Math.max(sheet._maxCols, c + nc - 1);
      return this;
    },
    clearContent() {
      return this.setValue('');
    },
    clear() {
      return this.setValue('');
    },
    getRichTextValue() {
      return sheet._richText.get(`${r},${c}`) || null;
    },
    setRichTextValue(rtv) {
      sheet._richText.set(`${r},${c}`, rtv);
      if (rtv && typeof rtv.getText === 'function') this.setValue(rtv.getText());
      return this;
    },
    setBackground() { return this; },
    setFontColor() { return this; },
    setFontWeight() { return this; },
    setFontSize() { return this; },
    setHorizontalAlignment() { return this; },
    setVerticalAlignment() { return this; },
    setNumberFormat() { return this; },
    setWrap() { return this; },
    setBorder() { return this; },
    createFilter() {
      sheet._filter = { remove() { sheet._filter = null; } };
      return sheet._filter;
    },
  };
  return range;
}

let nextSheetId = 100;

function makeSheet(name, rows, hidden) {
  const sid = nextSheetId++;
  const sheet = {
    rows: (rows || []).map(r => r.slice()),
    _name: name,
    _hidden: !!hidden,
    _sheetId: sid,
    _maxRows: Math.max(1000, (rows || []).length + 20),
    _maxCols: Math.max(40, ...((rows || []).map(r => r.length))),
    _filter: null,
    _charts: [],
    _colWidths: new Map(),
    _richText: new Map(),
    _protections: [],
    getName() { return this._name; },
    setName(n) { this._name = String(n); return this; },
    getSheetId() { return this._sheetId; },
    getLastRow() { return trimLastRow(this.rows); },
    getLastColumn() {
      const lr = this.getLastRow();
      return Math.max(1, trimLastCol(this.rows, lr));
    },
    getMaxRows() { return Math.max(this._maxRows, this.getLastRow()); },
    getMaxColumns() { return Math.max(this._maxCols, this.getLastColumn()); },
    insertRowsAfter(afterPos, count) {
      this._maxRows += Number(count || 1);
      return this;
    },
    insertColumnsAfter(afterPos, count) {
      this._maxCols += Number(count || 1);
      return this;
    },
    deleteRow(rowNum) {
      const idx = Number(rowNum) - 1;
      if (idx >= 0 && idx < this.rows.length) this.rows.splice(idx, 1);
      return this;
    },
    appendRow(arr) {
      const next = this.getLastRow() + 1;
      this.getRange(next, 1, 1, arr.length).setValues([arr]);
      return this;
    },
    getRange(a1OrRow, col, numRows, numCols) {
      if (typeof a1OrRow === 'string') {
        const p = parseA1(a1OrRow);
        return makeRange(this, p.r, p.c, p.nr, p.nc);
      }
      return makeRange(this, Number(a1OrRow), Number(col), Number(numRows || 1), Number(numCols || 1));
    },
    getRangeList(a1List) {
      const ranges = (a1List || []).map(a1 => this.getRange(a1));
      return {
        getRanges() { return ranges; },
        setValue(v) { ranges.forEach(r => r.setValue(v)); return this; },
        clearContent() { ranges.forEach(r => r.clearContent()); return this; },
      };
    },
    clear() {
      this.rows = [];
      this._richText.clear();
      return this;
    },
    clearConditionalFormatRules() { return this; },
    isSheetHidden() { return this._hidden; },
    hideSheet() { this._hidden = true; return this; },
    showSheet() { this._hidden = false; return this; },
    setFrozenRows() { return this; },
    setFrozenColumns() { return this; },
    setHiddenGridlines() { return this; },
    getColumnWidth(c) { return this._colWidths.get(c) || 100; },
    setColumnWidth(c, w) { this._colWidths.set(c, w); return this; },
    autoResizeColumns() { return this; },
    getFilter() { return this._filter; },
    getCharts() { return this._charts.slice(); },
    removeChart(c) { this._charts = this._charts.filter(x => x !== c); },
    insertChart(c) { this._charts.push(c); },
    getProtections() { return this._protections.slice(); },
    protect() {
      const prot = {
        _desc: '',
        setDescription(d) { this._desc = d; return this; },
        getDescription() { return this._desc; },
        setWarningOnly() { return this; },
      };
      this._protections.push(prot);
      return prot;
    },
  };
  return sheet;
}

function makeWorkbook(id, sheetsMap) {
  const sheets = Object.assign({}, sheetsMap);
  return {
    getId() { return id; },
    getUrl() { return `https://docs.google.com/spreadsheets/d/${id}/edit`; },
    getSheetByName(name) { return sheets[name] || null; },
    getSheets() { return Object.values(sheets); },
    insertSheet(name) {
      sheets[name] = makeSheet(name, [], false);
      return sheets[name];
    },
    getActiveSheet() { return Object.values(sheets)[0] || null; },
    setActiveSheet() {},
    _sheets: sheets,
  };
}

function daysAgo(n) {
  const d = new Date();
  d.setHours(12, 0, 0, 0);
  d.setDate(d.getDate() - n);
  return d;
}

function buildSeededWorkbooks() {
  const stagebuchId = '1UW31EbTc2COSbyxEEnb7hzs1R1pelbFWRc4a-8X1m-8';
  const trainerId = '1oiePyNhiiDC_EvDYanE1H1Pd80cUV2mKKxIzgsAwyiM';
  const regenPlanId = 'PLAN-20665887-4a91-4de5-b9f7-ec6c657e4c2f';
  const startDate = daysAgo(52); // ~Week 8

  // 1. Konfiguration
  const configRows = [
    ['Schluessel', 'Wert', 'Hinweis'],
    ['Version', '7.29.20', 'Runtime'],
    ['Startdatum', startDate, 'Woche 1'],
    ['Startgewicht_kg', 63.4, 'Optional'],
    ['Aktive_Woche_Override', 8, 'Aktive Woche'],
    ['WebApp_URL', '', 'Local dev server'],
    ['Daily_Form_ID', '', ''],
    ['Feedback_Form_ID', '', ''],
    ['Letzte_Aktualisierung', new Date(), ''],
  ];

  // 2. Trainingsplaene (Plan-Registry)
  const planRegistryRows = [
    ['Trainingsplan_ID', 'Code', 'Bezeichnung', 'Template_Tab', 'Aktiv', 'Erstellt'],
    ['MAIN', 'MAIN', 'Hauptplan', 'Trainingsplan- Template - Mona', true, startDate],
    [regenPlanId, 'REGEN-RA', 'Regeneration Rechter Arm', 'Trainingsplan- Regeneration Rechter Arm', true, daysAgo(14)],
  ];

  // 3. Trainingsplan_Coach
  const planHeaders = [
    'Plan_ID', 'Woche', 'Einheit', 'Wochentag', 'Einheitsname', 'Uebung_ID',
    'Position', 'Muskelgruppe', 'Uebung', 'Saetze_SOLL', 'Wdh_SOLL',
    'Gewicht_SOLL_kg', 'RIR_SOLL', 'Technik', 'Plan_Notiz', 'Aktiv',
    'Qualitaetsflags', 'Planposition_ID', 'Trainingsplan_ID',
  ];

  const mainTemplates = [
    // Unit A: Oberkörper Push
    { unit: 'A', day: 'Montag', unitName: 'Oberkörper Push', pos: 1, exId: 'E-MAIN-A1', ppId: 'PP-MAIN-A1', muscle: 'Brust', name: 'Schrägbankdrücken KH', sets: 3, reps: '8-10', weight: '14', rir: '2', tech: 'Kontrollierte Exzentrik (2s)', note: 'Schulterblätter fixieren' },
    { unit: 'A', day: 'Montag', unitName: 'Oberkörper Push', pos: 2, exId: 'E-MAIN-A2', ppId: 'PP-MAIN-A2', muscle: 'Schultern', name: 'Schulterdrücken Maschine', sets: 3, reps: '10-12', weight: '20', rir: '2', tech: 'Voller Bewegungsumfang', note: '' },
    { unit: 'A', day: 'Montag', unitName: 'Oberkörper Push', pos: 3, exId: 'E-MAIN-A3', ppId: 'PP-MAIN-A3', muscle: 'Schultern', name: 'Seitheben Kabel', sets: 3, reps: '12-15', weight: '5', rir: '1', tech: 'Kurze Pause oben', note: '' },
    { unit: 'A', day: 'Montag', unitName: 'Oberkörper Push', pos: 4, exId: 'E-MAIN-A4', ppId: 'PP-MAIN-A4', muscle: 'Trizeps', name: 'Trizepsdrücken Seil', sets: 3, reps: '10-12', weight: '17.5', rir: '1', tech: 'Ellenbogen ruhig halten', note: '' },
    // Unit B: Unterkörper
    { unit: 'B', day: 'Mittwoch', unitName: 'Unterkörper', pos: 1, exId: 'E-MAIN-B1', ppId: 'PP-MAIN-B1', muscle: 'Beine', name: 'Beinpresse 45°', sets: 3, reps: '8-10', weight: '110', rir: '2', tech: 'Tiefe kontrollieren', note: 'Füße schulterbreit' },
    { unit: 'B', day: 'Mittwoch', unitName: 'Unterkörper', pos: 2, exId: 'E-MAIN-B2', ppId: 'PP-MAIN-B2', muscle: 'Beinbeuger', name: 'Rumänisches Kreuzheben KH', sets: 3, reps: '8-10', weight: '20', rir: '2', tech: 'Hüfte nach hinten schieben', note: '' },
    { unit: 'B', day: 'Mittwoch', unitName: 'Unterkörper', pos: 3, exId: 'E-MAIN-B3', ppId: 'PP-MAIN-B3', muscle: 'Gluteus', name: 'Hip Thrust Maschine', sets: 3, reps: '10-12', weight: '60', rir: '1', tech: '1s Peak-Kontraktion', note: '' },
    { unit: 'B', day: 'Mittwoch', unitName: 'Unterkörper', pos: 4, exId: 'E-MAIN-B4', ppId: 'PP-MAIN-B4', muscle: 'Rückenstrecker', name: 'Hyperextensions', sets: 2, reps: '12-15', weight: '10', rir: '2', tech: 'Ruhiges Tempo', note: '' },
    // Unit C: Oberkörper Pull
    { unit: 'C', day: 'Freitag', unitName: 'Oberkörper Pull', pos: 1, exId: 'E-MAIN-C1', ppId: 'PP-MAIN-C1', muscle: 'Rücken', name: 'Latzug weit', sets: 3, reps: '8-10', weight: '40', rir: '2', tech: 'Brust zur Stange führen', note: '' },
    { unit: 'C', day: 'Freitag', unitName: 'Oberkörper Pull', pos: 2, exId: 'E-MAIN-C2', ppId: 'PP-MAIN-C2', muscle: 'Rücken', name: 'ISO Lateral Row', sets: 3, reps: '10-12', weight: '32.5', rir: '2', tech: 'Schulterblatt bewusst zurückziehen', note: '' },
    { unit: 'C', day: 'Freitag', unitName: 'Oberkörper Pull', pos: 3, exId: 'E-MAIN-C3', ppId: 'PP-MAIN-C3', muscle: 'Hintere Schulter', name: 'Face Pulls Seil', sets: 3, reps: '12-15', weight: '15', rir: '2', tech: 'Außenrotation am Ende', note: '' },
    { unit: 'C', day: 'Freitag', unitName: 'Oberkörper Pull', pos: 4, exId: 'E-MAIN-C4', ppId: 'PP-MAIN-C4', muscle: 'Bizeps', name: 'Hammer Curls KH', sets: 3, reps: '10-12', weight: '8', rir: '1', tech: 'Ohne Schwung', note: '' },
  ];

  const regenTemplates = [
    { unit: 'A', day: 'Dienstag', unitName: 'Reha Schulter & Arm A', pos: 1, exId: 'E-REG-A1', ppId: 'PP-REG-A1', muscle: 'Rotatoren', name: 'Außenrotation Kabel', sets: 3, reps: '15-20', weight: '2.5', rir: '3', tech: 'Schmerzfrei, langsames Tempo', note: 'Ellenbogen am Körper' },
    { unit: 'A', day: 'Dienstag', unitName: 'Reha Schulter & Arm A', pos: 2, exId: 'E-REG-A2', ppId: 'PP-REG-A2', muscle: 'Schultern', name: 'Seitheben KH', sets: 3, reps: '15-18', weight: '5', rir: '2', tech: 'Leichte Vorneigung', note: '' },
    { unit: 'A', day: 'Dienstag', unitName: 'Reha Schulter & Arm A', pos: 3, exId: 'E-REG-A3', ppId: 'PP-REG-A3', muscle: 'Core', name: 'Beinheben gestützt', sets: 3, reps: '12-15', weight: '', rir: '2', tech: 'Kontrolliert absenken', note: 'Körpergewicht' },
    { unit: 'B', day: 'Donnerstag', unitName: 'Reha Schulter & Arm B', pos: 1, exId: 'E-REG-B1', ppId: 'PP-REG-B1', muscle: 'Rücken', name: 'Einarmiges Rudern Kabel', sets: 3, reps: '12-15', weight: '12.5', rir: '2', tech: 'Rechten Arm sauber führen', note: '' },
    { unit: 'B', day: 'Donnerstag', unitName: 'Reha Schulter & Arm B', pos: 2, exId: 'E-REG-B2', ppId: 'PP-REG-B2', muscle: 'Bizeps', name: 'Konzentrationscurls KH', sets: 3, reps: '12-15', weight: '6', rir: '2', tech: '3s negativ', note: '' },
  ];

  const planRows = [planHeaders];
  for (let w = 1; w <= 8; w++) {
    for (const t of mainTemplates) {
      planRows.push([
        `P-MAIN-W${w}-${t.unit}-${t.pos}`, w, t.unit, t.day, t.unitName, t.exId,
        t.pos, t.muscle, t.name, t.sets, t.reps, t.weight, t.rir, t.tech, t.note,
        true, '', t.ppId, 'MAIN',
      ]);
    }
  }
  for (let w = 1; w <= 2; w++) {
    for (const t of regenTemplates) {
      planRows.push([
        `P-REG-W${w}-${t.unit}-${t.pos}`, w, t.unit, t.day, t.unitName, t.exId,
        t.pos, t.muscle, t.name, t.sets, t.reps, t.weight, t.rir, t.tech, t.note,
        true, '', t.ppId, regenPlanId,
      ]);
    }
  }

  // 4. Trainingssessions (Week 6 & 7 MAIN completed -> unlocks Week 8; Week 1 REGEN-RA completed -> unlocks Week 2)
  const sessionHeaders = [
    'Session_ID', 'Woche', 'Einheit', 'Trainer_Plantab', 'Beginn', 'Ende',
    'Status', 'Dauer_min', 'Anstrengung', 'Energie', 'Zufriedenheit', 'Feedback',
    'Aktualisiert', 'Rev', 'Trainingsplan_ID',
  ];
  const sessionRows = [sessionHeaders];
  const mainSessionMeta = [
    { w: 6, unit: 'A', days: 16, dur: 52, eff: 4, eng: 4, sat: 4, fb: 'Solider Einstieg' },
    { w: 6, unit: 'B', days: 14, dur: 58, eff: 4, eng: 4, sat: 5, fb: 'Beinpresse sehr stabil' },
    { w: 6, unit: 'C', days: 12, dur: 49, eff: 3, eng: 4, sat: 4, fb: 'Gutes Muskelgefühl im Rücken' },
    { w: 7, unit: 'A', days: 9, dur: 54, eff: 4, eng: 5, sat: 5, fb: 'Steigerung beim Schrägbankdrücken' },
    { w: 7, unit: 'B', days: 7, dur: 56, eff: 4, eng: 4, sat: 4, fb: 'Konstante Leistung' },
    { w: 7, unit: 'C', days: 5, dur: 51, eff: 4, eng: 4, sat: 5, fb: 'Starke Pull-Einheit' },
  ];
  for (const s of mainSessionMeta) {
    const start = daysAgo(s.days);
    const end = new Date(start.getTime() + s.dur * 60000);
    sessionRows.push([
      `MAIN_${s.w}_MAIN_${s.unit}`, s.w, s.unit, 'Trainingsplan- Template - Mona',
      start, end, 'ABGESCHLOSSEN', s.dur, s.eff, s.eng, s.sat, s.fb, end, 1, 'MAIN',
    ]);
  }
  const regenSessionMeta = [
    { w: 1, unit: 'A', days: 8, dur: 35, eff: 3, eng: 4, sat: 5, fb: 'Schulter völlig schmerzfrei' },
    { w: 1, unit: 'B', days: 6, dur: 32, eff: 3, eng: 4, sat: 4, fb: 'Gute Kontrolle rechts' },
  ];
  for (const s of regenSessionMeta) {
    const start = daysAgo(s.days);
    const end = new Date(start.getTime() + s.dur * 60000);
    sessionRows.push([
      `REGEN-RA_${s.w}_REGEN-RA_${s.unit}`, s.w, s.unit, 'Trainingsplan- Regeneration Rechter Arm',
      start, end, 'ABGESCHLOSSEN', s.dur, s.eff, s.eng, s.sat, s.fb, end, 1, regenPlanId,
    ]);
  }

  // 5. Trainingssaetze
  const setHeaders = [
    'Record_ID', 'Datum', 'Woche', 'Einheit', 'Uebung_ID', 'Uebung', 'Muskelgruppe',
    'Satz_Nr', 'Gewicht_kg', 'Wiederholungen', 'RIR', 'Notiz', 'Quelle', 'Datumstyp',
    'Qualitaetsflags', 'Aktiv', 'Volumen_kg', 'Position', 'Planposition_ID',
    'Session_ID', 'Trainingsplan_ID', 'Rev', 'Request_ID',
  ];
  const setRows = [setHeaders];
  for (const s of mainSessionMeta) {
    const dt = daysAgo(s.days);
    const sid = `MAIN_${s.w}_MAIN_${s.unit}`;
    const exercises = mainTemplates.filter(t => t.unit === s.unit);
    for (const ex of exercises) {
      const baseWeight = Number(ex.weight);
      const wFactor = s.w === 7 ? 1 : 0.95;
      const kg = Math.round(baseWeight * wFactor * 2) / 2;
      const planId = `P-MAIN-W${s.w}-${ex.unit}-${ex.pos}`;
      for (let setNr = 1; setNr <= ex.sets; setNr++) {
        const reps = (s.w === 7 ? 10 : 9) - Math.floor((setNr - 1) / 2);
        const recId = `${sid}_${planId.replace(/_/g, '-')}_${setNr}`;
        setRows.push([
          recId, dt, s.w, s.unit, ex.exId, ex.name, ex.muscle, setNr,
          kg, reps, Number(ex.rir), '', 'WEBAPP_V718', 'TATSAECHLICH_ERFASST',
          '', true, Math.round(kg * reps * 100) / 100, ex.pos, ex.ppId,
          sid, 'MAIN', 1, '',
        ]);
      }
    }
  }
  for (const s of regenSessionMeta) {
    const dt = daysAgo(s.days);
    const sid = `REGEN-RA_${s.w}_REGEN-RA_${s.unit}`;
    const exercises = regenTemplates.filter(t => t.unit === s.unit);
    for (const ex of exercises) {
      const kg = ex.weight === '' ? '' : Number(ex.weight);
      const planId = `P-REG-W${s.w}-${ex.unit}-${ex.pos}`;
      for (let setNr = 1; setNr <= ex.sets; setNr++) {
        const reps = 16 - (setNr - 1);
        const recId = `${sid}_${planId.replace(/_/g, '-')}_${setNr}`;
        setRows.push([
          recId, dt, s.w, s.unit, ex.exId, ex.name, ex.muscle, setNr,
          kg, reps, Number(ex.rir), '', 'WEBAPP_V718', 'TATSAECHLICH_ERFASST',
          kg === '' ? 'GEWICHT_LEER_ODER_KOERPERGEWICHT' : '', true,
          kg === '' ? '' : Math.round(kg * reps * 100) / 100, ex.pos, ex.ppId,
          sid, regenPlanId, 1, '',
        ]);
      }
    }
  }

  // 6. Tagesdaten (21 days of check-ins for wellness charts)
  const dailyHeaders = [
    'Record_ID', 'Datum', 'Gewicht_kg', 'Uhrzeit', 'Protein_g', 'Kohlenhydrate_g',
    'Fett_g', 'Ballaststoffe_g', 'Protein_Feedings', 'Saettigung', 'Schritte',
    'Schlaf_h', 'Energie', 'Cardio_min', 'Cardio_Typ', 'Einheit', 'Ziel',
    'Ernaehrungsaenderung', 'Notizen', 'Quelle', 'Datenstatus', 'Qualitaetsflags',
    'Kalorien_kcal', 'Taille_cm', 'Brust_cm', 'Huefte_cm', 'Oberarm_cm', 'Oberschenkel_cm',
  ];
  const dailyRows = [dailyHeaders];
  for (let i = 20; i >= 0; i--) {
    const dt = daysAgo(i);
    const iso = formatDateInTz(dt, 'Europe/Berlin', 'yyyy-MM-dd');
    const weight = Math.round((63.1 - (20 - i) * 0.03 + Math.sin(i) * 0.15) * 100) / 100;
    const protein = 132 + (i % 5) * 4;
    const carbs = 210 + (i % 4) * 12;
    const fat = 56 + (i % 3) * 3;
    const kcal = Math.round(protein * 4.1 + carbs * 4.1 + fat * 9.3);
    const steps = 8200 + (i % 6) * 950;
    const sleep = Math.round((7.2 + (i % 4) * 0.25) * 10) / 10;
    dailyRows.push([
      `D-${iso}`, dt, weight, '07:15', protein, carbs, fat, 28 + (i % 5),
      4, 4, steps, sleep, '4 - gut', i % 3 === 0 ? 25 : 0, i % 3 === 0 ? 'Walking' : '',
      '', '', '', '', 'FORM', 'ERFASST', '', kcal, 68.5, 90.0, 96.5, 29.5, 55.0,
    ]);
  }

  // 7. Zielvorgaben
  const goalHeaders = [
    'Woche', 'Gewicht_SOLL_kg', 'Kalorien_SOLL', 'Protein_SOLL_g', 'Kohlenhydrate_SOLL_g',
    'Fett_SOLL_g', 'Ballaststoffe_SOLL_g', 'Feedings_SOLL', 'Saettigung_SOLL',
    'Schritte_SOLL', 'Cardio_SOLL_min', 'Coach_Notizen',
  ];
  const goalRows = [goalHeaders];
  for (let w = 5; w <= 9; w++) {
    goalRows.push([w, 62.5, 1950, 135, 215, 58, 30, 4, 4, 9000, 75, '']);
  }

  // 8. Remaining required sheets
  const feedbackHeaders = ['Datum', 'Woche', 'Einheit', 'Schlaf_h', 'Stress', 'Trainingslust', 'Session_RIR', 'Regeneration', 'Bewertung', 'Quelle', 'Session_ID'];
  const statusHeaders = ['Trainingsplan_ID', 'Woche', 'Einheit', 'Position', 'Plan_ID', 'Uebung', 'Saetze_SOLL', 'Saetze_erfasst', 'Status_Uebung', 'Status_Einheit', 'Letztes_Datum', 'Qualitaetsflags'];
  const weeklyHeaders = [
    'Woche', 'Von', 'Bis', 'Checkins', 'Gewicht_IST_kg', 'Gewicht_Delta_kg',
    'Kalorien_IST', 'Protein_IST_g', 'Kohlenhydrate_IST_g', 'Fett_IST_g',
    'Ballaststoffe_IST_g', 'Feedings_IST', 'Saettigung_IST', 'Schritte_IST',
    'Schlaf_IST_h', 'Cardio_IST_min', 'Trainingssaetze_IST', 'Trainingsvolumen_kg',
    'Gewichtstage', 'Makrotage', 'Datenqualitaet', 'Gewicht_SOLL_kg', 'Kalorien_SOLL',
    'Protein_SOLL_g', 'Kohlenhydrate_SOLL_g', 'Fett_SOLL_g', 'Ballaststoffe_SOLL_g',
    'Feedings_SOLL', 'Saettigung_SOLL', 'Schritte_SOLL', 'Cardio_SOLL_min',
  ];
  const videoHeaders = ['Video_ID', 'Datum', 'Session_ID', 'Woche', 'Einheit', 'Plan_ID', 'Planposition_ID', 'Uebung_ID', 'Uebung', 'Drive_File_ID', 'Dateiname', 'Groesse_Bytes'];
  const conflictHeaders = ['Ref', 'Status', 'Trainingsplan_ID', 'Woche', 'Einheit', 'Position', 'Uebung', 'Satz_Nr', 'Trainer_Gewicht', 'Trainer_Wdh', 'App_Gewicht', 'App_Wdh', 'Hinweis', 'Aktualisiert'];
  const auditHeaders = ['Zeitpunkt', 'Trainingsplan_ID', 'Woche', 'Einheit', 'Position', 'Typ', 'Detail', 'Status'];

  const stagebuchSheets = {
    START: makeSheet('START', [['Trainingstagebuch | Start']], false),
    Konfiguration: makeSheet('Konfiguration', configRows, false),
    Trainingsplaene: makeSheet('Trainingsplaene', planRegistryRows, true),
    Trainingsplan_Coach: makeSheet('Trainingsplan_Coach', planRows, false),
    Trainingssessions: makeSheet('Trainingssessions', sessionRows, false),
    Trainingssaetze: makeSheet('Trainingssaetze', setRows, true),
    Tagesdaten: makeSheet('Tagesdaten', dailyRows, true),
    Zielvorgaben: makeSheet('Zielvorgaben', goalRows, false),
    Trainingsfeedback: makeSheet('Trainingsfeedback', [feedbackHeaders], false),
    Trainingsstatus: makeSheet('Trainingsstatus', [statusHeaders], true),
    Wochenreport: makeSheet('Wochenreport', [weeklyHeaders], false),
    Datenqualitaet: makeSheet('Datenqualitaet', [['Prioritaet', 'Typ', 'Datensatz', 'Feld', 'Originalwert', 'Behandlung']], false),
    Datentracker: makeSheet('Datentracker', [['Datentracker']], false),
    Datenvisualisierung: makeSheet('Datenvisualisierung', [['Datenvisualisierung']], false),
    ChartData: makeSheet('ChartData', [['ChartData']], true),
    QA_Systemtest: makeSheet('QA_Systemtest', [['QA_Systemtest']], false),
    Linkpruefung: makeSheet('Linkpruefung', [['Objekt', 'URL', 'Status']], false),
    Trainer_Plan_Aenderungen: makeSheet('Trainer_Plan_Aenderungen', [auditHeaders], true),
    Trainer_Istwerte_Abgleich: makeSheet('Trainer_Istwerte_Abgleich', [conflictHeaders], true),
    Uebungsvideos: makeSheet('Uebungsvideos', [videoHeaders], true),
    Trainingshistorie: makeSheet('Trainingshistorie', [['Woche', 'Trainingsplan', 'Übung', 'Übungs-ID', 'Position', 'Satz #', 'Gewicht (kg)', 'Wiederholungen', 'RIR', 'Datum', 'Session-ID', 'Quelle', 'Volumen (kg)', 'Tendenz', 'Δ Volumen (%)']], false),
  };

  const trainerSheets = {
    'Trainingsplan- Template - Mona': makeSheet('Trainingsplan- Template - Mona', [['Trainingsplan Template']], false),
    'Trainingsplan Woche 11-20': makeSheet('Trainingsplan Woche 11-20', [['Trainingsplan Woche 11-20']], false),
    'Trainingsplan- Regeneration Rechter Arm': makeSheet('Trainingsplan- Regeneration Rechter Arm', [['Regeneration Rechter Arm']], false),
  };

  return {
    [stagebuchId]: makeWorkbook(stagebuchId, stagebuchSheets),
    [trainerId]: makeWorkbook(trainerId, trainerSheets),
  };
}

function createGasRuntime() {
  const workbooks = buildSeededWorkbooks();
  const stagebuchId = '1UW31EbTc2COSbyxEEnb7hzs1R1pelbFWRc4a-8X1m-8';
  const trainerId = '1oiePyNhiiDC_EvDYanE1H1Pd80cUV2mKKxIzgsAwyiM';

  const propsStore = new Map([
    ['V5_INSTALLATION_ID', 'local-dev-install'],
    ['V5_SPREADSHEET_ID', stagebuchId],
    ['V5_VERSION', '7.29.20'],
    ['ORIGINAL_SYNC_V77_TARGET_ID', trainerId],
  ]);

  const cacheStore = new Map();
  const driveFolders = new Map();
  const driveFiles = new Map();

  function makeDriveFolder(id, name) {
    return {
      getId() { return id; },
      getName() { return name || 'Trainingsvideos (Lokal)'; },
      getUrl() { return `https://drive.google.com/drive/folders/${encodeURIComponent(id)}`; },
      createFile(fileName, content) {
        const fid = 'local-file-' + crypto.randomUUID();
        const fileObj = {
          getId() { return fid; },
          getName() { return String(fileName || 'video.mp4'); },
          getUrl() { return `https://drive.google.com/file/d/${fid}/view`; },
          getSize() { return Buffer.byteLength(String(content || '')); },
          setTrashed() {},
        };
        driveFiles.set(fid, fileObj);
        return fileObj;
      },
    };
  }

  function createHtmlOutput(rawHtml) {
    let html = String(rawHtml || '');
    let title = '';
    const out = {
      append(chunk) { html += String(chunk || ''); return out; },
      setTitle(t) { title = String(t || ''); return out; },
      getTitle() { return title; },
      addMetaTag() { return out; },
      setWidth() { return out; },
      setHeight() { return out; },
      getContent() { return html; },
    };
    return out;
  }

  const sandbox = {
    console,
    JSON, Math, Date, Number, String, Array, Object, Set, Map, Promise, RegExp, Error,
    TypeError, RangeError, SyntaxError,
    Boolean, isFinite, isNaN, parseInt, parseFloat,
    encodeURIComponent, decodeURIComponent, encodeURI, decodeURI,
    Intl,
    SpreadsheetApp: {
      ProtectionType: { SHEET: 'SHEET', RANGE: 'RANGE' },
      openById(id) {
        const wb = workbooks[String(id)];
        if (!wb) throw new Error('Spreadsheet not found: ' + id);
        return wb;
      },
      getActiveSpreadsheet() {
        return workbooks[stagebuchId];
      },
      flush() {},
      getUi() {
        throw new Error('Spreadsheet UI is not available in Web-App mode.');
      },
      newRichTextValue() {
        let text = '';
        let url = '';
        const b = {
          setText(t) { text = String(t || ''); return b; },
          setLinkUrl(u) { url = String(u || ''); return b; },
          build() {
            return { getText: () => text, getLinkUrl: () => url };
          },
        };
        return b;
      },
    },
    PropertiesService: {
      getScriptProperties() {
        return {
          getProperty(k) { return propsStore.has(String(k)) ? propsStore.get(String(k)) : null; },
          setProperty(k, v) { propsStore.set(String(k), String(v)); },
          setProperties(obj, deleteAllOthers) {
            if (deleteAllOthers) propsStore.clear();
            Object.entries(obj || {}).forEach(([k, v]) => propsStore.set(String(k), String(v)));
          },
          deleteProperty(k) { propsStore.delete(String(k)); },
          getProperties() { return Object.fromEntries(propsStore.entries()); },
        };
      },
    },
    LockService: {
      getScriptLock() {
        return { tryLock: () => true, waitLock() {}, hasLock: () => true, releaseLock() {} };
      },
      getUserLock() {
        return { tryLock: () => true, waitLock() {}, hasLock: () => true, releaseLock() {} };
      },
    },
    CacheService: {
      getScriptCache() {
        return {
          get(k) {
            const entry = cacheStore.get(String(k));
            if (!entry) return null;
            if (entry.exp && Date.now() > entry.exp) {
              cacheStore.delete(String(k));
              return null;
            }
            return entry.val;
          },
          put(k, v, ttlSec) {
            const exp = ttlSec ? Date.now() + Number(ttlSec) * 1000 : 0;
            cacheStore.set(String(k), { val: String(v), exp });
          },
          remove(k) { cacheStore.delete(String(k)); },
          removeAll(keys) { (keys || []).forEach(k => cacheStore.delete(String(k))); },
        };
      },
    },
    Utilities: {
      getUuid: () => crypto.randomUUID(),
      formatDate: (d, tz, fmt) => formatDateInTz(d, tz, fmt),
      base64EncodeWebSafe(input) {
        if (Array.isArray(input)) {
          const bytes = Buffer.from(input.map(b => (b < 0 ? b + 256 : b) & 0xff));
          return bytes.toString('base64url');
        }
        return Buffer.from(input).toString('base64url');
      },
      base64Decode(str) {
        return Array.from(Buffer.from(String(str || ''), 'base64'));
      },
      computeDigest(_alg, input) {
        return Array.from(crypto.createHash('sha256').update(String(input || '')).digest());
      },
      newBlob(bytes, mime, name) {
        const buf = Array.isArray(bytes) ? Buffer.from(bytes) : Buffer.from(String(bytes || ''));
        return {
          getBytes: () => Array.from(buf),
          getContentType: () => mime || 'application/octet-stream',
          getName: () => name || 'file',
        };
      },
      sleep() {},
      DigestAlgorithm: { SHA_256: 'SHA_256' },
    },
    Logger: {
      log(...args) { console.log('[GAS]', ...args); },
    },
    ScriptApp: {
      getService() {
        return { getUrl: () => '' };
      },
      getProjectTriggers() { return []; },
      deleteTrigger() {},
      newTrigger() {
        const b = {
          forSpreadsheet() { return b; },
          forForm() { return b; },
          timeBased() { return b; },
          after() { return b; },
          everyHours() { return b; },
          onEdit() { return b; },
          onFormSubmit() { return b; },
          create() { return { getHandlerFunction: () => '' }; },
        };
        return b;
      },
      getOAuthToken() { return ''; },
    },
    HtmlService: {
      createHtmlOutputFromFile(name) {
        const filePath = path.join(CODE_DIR, `${name}.html`);
        return createHtmlOutput(fs.readFileSync(filePath, 'utf8'));
      },
      createHtmlOutput(html) {
        return createHtmlOutput(html);
      },
    },
    ContentService: {
      MimeType: { JSON: 'application/json', TEXT: 'text/plain' },
      createTextOutput(content) {
        let mime = 'text/plain';
        return {
          setMimeType(m) { mime = m; return this; },
          getMimeType() { return mime; },
          getContent() { return String(content || ''); },
        };
      },
    },
    MailApp: {
      sendEmail(to, subject) {
        console.log('[GAS MailApp stub]', { to, subject });
      },
    },
    DriveApp: {
      getFolderById(id) {
        const key = String(id || '');
        if (!driveFolders.has(key)) driveFolders.set(key, makeDriveFolder(key, 'Trainingsvideos (Lokal)'));
        return driveFolders.get(key);
      },
      getFolderByIdAndResourceKey(id) {
        return this.getFolderById(id);
      },
      getFileById(id) {
        const f = driveFiles.get(String(id));
        if (!f) throw new Error('File not found: ' + id);
        return f;
      },
    },
    FormApp: {
      ItemType: { LIST: 'LIST' },
      openById() { throw new Error('Forms not connected in local preview.'); },
    },
    Session: {
      getScriptTimeZone() { return 'Europe/Berlin'; },
      getActiveUser() { return { getEmail: () => 'local@monas-trainingsplan.local' }; },
    },
    Charts: {
      ChartType: { LINE: 'LINE' },
      ChartHiddenDimensionStrategy: { SHOW_BOTH: 'SHOW_BOTH' },
    },
    UrlFetchApp: {
      fetch() { throw new Error('External UrlFetch disabled in local preview.'); },
    },
  };
  sandbox.globalThis = sandbox;
  vm.createContext(sandbox);

  // Load all Code-download/*.js files into the GAS VM context
  const files = fs.readdirSync(CODE_DIR).filter(f => f.endsWith('.js')).sort();
  const bundleSource = files
    .map(f => `\n// ===== ${f} =====\n` + fs.readFileSync(path.join(CODE_DIR, f), 'utf8'))
    .join('\n');
  vm.runInContext(bundleSource, sandbox, { filename: 'gas-bundle.js' });

  // Seed default local Coach passphrase so ?view=coach works immediately
  const defaultPassphrase = (process.env.COACH_PASSPHRASE && process.env.COACH_PASSPHRASE.length >= 12)
    ? process.env.COACH_PASSPHRASE
    : 'mona-coach-2026';
  const coachSalt = 'local-coach-salt';
  const coachHash = sandbox.coachDigest_(coachSalt, defaultPassphrase);
  propsStore.set('COACH_SALT_V64', coachSalt);
  propsStore.set('COACH_HASH_V64', coachHash);

  // Override navigation link helpers so the burger menu & history link navigate
  // cleanly within this local server instead of pointing to external GAS deployments.
  sandbox.GET_APP_MENU_V8 = function () {
    return [
      { label: 'Training erfassen', url: '@WEBAPP' },
      { label: 'Trainingshistorie (Web-App)', url: '@WEBAPP?view=history' },
      { label: 'Visualisierung (Web-App)', url: '@WEBAPP?view=history&tab=charts' },
      { label: 'Coach-Verwaltung (Web-App)', url: '@WEBAPP?view=coach' },
    ];
  };
  sandbox.getHistoryAppUrlV53 = function () {
    return '/?view=history';
  };

  function serializeResult(value) {
    if (value === undefined) return null;
    if (value instanceof Date) return value.toISOString();
    return JSON.parse(JSON.stringify(value));
  }

  function invoke(fnName, args) {
    const name = String(fnName || '').trim();
    if (!/^[A-Za-z_][A-Za-z0-9_]*$/.test(name) || name.endsWith('_')) {
      throw new Error('Funktion nicht verfügbar: ' + name);
    }
    const fn = sandbox[name];
    if (typeof fn !== 'function') {
      throw new Error('Unbekannte Server-Funktion: ' + name);
    }
    const result = fn.apply(sandbox, Array.isArray(args) ? args : []);
    return serializeResult(result);
  }

  return {
    sandbox,
    invoke,
    defaultPassphrase,
  };
}

module.exports = { createGasRuntime };
