// Sim-Harness: führt den echten Script-Code lokal gegen die XLSX-Daten aus.
const fs = require('fs');
const vm = require('vm');
const crypto = require('crypto');

const BASE = "C:/Mistral/Mona's Trainingsplan/";
const data = JSON.parse(fs.readFileSync(BASE + 'sim_data.json', 'utf8'));

function trimRows(rows) {
  // trailing leere Zeilen entfernen (wie getLastRow)
  let last = 0;
  rows.forEach((r, i) => { if (r.some(v => v !== '' && v != null)) last = i + 1; });
  return rows.slice(0, last);
}
function trimCols(rows) {
  let last = 0;
  rows.forEach(r => { r.forEach((v, j) => { if (v !== '' && v != null) last = Math.max(last, j + 1); }); });
  return last;
}

function makeRange(sheet, r, c, nr, nc) {
  return {
    getValues() {
      const out = [];
      for (let i = 0; i < nr; i++) {
        const row = (sheet.rows[r - 1 + i] || []);
        const rr = [];
        for (let j = 0; j < nc; j++) rr.push(row[c - 1 + j] === undefined ? '' : row[c - 1 + j]);
        out.push(rr);
      }
      return out;
    },
    getDisplayValues() { return this.getValues(); },
    setValues() {}, setValue() {}, setBackground() {}, setFontColor() {}, setFontWeight() {},
    setHorizontalAlignment() {}, setNumberFormat() {}, createFilter() {},
  };
}

function makeSheet(name, def) {
  const sheet = {
    rows: def.rows,
    _name: name,
    _hidden: !!def.hidden,
    getName() { return name; },
    getLastRow() { return trimRows(this.rows).length; },
    getLastColumn() { return Math.max(1, trimCols(trimRows(this.rows))); },
    getMaxRows() { return Math.max(this.getLastRow(), 1000); },
    getRange(r, c, nr, nc) { return makeRange(this, r, c, nr || 1, nc || 1); },
    isSheetHidden() { return this._hidden; },
    hideSheet() { this._hidden = true; },
    showSheet() { this._hidden = false; },
    getFilter() { return null; },
    getCharts() { return []; },
  };
  return sheet;
}

function makeWorkbook(key) {
  const sheets = {};
  for (const [name, def] of Object.entries(data[key])) sheets[name] = makeSheet(name, def);
  return {
    getId() { return key === 'stagebuch' ? 'STAGEBUCH' : 'TRAINER'; },
    getSheetByName(n) { return sheets[n] || null; },
    getSheets() { return Object.values(sheets); },
    insertSheet(n) { sheets[n] = makeSheet(n, { rows: [[]], hidden: false }); return sheets[n]; },
    _sheets: sheets,
  };
}

const props = {}; // leer: Defaults aus Config.js müssen greifen

const sandbox = {
  console,
  JSON, Math, Date, Number, String, Array, Object, Set, Map, Promise, RegExp, Error, isFinite, isNaN, parseInt, parseFloat,
  SpreadsheetApp: { openById(id) { if (id === '1UW31EbTc2COSbyxEEnb7hzs1R1pelbFWRc4a-8X1m-8') return makeWorkbook('stagebuch'); if (id === '1oiePyNhiiDC_EvDYanE1H1Pd80cUV2mKKxIzgsAwyiM') return makeWorkbook('trainer'); throw new Error('openById unknown: ' + id); }, getUi() { throw new Error('no ui in webapp'); } },
  PropertiesService: { getScriptProperties() { return { getProperty: k => (k in props ? props[k] : null), setProperty: (k, v) => { props[k] = String(v); }, deleteProperty: k => { delete props[k]; } }; } },
  LockService: { getScriptLock() { return { tryLock: () => true, releaseLock() {} }; }, getUserLock() { return { tryLock: () => true, releaseLock() {} }; } },
  CacheService: { getScriptCache() { if (!sandbox.__simCache) sandbox.__simCache = new Map(); const m = sandbox.__simCache; return { get: k => (m.has(k) ? m.get(k) : null), put: (k, v) => m.set(k, v), remove: k => m.delete(k) }; } },
  Utilities: {
    getUuid: () => crypto.randomUUID(),
    formatDate: (d, tz, fmt) => d.toISOString(),
    base64EncodeWebSafe: (s) => Buffer.from(s).toString('base64url'),
    computeDigest: (alg, s) => crypto.createHash('sha256').update(s).digest(),
    DigestAlgorithm: { SHA_256: 'sha256' },
  },
  Logger: { log: (...a) => console.log('[Logger]', ...a) },
  ScriptApp: { getService() { return { getUrl: () => 'https://script.google.com/macros/s/SIM/exec' }; } },
  HtmlService: { createHtmlOutputFromFile: () => ({}) },
  UrlFetchApp: { fetch() { throw new Error('no network in sim'); } },
  DriveApp: {},
  Charts: { ChartType: {} },
};
sandbox.globalThis = sandbox;
vm.createContext(sandbox);

const dir = BASE + 'Code-download/';
const files = fs.readdirSync(dir).filter(f => f.endsWith('.js')).sort();
let src = files.map(f => `\n// ===== ${f} =====\n` + fs.readFileSync(dir + f, 'utf8')).join('\n');

src += `
;function __try(name, fn){ try { const r = fn(); console.log('OK  ' + name + ' ->', JSON.stringify(r).slice(0, 400)); return r; } catch (e) { console.log('ERR ' + name + ' -> ' + e.message + '\\n' + (e.stack||'').split('\\n').slice(1,4).join('\\n')); } }
console.log('--- GET_PLANS_V728 ---');
const plans = __try('GET_PLANS_V728', () => GET_PLANS_V728());
console.log('--- GET_TRAINER_PLAN_TABS_V721 ---');
const tabs = __try('GET_TRAINER_PLAN_TABS_V721', () => GET_TRAINER_PLAN_TABS_V721());
console.log('--- getTrainingStateV52(null, MAIN) ---');
const st = __try('getTrainingStateV52 MAIN', () => getTrainingStateV52(null, 'MAIN'));
if (st) { console.log('   state.week=', st.week, 'maxWeek=', st.maxWeek, 'units=', (st.units||[]).map(u=>u.code+':'+u.exercises.length+'ex/'+u.status).join(', '), 'unlockedWeek=', st.unlockedWeek, 'completedWeeks=', JSON.stringify(st.completedWeeks)); }
console.log('trainerFileId_ (props leer):', trainerFileId_());
console.log('installedSpreadsheet_ id:', installedSpreadsheet_().getId());
console.log('props nach auto-install:', JSON.stringify(props));
console.log('--- getTrainingStateV52(null, REGEN) ---');
const st2 = __try('getTrainingStateV52 REGEN', () => getTrainingStateV52(null, 'PLAN-20665887-4a91-4de5-b9f7-ec6c657e4c2f'));
if (st2) { console.log('   state.week=', st2.week, 'maxWeek=', st2.maxWeek, 'units=', (st2.units||[]).map(u=>u.code+':'+u.exercises.length+'ex/'+u.status).join(', '), 'unlockedWeek=', st2.unlockedWeek); }
console.log('--- progressionAccess MAIN ---');
const acc = __try('progressionAccess_ MAIN', () => progressionAccess_(installedSpreadsheet_(), null, 'MAIN'));
if (acc) console.log('   ', JSON.stringify(acc));
`;

vm.runInContext(src, sandbox, { filename: 'bundle.js' });
