const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const root = path.join(__dirname, '..');
const trainingHtml = fs.readFileSync(path.join(root, 'Code-download', 'TRAINING.html'), 'utf8');
const queueSource = trainingHtml
  .slice(trainingHtml.indexOf('const LS_UI_V8'), trainingHtml.indexOf("window.addEventListener('pagehide'"))
  .replace('WRITE_TIMEOUT_MS_V9=20000', 'WRITE_TIMEOUT_MS_V9=10')
  .replace('WRITE_RECONCILE_TIMEOUT_MS_V9=5000', 'WRITE_RECONCILE_TIMEOUT_MS_V9=5')
  .replace('WRITE_RETRY_BASE_MS_V9=1000', 'WRITE_RETRY_BASE_MS_V9=60000');
const trainingJs = fs.readFileSync(path.join(root, 'Code-download', 'Training.js'), 'utf8');
const finishSource = trainingJs.slice(trainingJs.indexOf('function finishSessionV51'), trainingJs.indexOf('function reopenSessionV51'));

function makeStorage() {
  const data = new Map();
  return {
    data,
    getItem(key) { return data.has(key) ? data.get(key) : null; },
    setItem(key, value) { data.set(key, String(value)); },
    removeItem(key) { data.delete(key); }
  };
}

function saveEntry(id = 'w1', sessionId = 's1', requestId = 'request-1') {
  return {
    id,
    fn: 'saveExerciseV51',
    args: [{ sessionId, planId: 'p1', sets: [{ weight: '10', reps: '8' }], rir: '2', note: '', requestId }],
    label: 'Übung speichern'
  };
}

function finishEntry(id = 'f1', sessionId = 's1') {
  return {
    id,
    fn: 'finishSessionV51',
    args: [{ sessionId, effort: '4', energy: '3', satisfaction: '5', note: '' }],
    label: 'Training abschließen'
  };
}

function makeQueueContext(rpc, storage = makeStorage()) {
  const elements = new Map();
  const success = [];
  const calls = [];
  const context = {
    console,
    localStorage: storage,
    setTimeout,
    clearTimeout,
    Promise,
    Date,
    Math,
    JSON,
    Object,
    Array,
    Set,
    Map,
    Number,
    String,
    Error,
    $: id => {
      if (!elements.has(id)) elements.set(id, { classList: { toggle() {} }, textContent: '', disabled: false });
      return elements.get(id);
    },
    info() {},
    busy() {},
    reportAppErrorV9_() {},
    handleWriteSuccessV9_(entry, res) { success.push({ entry, res }); },
    rpcV722(name, args) { calls.push({ name, args }); return rpc(name, args); }
  };
  vm.createContext(context);
  vm.runInContext(queueSource, context);
  return { context, success, calls, storage };
}

async function processEntries(harness, entries) {
  harness.context.entries = entries;
  await vm.runInContext('(async()=>{for(const entry of entries)enqueueWriteV9_(entry);await processWriteQueueV9_()})()', harness.context);
}

function evaluate(harness, source) {
  return vm.runInContext(source, harness.context);
}

test('persisted queue entries dispatch their operation after reload', async () => {
  const storage = makeStorage();
  const first = makeQueueContext(() => Promise.resolve({ state: { units: [] } }), storage);
  first.context.entry = saveEntry();
  evaluate(first, 'enqueueWriteV9_(entry)');
  const second = makeQueueContext(() => Promise.resolve({ state: { units: [] } }), storage);
  await evaluate(second, 'processWriteQueueV9_()');
  assert.equal(second.success.length, 1);
  assert.equal(second.success[0].entry.fn, 'saveExerciseV51');
  assert.equal(evaluate(second, 'loadWritesV9_().length'), 0);
});

test('identical finish entries are deduplicated', async () => {
  const harness = makeQueueContext(() => Promise.resolve({ status: 'ABGESCHLOSSEN' }));
  await processEntries(harness, [finishEntry('f1'), finishEntry('f2')]);
  assert.equal(harness.calls.filter(call => call.name === 'finishSessionV51').length, 1);
  assert.equal(harness.success.length, 1);
});

test('failed saves do not block independent writes or allow a dependent finish', async () => {
  const harness = makeQueueContext((name, args) => {
    if (name === 'saveExerciseV51' && args[0].sessionId === 's1') return Promise.reject(new Error('Ungültige Eingabe'));
    if (name === 'getSessionSummaryV51') return Promise.resolve({ status: 'IN_BEARBEITUNG' });
    return Promise.resolve({ state: { units: [] } });
  });
  await processEntries(harness, [saveEntry(), finishEntry(), saveEntry('w2', 's2', 'request-2')]);
  assert.equal(harness.calls.some(call => call.name === 'finishSessionV51'), false);
  assert.equal(harness.success.length, 1);
  assert.equal(harness.success[0].entry.args[0].sessionId, 's2');
  assert.equal(evaluate(harness, 'loadWriteFailuresV9_().length'), 2);
  assert.equal(evaluate(harness, 'loadWritesV9_().length'), 0);
});

test('ambiguous finish failure executes the repair RPC before dequeue', async () => {
  const summary = { status: 'ABGESCHLOSSEN', unit: 'A', actualSets: 2, volume: 100, durationMin: 30 };
  let attempts = 0;
  const harness = makeQueueContext(name => {
    assert.equal(name, 'finishSessionV51');
    attempts++;
    return attempts === 1 ? Promise.reject(new Error('feedback write failed')) : Promise.resolve(summary);
  });
  await processEntries(harness, [finishEntry()]);
  assert.equal(attempts, 2);
  assert.equal(harness.calls.some(call => call.name === 'getSessionSummaryV51'), false);
  assert.equal(harness.success.length, 1);
  assert.equal(harness.success[0].res.status, 'ABGESCHLOSSEN');
  assert.equal(evaluate(harness, 'loadWritesV9_().length'), 0);
});

test('failed finish repair does not confirm or dequeue the write', async () => {
  const harness = makeQueueContext(() => Promise.reject(new Error('feedback write failed')));
  await processEntries(harness, [finishEntry()]);
  assert.equal(harness.success.length, 0);
  assert.equal(evaluate(harness, 'loadWritesV9_().length'), 1);
  assert.equal(evaluate(harness, 'loadWritesV9_()[0].attempts'), 1);
  assert.equal(harness.calls.filter(call => call.name === 'finishSessionV51').length, 2);
  evaluate(harness, 'if(writeQueueTimerV9)clearTimeout(writeQueueTimerV9)');
});

test('different finish payloads are preserved and report a conflict', async () => {
  let closed = null;
  const harness = makeQueueContext((name, args) => {
    assert.equal(name, 'finishSessionV51');
    const payload = args[0];
    const fingerprint = JSON.stringify([payload.effort, payload.energy, payload.satisfaction, payload.note]);
    if (closed && closed !== fingerprint) return Promise.reject(new Error('FINISH_CONFLICT: anderes Feedback'));
    closed = fingerprint;
    return Promise.resolve({ status: 'ABGESCHLOSSEN' });
  });
  const first = finishEntry('f1');
  const second = finishEntry('f2');
  second.args[0].effort = '5';
  second.args[0].note = 'neu';
  await processEntries(harness, [first, second]);
  assert.equal(harness.success.length, 1);
  assert.equal(harness.calls.filter(call => call.name === 'finishSessionV51').length, 2);
  assert.equal(evaluate(harness, 'loadWriteFailuresV9_().length'), 1);
  assert.equal(evaluate(harness, 'loadWriteFailuresV9_()[0].args[0].note'), 'neu');
});

test('a timeout releases the processing flag and preserves the retry entry', async () => {
  const harness = makeQueueContext(() => new Promise(() => {}));
  await processEntries(harness, [saveEntry()]);
  assert.equal(evaluate(harness, 'writeQueueProcessingV9'), false);
  assert.equal(evaluate(harness, 'loadWritesV9_()[0].attempts'), 1);
  assert.equal(evaluate(harness, 'loadWritesV9_().length'), 1);
  evaluate(harness, 'if(writeQueueTimerV9)clearTimeout(writeQueueTimerV9)');
});

test('finish is reordered behind a later save for the same session', async () => {
  const harness = makeQueueContext(name => Promise.resolve(name === 'finishSessionV51' ? { status: 'ABGESCHLOSSEN' } : { state: { units: [] } }));
  await processEntries(harness, [finishEntry(), saveEntry()]);
  assert.deepEqual(harness.calls.map(call => call.name), ['saveExerciseV51', 'finishSessionV51']);
});

test('closed finish retries require matching payload and restore markers', () => {
  const summary = { status: 'ABGESCHLOSSEN', unit: 'A', actualSets: 3, volume: 120, durationMin: 40 };
  const calls = [];
  const session = {
    Session_ID: 's1', Status: 'ABGESCHLOSSEN', Ende: new Date('2026-01-01T10:00:00Z'),
    Aktualisiert: new Date('2026-01-01T10:00:00Z'), Woche: 2, Einheit: 'A',
    Anstrengung: 4, Energie: 3, Zufriedenheit: 5, Feedback: 'ok'
  };
  const context = {
    console,
    Date,
    Math,
    Number,
    withLock_: fn => fn(),
    installedSpreadsheet_: () => ({}),
    getSession_: () => session,
    sessionSummary_: () => summary,
    v5Number_: value => value == null || value === '' ? null : Number(value),
    safeText_: value => String(value == null ? '' : value),
    upsert_: (...args) => calls.push(['upsert', ...args]),
    markReportsDirty_: () => calls.push(['dirty']),
    Error,
    String
  };
  vm.createContext(context);
  vm.runInContext(finishSource, context);
  const result = vm.runInContext('finishSessionV51({sessionId:"s1",effort:"4",energy:"3",satisfaction:"5",note:"ok"})', context);
  assert.equal(result, summary);
  const feedback = calls.find(call => call[0] === 'upsert')[5];
  assert.equal(feedback.Bewertung, 'ok');
  assert.equal(feedback.Session_RIR, 4);
  assert.equal(calls.filter(call => call[0] === 'dirty').length, 1);
  const callCount = calls.length;
  assert.throws(() => vm.runInContext('finishSessionV51({sessionId:"s1",effort:"1",energy:"1",satisfaction:"1",note:"neu"})', context), /FINISH_CONFLICT/);
  assert.equal(calls.length, callCount);
  context.getSession_ = () => ({ Session_ID: 's2', Status: 'GEPLANT' });
  assert.throws(() => vm.runInContext('finishSessionV51({sessionId:"s2",effort:"4",energy:"3",satisfaction:"5",note:"ok"})', context), /bereits abgeschlossen/);
});
