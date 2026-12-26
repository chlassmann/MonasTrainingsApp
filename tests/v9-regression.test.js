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
const retrySource = trainingHtml
  .slice(trainingHtml.indexOf('function retryFailedWritesV9_'), trainingHtml.indexOf('function handleWriteSuccessV9_'));
const reviewSource = trainingHtml
  .slice(trainingHtml.indexOf('let reviewInputRevisionV9'), trainingHtml.indexOf('function finishSession(){'));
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
  const messages = [];
  const confirmations = [];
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
    info(message, isError = false) { messages.push({ message, isError }); },
    busy() {},
    confirm(message) { confirmations.push(message); return true; },
    reportAppErrorV9_() {},
    handleWriteSuccessV9_(entry, res) { success.push({ entry, res }); },
    rpcV722(name, args) { calls.push({ name, args }); return rpc(name, args); }
  };
  vm.createContext(context);
  vm.runInContext(queueSource + '\n' + retrySource, context);
  return { context, success, calls, messages, confirmations, storage };
}

async function processEntries(harness, entries) {
  harness.context.entries = entries;
  await vm.runInContext('(async()=>{for(const entry of entries)enqueueWriteV9_(entry);await processWriteQueueV9_()})()', harness.context);
}

function evaluate(harness, source) {
  return vm.runInContext(source, harness.context);
}

function seedQueue(harness, active, failed) {
  harness.context.seedActive = active;
  harness.context.seedFailed = failed;
  evaluate(harness, 'saveWritesV9_(seedActive);saveWriteFailuresV9_(seedFailed)');
}

function makeElement(id, context) {
  const classes = new Set(id === 'final' ? ['hidden'] : []);
  return {
    id,
    value: '',
    textContent: '',
    className: '',
    children: [],
    classList: {
      contains(value) { return classes.has(value); },
      add(value) { classes.add(value); },
      remove(value) { classes.delete(value); },
      toggle(value, force) {
        if (force === undefined) {
          if (classes.has(value)) classes.delete(value); else classes.add(value);
        } else if (force) classes.add(value); else classes.delete(value);
      }
    },
    replaceChildren() { this.children = []; this.textContent = ''; },
    appendChild(child) { this.children.push(child); },
    querySelectorAll() { return context.reviewRows || []; }
  };
}

function makeReviewContext(rpc) {
  const harness = makeQueueContext(rpc);
  const { context } = harness;
  const elements = new Map();
  const listeners = {};
  const errors = [];
  context.reviewRows = [{ querySelector: selector => ({ value: selector === '.kg' ? '10' : '8' }) }];
  context.$ = id => {
    if (!elements.has(id)) elements.set(id, makeElement(id, context));
    return elements.get(id);
  };
  context.document = {
    addEventListener(type, handler) { listeners[type] = handler; },
    createElement(tag) { return makeElement(tag, context); }
  };
  context.window = { scrollTo() {} };
  context.sessionId = 's1';
  context.current = { planId: 'p1' };
  context.drafts = {};
  context.captureDraft = () => {};
  context.format = String;
  context.failure = error => errors.push(error);
  context.$('exercise').value = 'p1';
  context.$('unit').value = 'A';
  vm.runInContext(reviewSource, context);
  return Object.assign(harness, { elements, listeners, errors });
}

function deferred() {
  let resolve;
  let reject;
  const promise = new Promise((res, rej) => { resolve = res; reject = rej; });
  return { promise, resolve, reject };
}

function reviewSummary() {
  return {
    unit: 'A', doneExercises: 1, actualSets: 1, plannedSets: 3, volume: 80,
    exercises: [{ name: 'Kniebeuge', actual: 1, planned: 3, completed: false }]
  };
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

test('failed save preserves its dependent finish and original error while independent writes continue', async () => {
  const harness = makeQueueContext((name, args) => {
    if (name === 'saveExerciseV51' && args[0].sessionId === 's1') return Promise.reject(new Error('Ungültige Eingabe'));
    return Promise.resolve({ state: { units: [] } });
  });
  await processEntries(harness, [saveEntry(), finishEntry(), saveEntry('w2', 's2', 'request-2')]);
  assert.equal(harness.calls.some(call => call.name === 'finishSessionV51'), false);
  assert.equal(harness.success.length, 1);
  assert.equal(harness.success[0].entry.args[0].sessionId, 's2');
  assert.equal(evaluate(harness, 'loadWriteFailuresV9_().length'), 1);
  assert.equal(evaluate(harness, 'loadWriteFailuresV9_()[0].fn'), 'saveExerciseV51');
  assert.equal(evaluate(harness, 'loadWritesV9_().length'), 1);
  assert.equal(evaluate(harness, 'loadWritesV9_()[0].fn'), 'finishSessionV51');
  assert.ok(harness.messages.some(item => item.message.includes('Ungültige Eingabe')));
});

test('successful retry executes the preserved finish automatically', async () => {
  let failSave = true;
  const harness = makeQueueContext(name => {
    if (name === 'saveExerciseV51' && failSave) return Promise.reject(new Error('Ungültige Eingabe'));
    if (name === 'finishSessionV51') return Promise.resolve({ status: 'ABGESCHLOSSEN' });
    return Promise.resolve({ state: { units: [] } });
  });
  await processEntries(harness, [saveEntry(), finishEntry()]);
  assert.equal(evaluate(harness, 'loadWritesV9_()[0].fn'), 'finishSessionV51');
  failSave = false;
  await evaluate(harness, 'retryFailedWritesV9_()');
  assert.deepEqual(harness.calls.map(call => call.name), ['saveExerciseV51', 'saveExerciseV51', 'finishSessionV51']);
  assert.deepEqual(harness.success.map(item => item.entry.fn), ['saveExerciseV51', 'finishSessionV51']);
  assert.equal(evaluate(harness, 'loadWritesV9_().length'), 0);
  assert.equal(evaluate(harness, 'loadWriteFailuresV9_().length'), 0);
});

test('successful new save clears only superseded failures for the same session and plan row', async () => {
  const harness = makeQueueContext(() => Promise.resolve({ state: { units: [] } }));
  const matching = saveEntry('old-1', 's1', 'old-request-1');
  matching.order = 1;
  const otherExercise = saveEntry('old-2', 's1', 'old-request-2');
  otherExercise.args[0].planId = 'p2';
  otherExercise.order = 2;
  const otherSession = saveEntry('old-3', 's2', 'old-request-3');
  otherSession.order = 3;
  seedQueue(harness, [], [matching, otherExercise, otherSession]);
  await processEntries(harness, [saveEntry('new', 's1', 'new-request')]);
  assert.deepEqual(Array.from(evaluate(harness, 'loadWriteFailuresV9_().map(x=>x.id)')), ['old-2', 'old-3']);
});

test('retry merges older failures before newer active saves in enqueue order', async () => {
  let storedWeight = null;
  const harness = makeQueueContext((name, args) => {
    storedWeight = args[0].sets[0].weight;
    return Promise.resolve({ state: { units: [] } });
  });
  const older = saveEntry('old', 's1', 'old-request');
  older.order = 1;
  older.args[0].sets[0].weight = '10';
  const newer = saveEntry('new', 's1', 'new-request');
  newer.order = 2;
  newer.args[0].sets[0].weight = '20';
  seedQueue(harness, [newer], [older]);
  await evaluate(harness, 'retryFailedWritesV9_()');
  assert.deepEqual(harness.calls.map(call => call.args[0].sets[0].weight), ['10', '20']);
  assert.equal(storedWeight, '20');
  assert.equal(evaluate(harness, 'loadWritesV9_().length'), 0);
});

test('discarding failed saves also discards waiting dependent finishes with an explicit warning', async () => {
  const harness = makeQueueContext((name, args) => Promise.resolve({ state: { units: [] }, sessionId: args[0].sessionId }));
  const failed = saveEntry('old', 's1', 'old-request');
  failed.order = 1;
  const waitingFinish = finishEntry('finish', 's1');
  waitingFinish.order = 2;
  const independent = saveEntry('independent', 's2', 'independent-request');
  independent.order = 3;
  seedQueue(harness, [waitingFinish, independent], [failed]);
  await evaluate(harness, 'discardFailedWritesV9_()');
  assert.equal(harness.confirmations.length, 1);
  assert.match(harness.confirmations[0], /abhängiger Abschlussauftrag/);
  assert.match(harness.confirmations[0], /ohne die verworfenen Satzdaten/);
  assert.equal(harness.calls.some(call => call.name === 'finishSessionV51'), false);
  assert.deepEqual(harness.calls.map(call => call.args[0].sessionId), ['s2']);
  assert.equal(evaluate(harness, 'loadWritesV9_().length'), 0);
  assert.equal(evaluate(harness, 'loadWriteFailuresV9_().length'), 0);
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

test('review blocks pending and failed session saves and shows the original failure', async () => {
  const harness = makeReviewContext(() => Promise.resolve(reviewSummary()));
  const pending = saveEntry('pending', 's1', 'pending-request');
  seedQueue(harness, [pending], []);
  await evaluate(harness, 'reviewSession()');
  assert.equal(harness.calls.length, 0);
  assert.match(harness.messages.at(-1).message, /Abschlussvorschau blockiert/);
  assert.equal(harness.context.$('final').classList.contains('hidden'), true);
  const failed = saveEntry('failed', 's1', 'failed-request');
  failed.lastError = 'Originale Fehlermeldung';
  seedQueue(harness, [], [failed]);
  await evaluate(harness, 'reviewSession()');
  assert.equal(harness.calls.length, 0);
  assert.match(harness.messages.at(-1).message, /Originale Fehlermeldung/);
});

test('review labels the server summary and warns about local unsaved inputs', async () => {
  const harness = makeReviewContext(() => Promise.resolve(reviewSummary()));
  harness.context.drafts.p1 = { note: 'noch nicht gespeichert' };
  await evaluate(harness, 'reviewSession()');
  assert.equal(harness.calls.length, 1);
  const children = harness.context.$('summary').children;
  assert.match(children[0].textContent, /^Serverstand:/);
  assert.ok(children.some(child => /Lokale, noch nicht gespeicherte Eingaben/.test(child.textContent) && /nicht als servergespeichert/.test(child.textContent)));
  assert.equal(harness.context.$('final').classList.contains('hidden'), false);
});

test('review ignores a stale response after field edits even when values are changed back', async () => {
  const response = deferred();
  const harness = makeReviewContext(() => response.promise);
  const request = evaluate(harness, 'reviewSession()');
  harness.context.$('note').value = 'geändert';
  harness.listeners.input();
  harness.context.$('note').value = '';
  harness.listeners.input();
  response.resolve(reviewSummary());
  await request;
  assert.equal(harness.context.$('summary').children.length, 0);
  assert.equal(harness.context.$('final').classList.contains('hidden'), true);
  assert.match(harness.messages.at(-1).message, /Eingaben geändert/);
});

test('review ignores stale responses after session, exercise or plan context changes', async () => {
  const changes = [
    harness => { harness.context.sessionId = 's2'; },
    harness => { harness.context.current = { planId: 'p2' }; harness.context.$('exercise').value = 'p2'; },
    harness => { harness.context.$('plan').value = 'PLAN2'; },
    harness => { harness.context.$('week').value = '2'; }
  ];
  for (const change of changes) {
    const response = deferred();
    const harness = makeReviewContext(() => response.promise);
    const request = evaluate(harness, 'reviewSession()');
    change(harness);
    response.resolve(reviewSummary());
    await request;
    assert.equal(harness.context.$('summary').children.length, 0);
    assert.equal(harness.context.$('final').classList.contains('hidden'), true);
  }
});

test('review ignores a response when a save was enqueued during the request', async () => {
  const response = deferred();
  const harness = makeReviewContext(() => response.promise);
  const request = evaluate(harness, 'reviewSession()');
  harness.context.entry = saveEntry('later', 's1', 'later-request');
  evaluate(harness, 'enqueueWriteV9_(entry)');
  response.resolve(reviewSummary());
  await request;
  assert.equal(harness.context.$('summary').children.length, 0);
  assert.equal(harness.context.$('final').classList.contains('hidden'), true);
  assert.match(harness.messages.at(-1).message, /Abschlussvorschau blockiert/);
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
