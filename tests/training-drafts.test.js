const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const html = fs.readFileSync(path.join(__dirname, '..', 'Code-download', 'TRAINING.html'), 'utf8');
const draftSource = html.slice(html.indexOf('function newRequestIdV9_'), html.indexOf('function chooseUnit'));
const successSource = html.slice(html.indexOf('function handleWriteSuccessV9_'), html.indexOf('function saveExercise(){'));

function fingerprint(sets, rir, note) {
  return JSON.stringify([sets, rir, note]);
}

function makeContext() {
  const elements = new Map();
  const context = {
    console, JSON, Object, Array, Number, String, Math, Promise, Date, Error,
    current: { planId: 'p1', previousRound: null },
    sessionId: 's1',
    drafts: {},
    busy() {},
    persistUiV8_() {},
    info() {},
    strengthUpV8_() { return false; },
    showPraiseV8_() {},
    initialize() {},
    setSessionModeV8_() {},
    format: String,
    checkSyncConflictsV81_() {},
    $: id => {
      if (!elements.has(id)) {
        const values = new Set();
        elements.set(id, {
          value: '', textContent: '',
          classList: {
            contains: value => values.has(value),
            add: value => values.add(value),
            remove: value => values.delete(value),
            toggle: (value, force) => { if (force) values.add(value); else values.delete(value); }
          }
        });
      }
      return elements.get(id);
    }
  };
  vm.createContext(context);
  vm.runInContext(draftSource + successSource, context);
  return context;
}

function setValues(context, sets, rir, note) {
  context.$('sets').querySelectorAll = () => sets.map(set => ({
    querySelector: selector => ({ value: selector === '.kg' ? set.weight : set.reps })
  }));
  context.$('rir').value = rir;
  context.$('note').value = note;
}

function oldEntry() {
  return {
    fn: 'saveExerciseV51',
    args: [{
      sessionId: 's1', planId: 'p1', sets: [{ weight: '10', reps: '8' }],
      rir: '2', note: 'alt', requestId: 'old-request'
    }]
  };
}

test('new draft values receive a new request ID and survive a late success', () => {
  const context = makeContext();
  const oldSets = [{ weight: '10', reps: '8' }];
  context.drafts.p1 = { sets: oldSets, rir: '2', note: 'alt', requestId: 'old-request', requestFingerprint: fingerprint(oldSets, '2', 'alt') };
  const newSets = [{ weight: '20', reps: '10' }];
  setValues(context, newSets, '3', 'neu');
  vm.runInContext('captureDraft()', context);
  assert.notEqual(context.drafts.p1.requestId, 'old-request');
  assert.equal(context.drafts.p1.requestFingerprint, fingerprint(newSets, '3', 'neu'));
  context.entry = oldEntry();
  context.res = null;
  vm.runInContext('handleWriteSuccessV9_(entry,res)', context);
  assert.equal(JSON.stringify(context.drafts.p1.sets), JSON.stringify(newSets));
  assert.equal(context.drafts.p1.note, 'neu');
});

test('success compares current draft values even with stale metadata', () => {
  const context = makeContext();
  const oldSets = [{ weight: '10', reps: '8' }];
  context.drafts.p1 = {
    sets: [{ weight: '20', reps: '10' }], rir: '3', note: 'neu',
    requestId: 'old-request', requestFingerprint: fingerprint(oldSets, '2', 'alt')
  };
  context.$('editor').classList.add('hidden');
  context.entry = oldEntry();
  context.res = null;
  vm.runInContext('handleWriteSuccessV9_(entry,res)', context);
  assert.equal(context.drafts.p1.note, 'neu');
});

test('matching unchanged draft is cleared after success', () => {
  const context = makeContext();
  const sets = [{ weight: '10', reps: '8' }];
  context.drafts.p1 = { sets, rir: '2', note: 'alt', requestId: 'old-request', requestFingerprint: fingerprint(sets, '2', 'alt') };
  setValues(context, sets, '2', 'alt');
  vm.runInContext('captureDraft()', context);
  assert.equal(context.drafts.p1.requestId, 'old-request');
  context.entry = oldEntry();
  context.res = null;
  vm.runInContext('handleWriteSuccessV9_(entry,res)', context);
  assert.equal(context.drafts.p1, undefined);
});

test('late success captures active editor values before comparing', () => {
  const context = makeContext();
  const oldSets = [{ weight: '10', reps: '8' }];
  context.drafts.p1 = { sets: oldSets, rir: '2', note: 'alt', requestId: 'old-request', requestFingerprint: fingerprint(oldSets, '2', 'alt') };
  setValues(context, [{ weight: '20', reps: '10' }], '3', 'neu');
  context.entry = oldEntry();
  context.res = null;
  vm.runInContext('handleWriteSuccessV9_(entry,res)', context);
  assert.equal(context.drafts.p1.note, 'neu');
  assert.notEqual(context.drafts.p1.requestId, 'old-request');
});
