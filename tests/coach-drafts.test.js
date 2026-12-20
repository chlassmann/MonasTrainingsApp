const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const html = fs.readFileSync(path.join(__dirname, '..', 'Code-download', 'COACH.html'), 'utf8');
const draftSource = html.slice(html.indexOf('const LS_COACH_DRAFT_V9'), html.indexOf('/* V8.4:')) + '\nlet editingRevisionV722=null,editingContextV9=null;';
const goalSource = html.slice(html.indexOf('function readCoachGoalDraftV9_'), html.indexOf('function coachShowVideosV76'));
const saveSource = html.slice(html.indexOf('function saveExercise(){'), html.indexOf('function copyWeek(){'));
const loadSource = html.slice(html.indexOf('function load(){'), html.indexOf('function loadPlan(){'));

function element() {
  return {
    value: '', textContent: '', options: [],
    classList: {
      values: new Set(),
      contains(value) { return this.values.has(value); },
      add(value) { this.values.add(value); },
      remove(value) { this.values.delete(value); },
      toggle(value, force) {
        if (force === undefined) {
          if (this.values.has(value)) this.values.delete(value); else this.values.add(value);
        } else if (force) this.values.add(value); else this.values.delete(value);
      }
    },
    addEventListener() {},
    replaceChildren() { this.options = []; },
    appendChild(option) { this.options.push(option); },
    scrollIntoView() {}
  };
}

function makeContext() {
  const elements = new Map();
  const data = new Map();
  const calls = { loadPlan: 0, draw: 0, videos: 0 };
  const context = {
    console, JSON, Object, Array, Number, String, Math, Promise,
    window: { addEventListener() {} },
    document: { visibilityState: 'visible', addEventListener() {} },
    localStorage: {
      getItem(key) { return data.has(key) ? data.get(key) : null; },
      setItem(key, value) { data.set(key, String(value)); },
      removeItem(key) { data.delete(key); }
    },
    data, calls, elements,
    $: id => {
      if (!elements.has(id)) elements.set(id, element());
      return elements.get(id);
    },
    plan: 'MAIN', editing: null, rows: [], nutritionGoalsV68: [], token: 'token',
    coachLoadedV67: false, coachLoadingV67: false,
    V: id => context.$(id).value,
    notice() {},
    loadPlan() { calls.loadPlan++; },
    fillUnitForWeek() {},
    draw() { calls.draw++; },
    coachShowVideosV76() { calls.videos++; },
    api() {},
    loadGoalsV68() {}
  };
  vm.createContext(context);
  return context;
}

test('coach draft restores its original context and supports new exercises', () => {
  const context = makeContext();
  vm.runInContext(draftSource, context);
  for (const [id, values] of Object.entries({ plan: ['MAIN', 'PLAN2'], week: ['1', '3'], unit: ['A', 'B'] })) {
    context.$(id).options = values.map(value => ({ value }));
  }
  context.$('plan').value = 'MAIN';
  context.$('week').value = '1';
  context.$('unit').value = 'A';
  context.$('editor').classList.add('hidden');
  context.data.set('coach.draft.v9', JSON.stringify({
    editing: null, revision: null, plan: 'PLAN2', week: 3, unit: 'B',
    fields: { exName: 'Neue Übung', exSets: '3' }
  }));
  vm.runInContext('restoreCoachDraftV9_()', context);
  assert.equal(context.plan, 'PLAN2');
  assert.equal(context.calls.loadPlan, 1);
  vm.runInContext('restoreCoachDraftV9_()', context);
  assert.equal(context.$('week').value, '3');
  assert.equal(context.$('unit').value, 'B');
  assert.equal(context.$('exName').value, 'Neue Übung');
  assert.equal(context.$('editorTitle').textContent, 'Neue Übung');
  assert.equal(context.editing, null);
  context.$('week').value = '1';
  context.$('unit').value = 'A';
  vm.runInContext('captureCoachDraftV9_()', context);
  const saved = JSON.parse(context.data.get('coach.draft.v9'));
  assert.equal(saved.plan, 'PLAN2');
  assert.equal(saved.week, 3);
  assert.equal(saved.unit, 'B');
});

test('goal draft is restored and cleared only for the matching payload', () => {
  const context = makeContext();
  vm.runInContext(goalSource, context);
  context.$('goalWeek').value = '3';
  context.nutritionGoalsV68 = [{ week: 3, calories: 2000, protein: 100, carbs: 200, fat: 70 }];
  context.data.set('coach.goals.draft.v9', JSON.stringify({ week: 3, calories: '2200', protein: '120', carbs: '220', fat: '80' }));
  vm.runInContext('showGoalsV68()', context);
  assert.equal(context.$('goalCalories').value, '2200');
  assert.equal(context.$('goalProtein').value, '120');
  assert.match(context.$('goalStatus').textContent, /Lokaler Entwurf/);
  vm.runInContext('clearCoachGoalDraftV9_({week:3,calories:"2000",protein:"100",carbs:"200",fat:"70"})', context);
  assert.equal(context.data.has('coach.goals.draft.v9'), true);
  vm.runInContext('clearCoachGoalDraftV9_({week:3,calories:"2200",protein:"120",carbs:"220",fat:"80"})', context);
  assert.equal(context.data.has('coach.goals.draft.v9'), false);
});

function prepareEditor(context) {
  vm.runInContext('editing="p1";editingRevisionV722="r1";editingContextV9={plan:"MAIN",week:1,unit:"A"}', context);
  for (const [id, value] of Object.entries({
    exName: 'Alt', exMuscle: '', exSets: '3', exReps: '8', exWeight: '', exRir: '',
    exPosition: '1', exTechnique: '', exNote: '', exActive: 'true', week: '1', unit: 'A'
  })) context.$(id).value = value;
  context.$('editor').classList.remove('hidden');
  context.notices = [];
  context.notice = message => context.notices.push(message);
  context.cancelEdit = () => { context.cancelled = true; };
  context.load = () => { context.loaded = true; };
  context.api = (name, args, callback) => { context.callback = callback; context.sentArgs = args; };
}

test('coach success preserves newer editor input and its draft', () => {
  const context = makeContext();
  vm.runInContext(draftSource + saveSource, context);
  prepareEditor(context);
  vm.runInContext('saveExercise()', context);
  context.$('exName').value = 'Neuere Eingabe';
  vm.runInContext('captureCoachDraftV9_()', context);
  vm.runInContext('callback()', context);
  assert.notEqual(context.cancelled, true);
  assert.notEqual(context.loaded, true);
  assert.equal(context.$('editor').classList.contains('hidden'), false);
  assert.equal(JSON.parse(context.data.get('coach.draft.v9')).fields.exName, 'Neuere Eingabe');
  assert.ok(context.notices.some(message => message.includes('Neuere Eingaben bleiben')));
});

test('coach success closes an unchanged editor snapshot', () => {
  const context = makeContext();
  vm.runInContext(draftSource + saveSource, context);
  prepareEditor(context);
  vm.runInContext('saveExercise()', context);
  vm.runInContext('callback()', context);
  assert.equal(context.cancelled, true);
  assert.equal(context.loaded, true);
  assert.equal(context.data.has('coach.draft.v9'), false);
});

test('coach load uses the selected plan', () => {
  const context = makeContext();
  context.Option = function(text, value) { return { text, value }; };
  context.api = (name, args, callback) => callback([{ planId: 'MAIN', label: 'Hauptplan' }, { planId: 'PLAN2', label: 'Plan 2' }]);
  context.loadPlan = () => { context.loadedPlan = context.plan; };
  context.$('plan').value = 'PLAN2';
  vm.runInContext(loadSource, context);
  vm.runInContext('load()', context);
  assert.equal(context.plan, 'PLAN2');
  assert.equal(context.$('plan').value, 'PLAN2');
  assert.equal(context.loadedPlan, 'PLAN2');
});
