'use strict';
// Tasks redesign: which tab a task lands in, and the automatic-task rules (create once, close when
// fixed, never touch manual tasks, escalate the existing renewal task instead of adding one).
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
loadApp().REASSESS_ON = true;   // off in the app for now; kept working for when it returns

const TODAY = '2026-12-16';
const cgs = { cg1: { id: 'cg1', name: 'Pat Care' } };
const cws = [{ id: 'cw1', name: 'Sam Worker' }];
const auth = { hours: '20', effectiveDate: '06/20/2026', reassessDate: '12/20/2026' };

test('one list: overdue, today, coming up, no date, finished; starred first, waiting by its follow-up day', () => {
  const w = loadApp();
  const g = w.taskSections([
    { id: 'a', text: 'late', due: '2026-12-01' },
    { id: 'b', text: 'today', due: TODAY },
    { id: 'c', text: 'later', due: '2026-12-30' },
    { id: 'd', text: 'no date' },
    { id: 'e', text: 'waiting, follow up later', status: 'waiting', due: '2026-12-20' },
    { id: 'f', text: 'waiting, follow up now', status: 'waiting', due: '2026-12-15' },
    { id: 'g', text: 'done', done: true, doneAt: '9/1/2026, 9:00:00 AM' },
    { id: 'h', text: 'done later', done: true, doneAt: '12/1/2026, 9:00:00 AM' },
    { id: 'i', text: 'starred', due: '2026-12-31', priority: 'high' },
    { id: 'j', text: 'odd date', due: 'soon' }, { id: 'k', text: 'old style', due: '12/02/2026' },
  ], TODAY);
  assert.strictEqual(g.map((x) => x.key + ':' + x.items.map((t) => t.id).join('')).join(' '), 'overdue:akf today:b upcoming:iec nodate:dj done:hg');
});

test('auto rules: one task per gap, keyed by client id', () => {
  const w = loadApp();
  const profiles = {
    'Ann Ok': { _dbId: 1, clientStatus: 'active', caregiverId: 'cg1', caseworkerId: 'cw1', authorization: auth },
    'Bo Gaps': { _dbId: 2, clientStatus: 'active', caregiverId: 'gone', authorization: {} },
    'Cy Carrier': { _dbId: 3, clientStatus: 'active', program: 'carrier', caregiverId: 'cg1', worker: 'Coord' },
    'Di Onboard': { _dbId: 4, clientStatus: 'inactive' },
  };
  const plan = w.autoTaskPlan(profiles, cgs, cws, [], TODAY);
  const keys = plan.create.map((t) => t.sourceKey).sort();
  assert.strictEqual(keys.join(','), 'noauth:2,noauth:3,nocg:2,nocw:2');
  const t = plan.create.find((x) => x.sourceKey === 'noauth:3');
  assert.strictEqual(t.text, 'Add the carrier authorization');
  assert.strictEqual(t.recordType, 'client');
  assert.strictEqual(t.due, TODAY);
  // Running again with those tasks present makes nothing new.
  assert.strictEqual(w.autoTaskPlan(profiles, cgs, cws, plan.create, TODAY).create.length, 0);
});

test('auto rules: a task staff finished is not recreated while the gap remains', () => {
  const w = loadApp();
  const profiles = { 'Bo': { _dbId: 2, clientStatus: 'active', caseworkerId: 'cw1', authorization: auth } };
  const plan = w.autoTaskPlan(profiles, cgs, cws, [{ id: 'x', sourceKey: 'nocg:2', done: true, text: 'Assign a caregiver' }], TODAY);
  assert.strictEqual(plan.create.length, 0);
  assert.strictEqual(plan.close.length, 0);
});

test('auto rules: closes when fixed, but not when caregivers simply failed to load', () => {
  const w = loadApp();
  const open = [{ id: 'x', sourceKey: 'nocg:2', done: false, text: 'Assign a caregiver', client: 'Bo' }];
  const fixed = { 'Bo': { _dbId: 2, clientStatus: 'active', caregiverId: 'cg1', caseworkerId: 'cw1', authorization: auth } };
  assert.strictEqual(w.autoTaskPlan(fixed, cgs, cws, open, TODAY).close.length, 1);
  const broken = { 'Bo': { _dbId: 2, clientStatus: 'active', caseworkerId: 'cw1', authorization: auth } };
  const p2 = w.autoTaskPlan(broken, {}, cws, open, TODAY);
  assert.strictEqual(p2.close.length, 0);
  assert.strictEqual(p2.create.length, 0);
});

test('auto rules: manual tasks are never closed or changed', () => {
  const w = loadApp();
  const manual = [{ id: 'm', text: 'Assign a caregiver', client: 'Ann', done: false }];
  const profiles = { 'Ann': { _dbId: 1, clientStatus: 'active', caregiverId: 'cg1', caseworkerId: 'cw1', authorization: auth } };
  const plan = w.autoTaskPlan(profiles, cgs, cws, manual, TODAY);
  assert.strictEqual(plan.close.length + plan.escalate.length + plan.create.length, 0);
});

test('auto rules: an overdue reassessment escalates the existing task, an expired carrier auth too', () => {
  const w = loadApp();
  const profiles = {
    'Late Champs': { _dbId: 5, clientStatus: 'active', caregiverId: 'cg1', caseworkerId: 'cw1',
      authorization: { hours: '10', effectiveDate: '04/01/2026', reassessDate: '10/01/2026' } },
    'Late Carrier': { _dbId: 6, clientStatus: 'active', program: 'carrier', caregiverId: 'cg1', caseworkerId: 'cw1',
      carrierAuth: { startDate: '2026-01-01', endDate: '2026-12-01' } },
    'Fine Champs': { _dbId: 7, clientStatus: 'active', caregiverId: 'cg1', caseworkerId: 'cw1', authorization: auth },
  };
  const todos = [
    { id: 'r1', client: 'Late Champs', text: 'DHS-1210 reassessment due 10/01/2026', done: false },
    { id: 'r2', client: 'Late Carrier', text: 'Carrier authorization ends 12/01/2026 (Humana) — get it renewed', done: false },
    { id: 'r3', client: 'Fine Champs', text: 'DHS-1210 reassessment due 12/20/2026', done: false },
  ];
  const plan = w.autoTaskPlan(profiles, cgs, cws, todos, TODAY);
  assert.strictEqual(plan.escalate.map((x) => x.task.id).sort().join(','), 'r1,r2');
  assert.strictEqual(plan.create.length, 0, 'no second renewal task');
});

test('runAutoTasks waits for a complete load', () => {
  const w = loadApp(); resetStorage(w);
  w.saveProfilesLS(({ 'Bo': { _dbId: 2, clientStatus: 'active' } }));
  w._profilesCache = null;
  w._initialLoadDone = false;
  assert.strictEqual(w.runAutoTasks(true), null);
});

test('a server that drops task keys does not trigger a re-create loop', async () => {
  const w = loadApp(); resetStorage(w);
  w._store.setItem('lhca_todos', JSON.stringify([{ id: '30', dbId: 30, text: 'Assign a caregiver', client: 'Bo', sourceKey: 'nocg:2', done: false }]));
  w._savesInFlight = 0;
  w._tasksLoadedOnce = false;
  w.fetch = async () => ({ ok: true, json: async () => [{ id: 30, task_text: 'Assign a caregiver', client_name: 'Bo', done: false }] });
  w.loadTasksAPI();
  await new Promise((r) => setTimeout(r, 20));
  const t = w.getTodos().find((x) => x.dbId === 30);
  assert.strictEqual(t.sourceKey, 'nocg:2', 'local key kept');
  assert.strictEqual(w._tasksLoadedOnce, false, 'automatic tasks stay off until the server keeps keys');
});
