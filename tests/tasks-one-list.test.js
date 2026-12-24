'use strict';
// The one-list Tasks page: the add line, the date and star on a row, undo, and the task window.
const fs = require('node:fs'); const path = require('node:path');
const { test, after } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
after(() => loadApp().close());
const html = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
const between = (a, b) => html.slice(html.indexOf(a), html.indexOf(b, html.indexOf(a)));
const PAGE = between('<div class="page" id="page-tasks">', '<!-- MDHHS BILLING PAGE');
const MODAL = between('<div class="modal-overlay" id="taskEditModal">', '<!-- PROMPT MODAL');

function setup(todos) {
  const w = loadApp(); resetStorage(w);
  const d = w.document, $ = (q) => d.querySelector(q), $$ = (q) => [...d.querySelectorAll(q)];
  ['page-tasks', 'taskEditModal', 'taskUndo', 'todoList', 'todoText', 'todoDue', 'todoClient'].forEach((id) => { let e; while ((e = d.getElementById(id))) e.remove(); });
  d.body.insertAdjacentHTML('beforeend', PAGE + MODAL);
  const saved = [], said = [], alerts = [];
  w.saveTaskAPI = (t) => { saved.push(JSON.parse(JSON.stringify(t))); return Promise.resolve(); };
  w.showToast = (m) => said.push(m); w.showAlert = (m) => alerts.push(m); w._ariaAnnounce = () => {};
  w.currentUserEmail = () => 'tom@example.com';
  w._store.setItem('lhca_clients', JSON.stringify({ c7: { _dbId: 7, _name: 'Zzann Zzone' }, c8: { _dbId: 8, _name: 'Zztwin Zzsame', medicaidId: '1111111111' },
    c9: { _dbId: 9, _name: 'Zztwin Zzsame', medicaidId: '2222222222' }, c10: { _dbId: 10, _name: 'Bill Zzfour' }, c11: { _dbId: 11, _name: 'Zzcora Zzfive' } }));
  w._store.setItem('lhca_caregivers', JSON.stringify({ g1: { id: 'g1', name: 'Zzcora Helper' } }));
  w._profilesCache = null; w._clientCacheOk = false;
  w.saveTodos(todos || []); w.resetTaskView(); w.populateTodoClientSelect(); w.resetTaskAdd(); w.renderTodos();
  // jsdom here doesn't run inline handlers
  const press = (e) => { const f = e.type === 'checkbox' ? 'onchange' : 'onclick'; e.getAttribute(f) ? new w.Function(e.getAttribute(f)).call(e) : e.click(); };
  const type = (v) => { $('#todoText').value = v; w._taskAddTyped(); };
  const T = w._todayYmd();
  return { press, w, d, $, $$, saved, said, alerts, type, T, day: (n) => w._addDays(T, n), list: () => $('#todoList').textContent };
}

test('a day is read out of the words, and a time of day stays in them', () => {
  const w = loadApp();
  for (const [text, want] of [
    ['call zzann tomorrow 2pm', ['call zzann 2pm', '2026-06-18']], ['Tomorow call Zzann', ['call Zzann', '2026-06-18']], ['call today', ['call', '2026-06-17']],
    ['send forms by Friday', ['send forms', '2026-06-19']], ['call wednesday', ['call', '2026-06-24']], ['next friday lunch', ['lunch', '2026-06-26']],
    ['next week check in', ['check in', '2026-06-24']], ['in 2 weeks call back', ['call back', '2026-07-01']], ['call on 1/5', ['call', '2027-01-05']],
    ['pay by Dec 31', ['pay', '2026-12-31']], ['check 1/1 hours tomorrow', ['check 1/1 hours', '2026-06-18']], ['call before friday', ['call before friday', '']],
    ['every monday check mail', ['every monday check mail', '']], ['fix DOB 1/2/1980', ['fix DOB 1/2/1980', '']], ['due on 2/30', ['due on 2/30', '']], ['by 1/5/2020', ['by 1/5/2020', '']], ['', ['', '']],
  ]) { const r = w.readTaskLine(text, '2026-06-17'); assert.deepStrictEqual([r.task, r.due], want, text); }
});

test('typing one line fills the day and client, says how it was read, and saves that', () => {
  const s = setup();
  s.type('call zzann tomorrow 2pm');
  assert.deepStrictEqual([s.$('#todoDay').selectedOptions[0].textContent, s.$('#todoClient').value], ['Tomorrow', 'c7']);
  assert.match(s.$('#todoRead').textContent, /Saves as "call zzann 2pm", tomorrow\./);
  s.w.addTodo();
  const t = s.saved[0];
  assert.deepStrictEqual([t.text, t.due, t.recordType, t.recordId, t.assignee], ['call zzann 2pm', s.day(1), 'client', '7', '']);
  assert.deepStrictEqual(s.said, ['Added for tomorrow.']);
  assert.deepStrictEqual([s.$('#todoText').value, s.$('#todoClient').value, s.$('#todoDue').value], ['', '', s.T], 'ready for the next one');
  // Rubbing the words out takes the day and client back.
  s.type('call zzann tomorrow'); assert.match(s.$('#todoRead').textContent, /Already open for Zzann Zzone: call zzann 2pm/);
  s.type('call'); assert.deepStrictEqual([s.$('#todoDue').value, s.$('#todoClient').value, s.$('#todoRead').textContent], [s.T, '', '']);
  // Keep my words: nothing is taken out.
  s.type('Review monday report'); s.w._taskAddKeep(); s.w.addTodo();
  assert.deepStrictEqual([s.saved[1].text, s.saved[1].due], ['Review monday report', s.T]);
  s.type('tomorrow'); s.w.addTodo(); assert.strictEqual(s.saved.length, 2, 'a day is not a task'); assert.match(s.said.pop(), /what needs to be done/);
});

test('what was picked by hand wins over the words', () => {
  const s = setup();
  s.w._taskAddDay(s.day(7)); s.w._taskAddClient('c9'); s.type('call zzann tomorrow'); s.w.addTodo();
  assert.deepStrictEqual([s.saved[0].due, s.saved[0].recordId], [s.day(7), '9']);
  s.w._taskAddDay('pick'); assert.ok(!s.$('#todoDue').hidden); s.$('#todoDue').value = '2030-07-04'; s.type('x tomorrow'); s.w.addTodo();
  assert.strictEqual(s.saved[1].due, '2030-07-04'); assert.ok(s.$('#todoDue').hidden);
  s.w._taskAddDay(''); s.type('y'); s.w.addTodo(); assert.strictEqual(s.saved[2].due, '');
});

test('a client is never guessed: a shared name asks which, and an everyday word is not a name', () => {
  const s = setup();
  s.type('call zztwin tomorrow'); assert.strictEqual(s.$('#todoClient').value, '');
  assert.match(s.$('#todoRead').textContent, /Which client\?.*1111111111.*2222222222/);
  s.type('call zzcora'); assert.strictEqual(s.$('#todoClient').value, '', 'also a caregiver'); assert.match(s.$('#todoRead').textContent, /Which client\? Zzcora Zzfive/);
  s.type('call zzcora zzfive'); assert.strictEqual(s.$('#todoClient').value, 'c11');
  s.type('ask about the bill'); assert.strictEqual(s.$('#todoClient').value, '');
  s.type('call bill zzfour'); assert.strictEqual(s.$('#todoClient').value, 'c10');
  s.w._taskAddClient(''); s.type('call bill zzfour now'); assert.strictEqual(s.$('#todoClient').value, '', 'cleared by hand stays cleared');
  s.w._taskAddClient('c7'); const p = JSON.parse(s.w._store.getItem('lhca_clients')); delete p.c7; s.w._store.setItem('lhca_clients', JSON.stringify(p)); s.w._profilesCache = null; s.w._clientCacheOk = false;
  s.type('x'); s.w.addTodo(); assert.strictEqual(s.saved.length, 0); assert.match(s.alerts[0], /no longer in the list/);
});

test('the row: move the date, star it, take it', () => {
  const s = setup([{ id: 'a', text: 'Call', due: s0() }]);
  function s0() { return loadApp()._addDays(loadApp()._todayYmd(), -3); }
  assert.match(s.list(), /Overdue 1.*3 days overdue/);
  s.press(s.$('.task-when')); assert.ok(s.$('#taskWhenPop'));
  s.w.renderTodos(); assert.ok(s.$('.task-row #taskWhenPop'), 'a background refresh keeps it open');
  s.press(s.$$('#taskWhenPop .task-days button')[1]);
  assert.strictEqual(s.saved[0].due, s.day(1)); assert.ok(!s.$('#taskWhenPop')); assert.match(s.list(), /Coming up 1.*Tomorrow/);
  s.press(s.$('.task-star')); assert.strictEqual(s.saved[1].priority, 'high'); assert.strictEqual(s.$('.task-star').getAttribute('aria-pressed'), 'true');
  s.press(s.$('.task-star')); assert.strictEqual(s.saved[2].priority, 'normal');
  s.press(s.$('.task-take')); assert.strictEqual(s.saved[3].assignee, 'tom@example.com'); assert.match(s.list(), /Me/);
  s.w.moveTask('a', s.day(1)); assert.strictEqual(s.saved.length, 4, 'the same day saves nothing');
  s.w.moveTask('gone', s.day(1)); assert.match(s.said.pop(), /no longer on the list/);
});

test('waiting, category, automatic and follow-up are still told, and markup in a task is only text', () => {
  const s = setup([{ id: 'a', text: '<img src=x onerror=1>', note: '<b>n</b>', due: '2030-01-05', status: 'waiting', waitingOn: '<i>DHS</i>', category: 'billing', sourceKey: 'nocg:7', parentId: 'p', client: 'Zzann Zzone', recordType: 'client', recordId: '7' }]);
  assert.match(s.list(), /Follow up: Jan 5, 2030Zzann ZzoneWaiting on <i>DHS<\/i>.*BillingFollow-upAutomatic/);
  assert.strictEqual(s.$$('#todoList img, #todoList b, #todoList i').length, 0);
});

test('finishing offers undo and a follow-up, also after the list was reloaded under a server id', () => {
  const s = setup([{ id: 'td_1', text: 'Call', due: loadApp()._todayYmd(), client: 'Zzann Zzone', recordType: 'client', recordId: '7' }]);
  s.press(s.$('.task-tick')); assert.ok(s.saved[0].done); assert.match(s.$('#taskUndo').textContent, /Task finished/);
  s.w._taskMade.td_1 = { dbId: 55, version: null };
  const t = s.w.getTodos()[0]; t.id = '55'; t.dbId = 55; s.w.saveTodos([t]);
  s.$$('#taskUndo button')[0].click(); assert.ok(!s.w.getTodos()[0].done); assert.ok(!s.$('#taskUndo'));
  s.w.toggleTodo('55'); s.$$('#taskUndo button')[1].click();
  assert.ok(s.$('#taskEditModal').classList.contains('open')); assert.strictEqual(s.$('#taskEditClient').value, 'c7');
  s.$('#taskEditName').value = 'Next'; s.$('#taskEditSaveBtn').click();
  assert.deepStrictEqual([s.saved.at(-1).text, s.saved.at(-1).parentId], ['Next', '55']);
  delete s.w._taskMade.td_1;
});

test('the task window saves only what was changed, and says so if the task is gone', () => {
  const s = setup([{ id: 'a', text: 'Call', due: '2030-01-05', note: 'old', client: 'Zzann Zzone', recordType: 'client', recordId: '7' }]);
  const store = (f) => { const t = s.w.getTodos(); f(t); s.w.saveTodos(t); };
  s.press(s.$('.task-text')); store((t) => { t[0].due = '2030-02-02'; });   // someone else moved it meanwhile
  s.$('#taskEditNote').value = 'new'; s.$('#taskEditSaveBtn').click();
  assert.deepStrictEqual([s.saved[0].note, s.saved[0].due, s.saved[0].recordId], ['new', '2030-02-02', '7']);
  s.press(s.$('.task-text')); s.$('#taskEditSaveBtn').click(); assert.strictEqual(s.saved.length, 1, 'nothing changed, nothing saved');
  s.press(s.$('.task-text')); s.$('#taskEditClient').value = ''; s.$('#taskEditSaveBtn').click(); assert.deepStrictEqual([s.saved[1].client, s.saved[1].recordId], ['', '']);
  s.press(s.$('.task-text')); s.$('#taskEditNote').value = 'kept'; s.$('#taskEditFollowUp').click();
  assert.strictEqual(s.saved[2].note, 'kept', 'a follow-up keeps what was typed'); assert.match(s.$('#taskEditTitle').textContent, /Follow-up/); assert.strictEqual(s.$('#taskEditMore').style.display, 'none');
  s.$('#taskEditCancelBtn').click(); s.press(s.$('.task-text')); store((t) => t.splice(0)); s.$('#taskEditNote').value = 'z'; s.$('#taskEditSaveBtn').click();
  assert.match(s.alerts[0], /not saved/);
});

test('an open automatic task cannot be removed, only finished', () => {
  const s = setup([{ id: 'a', text: 'Assign', sourceKey: 'nocg:7' }, { id: 'b', text: 'Mine' }]);
  s.w.editTodoTask('a'); assert.strictEqual(s.$('#taskEditRemove').style.display, 'none');
  s.w.editTodoTask('b'); assert.strictEqual(s.$('#taskEditRemove').style.display, '');
});

test('filters: whose, waiting, important, search; removing finished tasks only without a filter', () => {
  const s = setup([{ id: 'a', text: 'Alpha form', assignee: 'tom@example.com' }, { id: 'b', text: 'Beta', status: 'waiting' }, { id: 'c', text: 'Gamma', priority: 'high' }, { id: 'd', text: 'Delta form', done: true }]);
  const names = () => s.$$('.task-text').map((x) => x.textContent).join();
  assert.strictEqual(names(), 'Gamma,Alpha form,Beta');
  s.w.setTaskView('assignee', 'me'); assert.strictEqual(names(), 'Alpha form');
  s.type('Mine'); s.w.addTodo(); assert.strictEqual(s.saved[0].assignee, 'tom@example.com'); assert.strictEqual(names(), 'Mine,Alpha form');
  s.w.resetTaskView(); s.w.setTaskView('show', 'waiting'); assert.strictEqual(names(), 'Beta');
  s.type('Other'); s.w.addTodo(); assert.match(s.said.pop(), /hidden by the filters/);
  s.w.setTaskView('show', 'high'); assert.strictEqual(names(), 'Gamma');
  s.w.resetTaskView('form'); s.w.renderTodos(); assert.strictEqual(names(), 'Alpha form,Delta form', 'a search finds finished ones too'); assert.strictEqual(s.$('#taskSearch').value, 'form');
  assert.doesNotMatch(s.list(), /Remove all finished/);
  s.w.resetTaskView(); s.w.setTaskView('doneOpen', true); assert.match(s.list(), /Remove all finished/);
});

test('an empty list says it is still loading until the tasks have arrived', () => {
  const s = setup(); const was = [s.w.eval('spToken'), s.w._loadOk.tasks];
  s.w.eval("spToken='x'"); s.w._loadOk.tasks = 0; s.w.renderTodos(); assert.match(s.list(), /Loading tasks/);
  s.w._loadOk.tasks = 1; s.w.renderTodos(); assert.match(s.list(), /Nothing to do/);
  s.w.spToken = was[0]; s.w._loadOk.tasks = was[1];
});
