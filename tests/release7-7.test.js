'use strict';
// Release 7.7: tasks and documents find their client by id. A linked task stays with its client
// through a rename even if someone else takes the old name; task dialogs hold the client's key while
// open; the client page's task list and documents go by id.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

let real = null;
function app() {
  const w = loadApp();
  const names = ['fetch', 'showAlert', 'showTaskEditModal', 'renderOverviewPane', 'logActivity', 'updateTaskBadge', 'renderTodos', 'saveTaskAPI'];
  real = real || Object.fromEntries(names.map((n) => [n, w[n]]));
  names.forEach((n) => { w[n] = real[n]; });
  resetStorage(w);
  w.posts = [];
  w.fetch = (url, opt) => { if (opt && opt.body && typeof opt.body === 'string') w.posts.push({ url, body: JSON.parse(opt.body) });
    return Promise.resolve({ ok: true, status: 200, json: () => Promise.resolve({ id: 1, row_version: 'V' }) }); };
  w.alerts = []; w.showAlert = (m) => w.alerts.push(m);
  w.renderOverviewPane = () => {}; w.logActivity = () => {}; w.updateTaskBadge = () => {}; w.renderTodos = () => {};
  w.saveProfilesLS({ Ann: { clientName: 'Ann', _dbId: 7 }, Bo: { clientName: 'Bo', _dbId: 9 } });
  w._store.setItem('lhca_id_map', JSON.stringify({ Ann: 7, Bo: 9 }));
  w.eval("activeProfileName=null; _activeKey=null");
  return w;
}
function swapNames(w) {   // Ann -> "Ann Lee", then Bo takes "Ann"
  const p = w.getProfiles(); p['Ann Lee'] = p.Ann; p['Ann Lee'].clientName = 'Ann Lee'; delete p.Ann; w.saveProfilesLS(p);
  const q = w.getProfiles(); q.Ann = q.Bo; q.Ann.clientName = 'Ann'; delete q.Bo; w.saveProfilesLS(q);
  w._store.setItem('lhca_id_map', JSON.stringify({ 'Ann Lee': 7, Ann: 9 }));
}

test('a linked task stays with its client when someone else takes the old name', () => {
  const w = app();
  const t = { id: 'r77a', text: 'Call', client: 'Ann', recordType: 'client', recordId: '7' };
  swapNames(w);   // the task still says "Ann" until it is relabelled
  w._linkTaskClient(t);
  assert.strictEqual(t.recordId, '7');
  assert.strictEqual(t.client, 'Ann Lee');
});

test('a task with no link yet is linked by its name', () => {
  const w = app();
  const t = { id: 'r77b', text: 'Call', client: 'Bo' };
  w._linkTaskClient(t);
  assert.deepStrictEqual([t.recordType, t.recordId], ['client', '9']);
});

test('the task dialog lists clients by key and saves the chosen client by id', () => {
  const w = app();
  let opts; w.showTaskEditModal = (o) => { opts = o; };
  w.saveTodos([{ id: 'r77c', text: 'Call', client: 'Ann', recordType: 'client', recordId: '7' }]);
  w.editTodoTask('r77c');
  const f = w._taskFieldsFrom({ name: 'Call', client: w._clientRef('Bo') });
  assert.deepStrictEqual([f.client, f.recordType, f.recordId], ['Bo', 'client', '9']);
  const none = w._taskFieldsFrom({ name: 'Call', client: '' });
  assert.deepStrictEqual([none.client, none.recordType, none.recordId], ['', '', '']);
  assert.ok(opts.onSave);
});

test('the dialog\'s client list uses keys as values', () => {
  const w = app();
  ['taskEditModal', 'taskEditTitle', 'taskEditSubtitle', 'taskEditSaveBtn', 'taskEditCancelBtn'].forEach((id) => {
    if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend',
      /Btn$/.test(id) ? '<div><button id="' + id + '"></button></div>' : '<div id="' + id + '"></div>');
  });
  ['taskEditName', 'taskEditDue', 'taskEditNote'].forEach((id) => {
    if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend', '<input id="' + id + '">');
  });
  if (!w.document.getElementById('taskEditClient')) w.document.body.insertAdjacentHTML('beforeend', '<select id="taskEditClient"></select>');
  w.showTaskEditModal({ client: 'Bo' });
  const sel = w.document.getElementById('taskEditClient');
  assert.deepStrictEqual(Array.from(sel.options).map((o) => o.value).sort(), ['', 'c7', 'c9']);
  assert.strictEqual(sel.value, 'c9');
});

test('adding a task for a client renamed while the dialog was open adds it to that client', () => {
  const w = app();
  let save; w.showTaskEditModal = (o) => { save = o.onSave; };
  w.saveTaskAPI = () => {};
  w.addTaskForClient('Ann');
  swapNames(w);
  save({ name: 'Call back', client: '' });
  const t = w.getTodos().find((x) => x.text === 'Call back');
  assert.deepStrictEqual([t.client, t.recordId], ['Ann Lee', '7']);
});

test('adding a task for a client deleted while the dialog was open adds nothing', () => {
  const w = app();
  let save; w.showTaskEditModal = (o) => { save = o.onSave; };
  w.saveTaskAPI = () => {};
  w.addTaskForClient('Ann');
  const p = w.getProfiles(); delete p.Ann; w.saveProfilesLS(p);
  save({ name: 'Call back', client: '' });
  assert.strictEqual(w.getTodos().length, 0);
  assert.match(w.alerts.join(), /no longer in the list/);
});

test('a client\'s task list goes by id, not by the name on the task', () => {
  const w = app();
  w.saveTodos([
    { id: 'r77d', text: 'Mine', client: 'Ann', recordType: 'client', recordId: '7' },
    { id: 'r77e', text: 'Not linked yet', client: 'Ann Lee' },
  ]);
  swapNames(w);   // the first task still says "Ann", which is now Bo
  const ids = (n) => JSON.parse(JSON.stringify(w.getTodos().filter((t) => w._taskIsFor(t, n)).map((t) => t.id)));
  assert.deepStrictEqual(ids('Ann Lee'), ['r77d', 'r77e']);
  assert.deepStrictEqual(ids('Ann'), []);
});

test('deleting a client detaches its tasks for good, including ones labelled with an old name', async () => {
  const w = app();
  w.saveTodos([
    { id: 'r77f', text: 'Old label', client: 'Ann', recordType: 'client', recordId: '7', dbId: 501 },
    { id: 'r77g', text: 'Bo task', client: 'Bo', recordType: 'client', recordId: '9', dbId: 502 },
  ]);
  const p = w.getProfiles(); p['Ann Lee'] = p.Ann; p['Ann Lee'].clientName = 'Ann Lee'; delete p.Ann; w.saveProfilesLS(p);
  w._forgetDeletedClient('Ann Lee');
  await new Promise((r) => setTimeout(r, 10));
  const f = w.getTodos().find((t) => t.id === 'r77f');
  assert.deepStrictEqual([f.client, f.recordType, f.recordId], ['', '', '']);
  const sent = w.posts.filter((x) => /\/tasks$/.test(x.url)).map((x) => [x.body.client, x.body.record_id]);
  assert.deepStrictEqual(sent, [['', null]], 'the server copy is detached too, not relinked to the client being deleted');
  assert.strictEqual(w.getTodos().find((t) => t.id === 'r77g').client, 'Bo');
});

test('the Tasks page quick-add links the chosen client by id', () => {
  const w = app();
  w.saveTaskAPI = () => {};
  ['todoText', 'todoDue', 'todoNote'].forEach((id) => {
    if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend', '<input id="' + id + '">');
  });
  if (!w.document.getElementById('todoClient')) w.document.body.insertAdjacentHTML('beforeend', '<select id="todoClient"></select>');
  w.populateTodoClientSelect();
  const sel = w.document.getElementById('todoClient');
  assert.ok(Array.from(sel.options).some((o) => o.value === 'c9'));
  sel.value = 'c9';
  w.document.getElementById('todoText').value = 'Fax form';
  w.addTodo();
  const t = w.getTodos()[0];
  assert.deepStrictEqual([t.client, t.recordType, t.recordId], ['Bo', 'client', '9']);
});

test('the documents tab uses the open client\'s id, found by key', () => {
  const w = app();
  w.eval("activeProfileName='Ann'; _activeKey='c7'");
  const p = w.getProfiles(); p['Ann Lee'] = p.Ann; p['Ann Lee'].clientName = 'Ann Lee'; delete p.Ann;
  w.saveProfilesLS(p);
  w.eval("activeProfileName='Ann'");   // a stale name on the page
  assert.strictEqual(w.getHcClientId(), 7);
});

test('the client page task list shows that client\'s tasks by id', () => {
  const w = app();
  w.renderTodos = real.renderTodos;
  if (!w.document.getElementById('todoList')) w.document.body.insertAdjacentHTML('beforeend', '<div id="todoList"></div>');
  w.saveTodos([
    { id: 'r77h', text: 'Linked one', client: 'Ann', recordType: 'client', recordId: '7', due: '2000-01-01' },
    { id: 'r77i', text: 'Bo thing', client: 'Bo', recordType: 'client', recordId: '9', due: '2000-01-01' },
  ]);
  swapNames(w);
  w.eval("_taskView.tab='open'");
  w.renderTodos('Ann Lee');
  const html = w.document.getElementById('todoList').innerHTML;
  assert.match(html, /Linked one/);
  assert.doesNotMatch(html, /Bo thing/);
});

test('the client overview lists that client\'s open tasks by id', () => {
  const w = app();
  w.renderOverviewPane = real.renderOverviewPane;
  if (!w.document.getElementById('dpane-overview')) w.document.body.insertAdjacentHTML('beforeend', '<div id="dpane-overview"></div>');
  w.saveTodos([
    { id: 'r77j', text: 'Linked open task', client: 'Ann', recordType: 'client', recordId: '7' },
    { id: 'r77k', text: 'Someone else task', client: 'Bo', recordType: 'client', recordId: '9' },
  ]);
  swapNames(w);
  w.eval("activeProfileName='Ann Lee'; _activeKey='c7'");
  try { w.renderOverviewPane(); } catch (e) { /* parts of the page are missing */ }
  const html = w.document.getElementById('dpane-overview').innerHTML;
  assert.match(html, /Linked open task/);
  assert.doesNotMatch(html, /Someone else task/);
});
