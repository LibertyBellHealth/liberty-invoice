'use strict';
// Release 7.13: tasks, documents, the assistant, workflows and backups work on the client's store key.
// Two clients with one name stay two people: each is in the backup, each restores as itself, and a task,
// history entry or assistant change that names only "Jane Doe" never lands on the wrong one. The
// duplicate-name block stays on; these tests put duplicates in directly.
const { test, afterEach } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
loadApp().REASSESS_ON = true;   // off in the app for now; kept working for when it returns

const restore = [];
function stub(w, name, fn) { restore.push([w, name, w[name]]); w[name] = fn; }
afterEach(() => { while (restore.length) { const [w, n, f] = restore.pop(); w[n] = f; } });
const tick = (ms = 20) => new Promise((r) => setTimeout(r, ms));
const raw = (w) => JSON.parse(w._store.getItem('lhca_clients') || '{}');
const eq = (a, b) => assert.deepStrictEqual(JSON.parse(JSON.stringify(a)), b);
const json = (body, status) => ({ ok: (status || 200) < 400, status: status || 200,
  json: () => Promise.resolve(body), text: () => Promise.resolve(JSON.stringify(body)) });

// Two Jane Does (ids 7 and 8) and Bo (9), all on caregiver cg1.
function app(extra) {
  const w = loadApp(); resetStorage(w);
  w.eval("activeProfileName=null; _activeKey=null; _savesInFlight=0;");
  const s = { alerts: [], audits: [], posts: [], saves: [] };
  stub(w, 'showAlert', (m) => s.alerts.push(String(m)));
  stub(w, 'showToast', () => {}); stub(w, 'logActivity', () => {}); stub(w, 'updateStats', () => {});
  stub(w, 'renderOverviewPane', () => {}); stub(w, 'renderTodos', () => {}); stub(w, 'updateTaskBadge', () => {});
  stub(w, 'saveTaskAPI', () => {});
  stub(w, 'addAuditEntry', (n, a, id) => s.audits.push({ name: n, action: a, id }));
  stub(w, 'showConfirm', (m, ok, o) => { s.confirm = String(m); s.ok = ok; s.opts = o; });
  const base = { clientStatus: 'active', startDate: '2025-01-01', caregiverId: 'cg1', invoices: [] };
  const c = {
    c7: Object.assign({}, base, { _name: 'Jane Doe', clientName: 'Jane Doe', _dbId: 7, medicaidId: '1111', ssnLast4: '1111', phone: '111' }),
    c8: Object.assign({}, base, { _name: 'Jane Doe', clientName: 'Jane Doe', _dbId: 8, medicaidId: '2222', ssnLast4: '2222', phone: '222' }),
    c9: Object.assign({}, base, { _name: 'Bo Ray', clientName: 'Bo Ray', _dbId: 9, medicaidId: '3333' }),
  };
  Object.keys(extra || {}).forEach((k) => Object.assign(c[k], extra[k]));
  w._store.setItem('lhca_clients', JSON.stringify(c));
  w._store.setItem('lhca_id_map', JSON.stringify({ 'Jane Doe': 7, 'Bo Ray': 9 }));
  w.saveCaregiversLS({ cg1: { id: 'cg1', name: 'Cara Giver' } });
  w._profilesCache = null;
  dialogs(w);
  return { w, s };
}
// The task and workflow dialogs, from the real page.
const PAGE = require('fs').readFileSync(require('path').join(__dirname, '..', 'index.html'), 'utf8');
const slice = (from, to) => PAGE.slice(PAGE.indexOf(from), PAGE.indexOf(to, PAGE.indexOf(from)));
function dialogs(w) {
  if (w.document.getElementById('taskEditModal')) return;
  w.document.body.insertAdjacentHTML('beforeend', slice('<div class="modal-overlay" id="taskEditModal">', 'id="promptModal"').replace(/<div[^<]*$/, '') +
    slice('<div class="modal-overlay" id="workflowModal">', 'id="emailComposerModal"').replace(/<div[^<]*$/, '') + '<div id="page-tasks"></div><div id="page-detail"></div>');
}
const open = (w, key) => w.eval("activeProfileName=clientNameOf('" + key + "'); _activeKey='" + key + "';");
const byName = (c, n) => Object.values(c).filter((r) => r && r._name === n);

// ── Backups and exports ─────────────────────────────────────────────────────────────────────────
test('a backup holds both same-name clients, each with its own name, id and SSN', () => {
  const { w } = app();
  const p = w._buildBackupPayload(true, {}, {}, { c7: '111-11-1111', c8: '222-22-2222' });
  assert.strictEqual(p._clientsKeyedBy, 'store');
  eq(Object.keys(p.clients).sort(), ['c7', 'c8', 'c9']);
  eq(byName(p.clients, 'Jane Doe').map((r) => r._dbId + ':' + r.ssn), ['7:111-11-1111', '8:222-22-2222']);
  const m = w._buildBackupPayload(false);
  eq(byName(m.clients, 'Jane Doe').map((r) => r.ssn), ['***-**-1111', '***-**-2222']);
});

test('the full-backup SSN read fetches each twin by its own id', async () => {
  const { w } = app();
  const urls = [];
  stub(w, 'fetch', (u) => { urls.push(String(u)); const id = String(u).match(/clients\/(\d+)\/ssn/)[1]; return Promise.resolve(json({ ssn: id + id + id + '-00-0000' })); });
  const cs = await w._fetchClientSsnsForBackup();
  eq([cs.ssns.c7, cs.ssns.c8], ['777-00-0000', '888-00-0000']);
});

test('a JSON export holds both twins, each with its own notes', async () => {
  const { w } = app();
  w.saveClientNotesMap({ 7: [{ id: 1, body: 'seven' }], 8: [{ id: 2, body: 'eight' }] });
  let saved = null;
  stub(w, 'Blob', function (parts) { saved = parts.join(''); });
  w.URL.createObjectURL = () => 'blob:x'; w.URL.revokeObjectURL = () => {};
  await w._doExportProfiles(false);
  const file = JSON.parse(saved);
  assert.strictEqual(file._clientsKeyedBy, 'store');
  eq(byName(file.clients, 'Jane Doe').map((r) => r._dbId + ':' + r.notesLog[0].body), ['7:seven', '8:eight']);
});

function restoreApp(fileObj, serverFn) {
  const { w, s } = app();
  w.API_BASE = w.eval('API_BASE');
  s.restores = [];
  stub(w, 'restoreClientOnServer', (name, rec, opts) => { s.restores.push({ name, mid: rec.medicaidId, id: opts && opts.id, target: opts && opts.targetId }); return Promise.resolve(serverFn ? serverFn(name, rec, opts) : { id: (opts && opts.id) || 50 }); });
  stub(w, '_restoreClientNotes', (cid, rec) => { (s.notes = s.notes || []).push(cid + ':' + rec.medicaidId); return Promise.resolve(); });
  stub(w, '_pushSettings', () => Promise.resolve()); stub(w, 'loadProfilesAPI', () => {});
  stub(w, 'renderSidebarClients', () => {}); stub(w, 'renderClientGrid', () => {});
  const ev = { target: { value: 'x' } };
  return { w, s, run: async () => { w._importProfilesRaw(JSON.stringify(fileObj), ev); if (s.ok && /already here/.test(s.confirm)) { const go = s.ok; s.confirm = ''; go(); } await tick(80); } };
}

test('restoring a new backup sends each twin as itself, by name and its own id', async () => {
  const { w } = app();
  const file = w._buildBackupPayload(false);
  const { s, run } = restoreApp(file);
  await run();
  eq(s.restores.map((r) => r.name + ':' + r.mid + ':' + r.id).sort(), ['Bo Ray:3333:9', 'Jane Doe:1111:7', 'Jane Doe:2222:8']);
  eq(s.notes.sort(), ['7:1111', '8:2222', '9:3333']);
  assert.ok(!/before clients with the same name/.test(s.confirm));
});

test('a twin the server sends back as "same name" is resolved with its own record', async () => {
  const { w } = app();
  const file = w._buildBackupPayload(false);
  file._apiBase = 'https://other.example';   // another database: ids not trusted
  let n = 0;
  const { w: w2, s, run } = restoreApp(file, (name, rec, opts) => (opts && opts.targetId ? { id: opts.targetId } : (rec.medicaidId === '2222' && !n++ ? { sameName: [{ id: 44 }] } : { id: 60 })));
  const asked = [];
  stub(w2, '_askSameRestore', (name, rec) => { asked.push(name + ':' + rec.medicaidId); return Promise.resolve(true); });
  await run();
  eq(asked, ['Jane Doe:2222']);
  assert.ok(s.restores.some((r) => r.mid === '2222' && r.target === 44));
});

test('an older name-keyed backup restores by name and says what it cannot hold', async () => {
  const { s, run } = restoreApp({ _exportedAt: '2026-01-01', clients: { 'Ann Old': { clientName: 'Ann Old', medicaidId: '4444', invoices: [] } } });
  await run();
  eq(s.restores.map((r) => r.name + ':' + r.mid), ['Ann Old:4444']);
  assert.match(s.confirm, /before clients with the same name were kept apart/);
});

test('the "already here" list names clients, not file keys', async () => {
  const { w } = app();
  const { s, w: w2 } = restoreApp(w._buildBackupPayload(false));
  w2._importProfilesRaw(JSON.stringify(w._buildBackupPayload(false)), { target: { value: 'x' } });
  assert.match(s.confirm, /already here: Jane Doe, Jane Doe, Bo Ray/);
  assert.ok(!/c7|c8/.test(s.confirm));
});

// ── Tasks ───────────────────────────────────────────────────────────────────────────────────────
test('a task for a twin is linked to that twin\'s id; a bare shared name links to neither', () => {
  const { w } = app();
  eq(w._taskClientFields('c8'), { client: 'Jane Doe', recordType: 'client', recordId: '8' });
  eq(w._taskClientFields('Jane Doe'), { client: 'Jane Doe', recordType: '', recordId: '' });
  eq(w._taskClientFields('Bo Ray'), { client: 'Bo Ray', recordType: 'client', recordId: '9' });
});

test('a name-only task belongs to no twin; an id task only to its own', () => {
  const { w } = app();
  const legacy = { client: 'Jane Doe' }, t8 = { client: 'Jane Doe', recordType: 'client', recordId: '8' };
  eq([w._taskIsFor(legacy, 'c7'), w._taskIsFor(legacy, 'c8'), w._taskIsFor(t8, 'c7'), w._taskIsFor(t8, 'c8')], [false, false, false, true]);
  assert.strictEqual(w._taskIsFor({ client: 'Bo Ray' }, 'c9'), true, 'a name one client has still matches');
});

test('the task editor lists each twin by key and keeps an edited task on its twin', () => {
  const { w } = app();
  w.saveTodos([{ id: 't1', text: 'Call', client: 'Jane Doe', recordType: 'client', recordId: '8', done: false }]);
  w.editTodoTask('t1');
  const sel = w.document.getElementById('taskEditClient');
  eq(Array.from(sel.options).slice(1).map((o) => o.value + '=' + o.textContent), ['c9=Bo Ray', 'c7=Jane Doe (1111)', 'c8=Jane Doe (2222)']);
  assert.strictEqual(sel.value, 'c8');
  w.document.getElementById('taskEditName').value = 'Call back';
  w.document.getElementById('taskEditSaveBtn').click();
  eq(w.getTodos().map((t) => t.text + ':' + t.recordId), ['Call back:8']);
});

test('an older name-only task on a shared name stays unlinked when edited', () => {
  const { w } = app();
  w.saveTodos([{ id: 't1', text: 'Call', client: 'Jane Doe', done: false }]);
  w.editTodoTask('t1');
  const sel = w.document.getElementById('taskEditClient');
  assert.strictEqual(sel.value, 'Jane Doe');
  w.document.getElementById('taskEditSaveBtn').click();
  eq(w.getTodos().map((t) => t.client + ':' + (t.recordId || '')), ['Jane Doe:']);
});

test('a workflow for a twin links every step to that twin\'s id', () => {
  const { w } = app(); open(w, 'c8');
  w.openWorkflowModal();
  assert.strictEqual(w.document.getElementById('wfClientSelect').value, 'c8');
  w.eval("wfSteps=[{text:'One',due:''},{text:'Two',due:''}]");
  w.saveWorkflow();
  eq(w.getTodos().map((t) => t.text + ':' + t.recordId), ['One:8', 'Two:8']);
});

test('automatic tasks cover a twin hidden from the name view, under its own id', () => {
  const { w } = app({ c8: { caregiverId: '' } });
  const plan = w.autoTaskPlan(w.getClients(), w.getCaregivers(), [], [], '2026-12-21');
  eq(plan.create.filter((t) => /^nocg/.test(t.sourceKey)).map((t) => t.sourceKey + ':' + t.client), ['nocg:8:Jane Doe']);
});

test('a renewal task matched only by a shared name is claimed by neither twin', () => {
  const { w } = app({ c7: { authorization: { reassessDate: '01/01/2026' } }, c8: { authorization: { reassessDate: '01/01/2026' } } });
  const old = { id: 'r1', text: 'DHS-1210 reassessment due (01/01/2026)', client: 'Jane Doe', done: false, due: '2026-01-01' };
  assert.strictEqual(w._findRenewalTask([old], 'dhs', 'c8', true), null);
  const keyed = { id: 'r2', text: 'DHS-1210 reassessment due (01/01/2026)', sourceKey: 'renew-dhs:8', done: false };
  assert.strictEqual(w._findRenewalTask([old, keyed], 'dhs', 'c8', true).id, 'r2');
  assert.strictEqual(w._findRenewalTask([{ id: 'r3', text: 'DHS-1210 reassessment due (x)', client: 'Bo Ray', done: false }], 'dhs', 'c9', true).id, 'r3');
});

test('a rename elsewhere moves a name-only task only when no one else has the old name', () => {
  const { w } = app();
  w.saveTodos([{ id: 't1', client: 'Jane Doe', text: 'x' }, { id: 't2', client: 'Jane Doe', recordType: 'client', recordId: '7', text: 'y' }]);
  const st = raw(w); st.c8._name = 'Jane Q'; st.c8.clientName = 'Jane Q'; w._store.setItem('lhca_clients', JSON.stringify(st)); w._profilesCache = null;
  w._followRenames({ 'Jane Doe': 'Jane Q' });
  eq(w.getTodos().map((t) => t.client), ['Jane Doe', 'Jane Doe']);
});

// ── History and emails ──────────────────────────────────────────────────────────────────────────
test('the history tab shows a twin its own entries and no name-only ones', () => {
  const { w } = app(); open(w, 'c8');
  w._store.setItem('lhca_audit', JSON.stringify([
    { client: 'Jane Doe', cid: 7, action: 'seven' }, { client: 'Jane Doe', cid: 8, action: 'eight' }, { client: 'Jane Doe', cid: null, action: 'old' }]));
  const pane = w.document.createElement('div');
  w._renderAuditPaneLocal(pane);
  assert.match(pane.textContent, /eight/);
  assert.ok(!/seven|old/.test(pane.textContent), pane.textContent);
  open(w, 'c9'); w._store.setItem('lhca_audit', JSON.stringify([{ client: 'Bo Ray', cid: null, action: 'bo-old' }]));
  const p2 = w.document.createElement('div'); w._renderAuditPaneLocal(p2);
  assert.match(p2.textContent, /bo-old/);
});

test('a twin with no id yet is not searched on the server by its shared name', () => {
  const { w } = app({ c8: { _dbId: undefined } }); open(w, 'c8');
  if (!w.document.getElementById('dpane-audit')) w.document.body.insertAdjacentHTML('beforeend', '<div id="dpane-audit"></div>');
  stub(w, 'spToken', 'tok'); let fetched = false;
  stub(w, 'fetch', () => { fetched = true; return Promise.resolve(json([])); });
  w.renderAuditPane();
  assert.strictEqual(fetched, false);
});

test('deleting a caregiver detaches the hidden twin too', () => {
  const { w } = app();
  stub(w, 'saveProfileSP', (n, d) => { return Promise.resolve(); });
  w._detachDeletedRoster('caregiver', 'cg1', 'Cara Giver');
  eq(['c7', 'c8', 'c9'].map((k) => raw(w)[k].caregiverId), ['', '', '']);
});

// ── Assistant ───────────────────────────────────────────────────────────────────────────────────
test('the assistant sees both twins, each labelled with its Medicaid ID', () => {
  const { w } = app();
  eq(w._asstFindClient({ name: 'jane' }).matches.map((m) => m.client_name), ['Jane Doe (Medicaid ID 1111)', 'Jane Doe (Medicaid ID 2222)']);
  eq(w._asstQueryRoster({ action: 'list' }).clients.map((c) => c.name), ['Bo Ray', 'Jane Doe (Medicaid ID 1111)', 'Jane Doe (Medicaid ID 2222)']);
  eq(w._asstFindCaregiver({ name: 'cara' }).matches[0].clients.map((c) => c.name), ['Bo Ray', 'Jane Doe (Medicaid ID 1111)', 'Jane Doe (Medicaid ID 2222)']);
});

test('the assistant will not act on a shared name until told which client', () => {
  const { w, s } = app();
  const r = w._asstUpdateClient({ client_name: 'Jane Doe', field: 'phone', value: '999' });
  assert.match(r.error, /More than one client is named "Jane Doe".*1111.*2222/);
  assert.strictEqual(s.ok, undefined);
  assert.match(w._asstOnboardingStatus({ client_name: 'jane' }).error, /More than one/);
  assert.match(w._asstCreateTask({ task: 'x', client_name: 'Jane Doe' }).error, /More than one/);
  assert.match(w._asstQueryBilling({ what: 'client', client_name: 'Jane Doe' }).error, /More than one/);
});

test('an assistant update named by label changes that twin, even if renamed during the dialog', async () => {
  const { w, s } = app();
  stub(w, 'saveProfileSP', (n, d) => { s.saves.push(n + ':' + d._dbId); return Promise.resolve(); });
  const r = w._asstUpdateClient({ client_name: 'Jane Doe (Medicaid ID 2222)', field: 'phone', value: '999' });
  assert.ok(r.opened, JSON.stringify(r));
  const st = raw(w); st.c8._name = 'Jane Q'; st.c8.clientName = 'Jane Q'; w._store.setItem('lhca_clients', JSON.stringify(st)); w._profilesCache = null;
  s.ok(); await new Promise((r) => setTimeout(r, 5));
  eq([raw(w).c8.phone, raw(w).c7.phone, s.saves, s.audits.map((a) => a.id)], ['999', '111', ['Jane Q:8'], [8]]);
});

test('a wrong Medicaid ID in the label is refused', () => {
  const { w } = app();
  assert.match(w._asstUpdateClient({ client_name: 'Jane Doe (Medicaid ID 9999)', field: 'phone', value: '1' }).error, /has Medicaid ID 9999/);
  assert.match(w._asstUpdateClient({ client_name: 'Bo Ray (1111)', field: 'phone', value: '1' }).error, /has Medicaid ID 1111/);
});

test('an assistant task for a labelled twin is linked to its id', () => {
  const { w } = app();
  w._asstCreateTask({ task: 'Call', client_name: 'Jane Doe (2222)' });
  w.document.getElementById('taskEditSaveBtn').click();
  eq(w.getTodos().map((t) => t.text + ':' + t.recordId), ['Call:8']);
});

test('billing answers keep twins apart', () => {
  const { w } = app({ c7: { invoices: [{ billingPeriod: '11/2026', status: 'paid' }] }, c8: { invoices: [{ billingPeriod: '11/2026', status: 'draft' }] } });
  eq(w._asstQueryBilling({ what: 'invoices', period: '11/2026' }).invoices.map((i) => i.client + ':' + i.status),
    ['Jane Doe (Medicaid ID 1111):paid', 'Jane Doe (Medicaid ID 2222):draft']);
  eq(w._asstQueryBilling({ what: 'client', client_name: 'Jane Doe (2222)' }).invoices.map((i) => i.status), ['draft']);
});

test('the automatic-task run itself covers the hidden twin', () => {
  const { w } = app({ c8: { caregiverId: '' } });
  w.eval('_tasksLoadedOnce=true; _autoTasksLast=0;'); w._initialLoadDone = true; w._dbSyncPending = 0;
  w.saveCaseworkersLS([]);
  w.runAutoTasks(true);
  eq(w.getTodos().filter((t) => /^nocg/.test(t.sourceKey)).map((t) => t.sourceKey), ['nocg:8']);
});

test('an old renewal task keyed by a shared name is escalated for neither twin', () => {
  const past = { reassessDate: '01/01/2026', hours: '1', minutes: '0', effectiveDate: '01/01/2025' };
  const { w } = app({ c7: { authorization: past }, c8: { authorization: past }, c9: { authorization: past } });
  const todos = [{ id: 'a', text: 'x', sourceKey: 'renew-dhs:Jane Doe', done: false, priority: 'normal' },
    { id: 'b', text: 'y', sourceKey: 'renew-dhs:Bo Ray', done: false, priority: 'normal' }];
  const plan = w.autoTaskPlan(w.getClients(), w.getCaregivers(), [], todos, '2026-12-21');
  eq(plan.escalate.map((x) => x.task.id), ['b']);
  assert.strictEqual(w._findRenewalTask([todos[0]], 'dhs', 'c8', true), null);
  assert.strictEqual(w._findRenewalTask([todos[1]], 'dhs', 'c9', true).id, 'b');
});

test('a client with no id yet is not shown another client\'s id-tagged history', () => {
  const { w } = app({ c9: { _dbId: undefined } }); open(w, 'c9');
  w._store.setItem('lhca_id_map', JSON.stringify({}));
  w._store.setItem('lhca_audit', JSON.stringify([{ client: 'Bo Ray', cid: 99, action: 'someone-else' }, { client: 'Bo Ray', cid: null, action: 'mine' }]));
  const pane = w.document.createElement('div'); w._renderAuditPaneLocal(pane);
  assert.match(pane.textContent, /mine/);
  assert.ok(!/someone-else/.test(pane.textContent));
});

test('an assistant update to the hidden twin changes that twin, not the one the name view shows', () => {
  const { w, s } = app();
  stub(w, 'saveProfileSP', () => Promise.resolve());
  w._asstUpdateClient({ client_name: 'Jane Doe (Medicaid ID 2222)', field: 'city', value: 'Flint' });
  s.ok();
  eq([raw(w).c8.city, raw(w).c7.city || ''], ['Flint', '']);
});

// Last: it closes the shared page, since the signed-in send leaves app timers running.
test('an email for a twin is logged under that twin\'s id', () => {
  const { w, s } = app();
  w._openDocEmailModal(null, 'x@y.com', 'S', 'B', { auditClient: 'c8' });
  const btn = Array.from(w.document.querySelectorAll('.modal-overlay button')).find((b) => /send/i.test(b.textContent));
  assert.ok(btn);
  stub(w, 'sendMailWithPDF', async () => ({ ok: true }));
  stub(w, 'fetch', () => Promise.resolve(json({}, 202)));
  stub(w, 'spToken', 'tok');
  btn.click();
  return tick(50).then(() => { const e = s.audits.find((a) => /Emailed/.test(a.action)); assert.ok(e, JSON.stringify(s.audits)); eq([e.name, e.id], ['Jane Doe', 8]); })
    .finally(() => w.close());   // the signed-in send leaves app timers running
});
