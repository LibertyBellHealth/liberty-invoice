'use strict';
// Release 10.3: a Retry never puts old text over a coworker's edit or loses yours, a lost answer never makes a
// second record, imports and invoice status changes are on the history, and usage events don't say who.
const { test, after } = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs'), path = require('node:path');
const { loadApp, resetStorage } = require('./harness');

const tick = (ms) => new Promise((r) => setTimeout(r, ms || 5));
const plain = (o) => JSON.parse(JSON.stringify(o));
const reply = (status, body) => ({ ok: status < 400, status, json: async () => body, text: async () => JSON.stringify(body) });
after(() => loadApp().close());
const real = {};
function stub(w, n, f) { if (!(n in real)) real[n] = w[n]; w[n] = f; }
function app(server) {
  const w = loadApp(); Object.keys(real).forEach((n) => { w[n] = real[n]; }); resetStorage(w);
  w.eval("_apiToken='t'; spToken='x'; activeProfileName=null; _activeKey=null; _savesInFlight=0; _saveFails={}; _auditWaiting={}; _taskMade=Object.create(null); _taskTries=Object.create(null); _taskSaveChain={}; _rosterTries=Object.create(null);");
  const s = { calls: [], alerts: [] };
  stub(w, 'fetch', async (url, o) => {
    const p = String(url).replace(/^.*\/api/, ''), body = o && typeof o.body === 'string' && o.body[0] === '{' ? JSON.parse(o.body) : null;
    s.calls.push({ path: p, body, method: (o && o.method) || 'GET' });
    const r = server && (await server(p, body, s, o)); if (r === 'down') throw new Error('offline'); return reply(...(r || [200, {}]));
  });
  stub(w, 'showAlert', (m) => s.alerts.push(String(m)));
  stub(w, 'showConfirm', (m, ok) => { s.ok = ok; });
  ['showToast', 'renderTodos', 'updateStats', 'renderSidebarClients', 'runAutoTasks', 'updateTaskBadge', 'renderOverviewPane', 'renderAuthPane', '_fileDhsPdf', '_syncReassessTask'].forEach((n) => { if (typeof w[n] === 'function') stub(w, n, () => {}); });
  s.fails = () => plain(w.eval('Object.keys(_saveFails)'));
  s.retry = async (k) => { w.eval('_saveFails')[k].retry(); await tick(20); };
  s.reload = () => { w.eval('_savesInFlight=0;'); return w.loadTasksAPI(); };
  return { w, s };
}
const posts = (s, re) => s.calls.filter((c) => c.method === 'POST' && re.test(c.path)).map((c) => c.body);
const todo = (id, x) => Object.assign({ id, text: 'Call ' + id, done: false, priority: 'normal' }, x);
const V1 = '00000000000000A1', V2 = '00000000000000A2', V3 = '00000000000000A3';
// A server holding one task, with the real rules: a version must match, a repeated create returns the task.
function taskServer(row) {
  const S = { row, down: false, lose: false, n: 0 };
  const bump = () => { S.row.row_version = '00000000000001' + String(++S.n).padStart(2, '0'); };
  S.handle = (p, b, s, o) => {
    if (/^\/tasks\?/.test(p)) return [200, S.row ? [Object.assign({}, S.row)] : []];
    if (p !== '/tasks') return [200, {}];
    if (S.down) return 'down';
    let r;
    if (!b.id && S.row) r = [200, { id: S.row.id, existing: true, row_version: S.row.row_version, task: Object.assign({}, S.row) }];
    else if (b.id && (!b.expected_version || b.expected_version !== S.row.row_version)) r = [409, { error: 'changed' }];
    else {
      S.row = Object.assign(S.row || { id: 41 }, { task_text: b.text, done: !!b.done, due_date: b.due ? b.due + 'T00:00:00.000Z' : null, client_name: b.client, priority: b.priority, note: b.note, status: b.status }); bump();
      r = [b.id ? 200 : 201, { id: 41, row_version: S.row.row_version }];
    }
    if (S.lose) { S.lose = false; return 'down'; }
    return r;
  };
  S.coworker = (x) => { Object.assign(S.row, x); bump(); };
  return S;
}
const edit = (w, x) => { const td = w.getTodos(); Object.assign(td[0], x); w.saveTodos(td); return w.saveTaskAPI(w.getTodos()[0]); };

// ── tasks ───────────────────────────────────────────────────────
test('a failed edit of a task made on this page survives a reload as one row, and Retry sends that edit', async () => {
  const S = taskServer(null), { w, s } = app(S.handle);
  w.saveTodos([todo('td_1')]); await w.saveTaskAPI(w.getTodos()[0]);
  S.down = true; await assert.rejects(edit(w, { text: 'My edit' })); S.down = false;
  await s.reload();
  assert.deepStrictEqual(plain(w.getTodos()).map((t) => [t.id, t.dbId, t.text, t._unsaved]), [['41', 41, 'My edit', true]]);
  assert.deepStrictEqual(s.fails(), ['task:td_1']);
  await s.retry('task:td_1');
  assert.strictEqual(S.row.task_text, 'My edit'); assert.deepStrictEqual(s.fails(), []);
  assert.strictEqual(w.getTodos()[0]._unsaved, undefined, 'saved: the next load may replace it again');
  S.coworker({ task_text: 'Theirs' }); await s.reload();
  assert.strictEqual(w.getTodos()[0].text, 'Theirs');
});
test('Retry after a coworker changed the task is refused, and their version is shown', async () => {
  for (const reloadFirst of [true, false]) {
    const S = taskServer(null), { w, s } = app(S.handle);
    w.saveTodos([todo('td_1')]); await w.saveTaskAPI(w.getTodos()[0]);
    S.down = true; await assert.rejects(edit(w, { text: 'My edit' })); S.down = false;
    S.coworker({ task_text: 'Theirs', done: true }); if (reloadFirst) await s.reload();
    await s.retry('task:td_1'); w.eval('_savesInFlight=0'); await tick(20);
    assert.deepStrictEqual([S.row.task_text, S.row.done], ['Theirs', true], 'theirs was overwritten');
    assert.match(w.eval('_saveFails')['task:td_1'].text, /changed by someone else/); assert.strictEqual(w.eval('_saveFails')['task:td_1'].retry, null);
    await s.reload(); assert.deepStrictEqual(plain(w.getTodos()).map((t) => [t.text, t.done]), [['Theirs', true]]);
  }
});
test('a save started before a load renamed the task still marks it when it fails', async () => {
  const S = taskServer(null), { w, s } = app(S.handle);
  w.saveTodos([todo('td_1')]); const old = w.getTodos()[0]; await w.saveTaskAPI(old); await tick(); await s.reload(); delete old.dbId;
  assert.strictEqual(w.getTodos()[0].id, '41');
  S.down = true; await assert.rejects(w.saveTaskAPI(old)); await tick();
  assert.deepStrictEqual(plain(w.getTodos()).map((t) => [t.id, t._unsaved]), [['41', true]]);
});
test('Retry sends the task as it is now, and does not bring back one removed since', async () => {
  const S = taskServer({ id: 41, task_text: 'Old', row_version: V1 }), { w, s } = app(S.handle);
  await s.reload(); S.down = true;
  await assert.rejects(edit(w, { text: 'First' })); await assert.rejects(edit(w, { text: 'Second' })); S.down = false;
  await s.retry('task:41'); assert.strictEqual(S.row.task_text, 'Second');
  S.down = true; await assert.rejects(edit(w, { text: 'Third' })); S.down = false; S.row = null; w.saveTodos([]); s.calls.length = 0;
  await s.retry('task:41'); assert.strictEqual(posts(s, /tasks$/).length, 0); assert.deepStrictEqual(s.fails(), []);
});
test('a create whose answer was lost: your later edit goes on top, once, with one row left', async () => {
  const S = taskServer(null), { w, s } = app(S.handle);
  w.saveTodos([todo('td_1', { due: '2026-12-30' })]); S.lose = true;
  await assert.rejects(w.saveTaskAPI(w.getTodos()[0])); await s.reload();
  assert.strictEqual(w.getTodos().length, 2, 'the server’s copy came in beside ours');
  const td = w.getTodos(); td.find((t) => t.id === 'td_1').text = 'Newer'; w.saveTodos(td);
  await s.retry('task:td_1');
  assert.strictEqual(S.row.task_text, 'Newer'); assert.deepStrictEqual(plain(w.getTodos()).map((t) => [t.dbId, t.text]), [[41, 'Newer']]);
  // Nothing edited: the repeat finds it as sent, and there is nothing more to send.
  const T = taskServer(null), b = app(T.handle); b.w.saveTodos([todo('td_2', { due: '2026-12-30' })]); T.lose = true;
  await assert.rejects(b.w.saveTaskAPI(b.w.getTodos()[0])); b.s.calls.length = 0; await b.s.retry('task:td_2');
  assert.strictEqual(posts(b.s, /tasks$/).length, 1); assert.strictEqual(b.w.getTodos()[0].rowVersion, T.row.row_version);
});
test('a create whose answer was lost, then finished by a coworker, stays finished', async () => {
  const S = taskServer(null), { w, s } = app(S.handle);
  w.saveTodos([todo('td_1')]); S.lose = true; await assert.rejects(w.saveTaskAPI(w.getTodos()[0]));
  S.coworker({ done: true }); s.calls.length = 0; stub(w, 'loadTasksAPI', () => {});   // the reload may fail too
  await s.retry('task:td_1'); w.eval('_savesInFlight=0');
  assert.strictEqual(S.row.done, true, 'the retry reopened it'); assert.strictEqual(posts(s, /tasks$/).length, 1);
  assert.strictEqual(w.getTodos()[0].rowVersion, null, 'our text is never kept under their version');
  w.loadTasksAPI = real.loadTasksAPI; await s.reload(); assert.deepStrictEqual(plain(w.getTodos()).map((t) => [t.id, t.done]), [['41', true]]);
});

// ── staff ───────────────────────────────────────────────────────
test('Retry on a staff record sends it as it is now and clears its unsaved mark', async () => {
  const kinds = { caregiver: ['/caregivers', (w, r) => w.saveCaregiversLS({ a: r }), (w) => w.getCaregivers().a, (w) => w.saveCaregiverAPI('a', w.getCaregivers().a)],
    caseworker: ['/caseworkers', (w, r) => w.saveCaseworkersLS([r]), (w) => w.getCaseworkers()[0], (w) => w.saveCaseworkerAPI(w.getCaseworkers()[0])],
    supervisor: ['/supervisors', (w, r) => w.saveSupervisorsLS({ a: r }), (w) => w.getSupervisors().a, (w) => w.saveSupervisorAPI(w.getSupervisors().a)] };
  for (const [k, [url, put, get, save]] of Object.entries(kinds)) {
    let down = true; const { w, s } = app((p, b) => (p === url && b ? (down ? 'down' : [200, { id: 'a', row_version: V2 }]) : [200, []]));
    put(w, { id: 'a', name: 'Ann', phone: '1', _rowVersion: V1 });
    await assert.rejects(save(w)); await tick(); assert.strictEqual(get(w)._unsaved, true, k);
    put(w, Object.assign(get(w), { phone: '2' })); down = false; await s.retry(k + ':a');
    assert.strictEqual(posts(s, new RegExp(url + '$')).pop().phone, '2', k); assert.strictEqual(get(w)._unsaved, undefined, k); assert.deepStrictEqual(s.fails(), []);
  }
});
test('adding a staff record whose answer was lost: finished if it is still as sent, theirs if someone edited it', async () => {
  const run = async (change, mine) => {
    let row = null, lose = true, v = V1;
    const { w, s } = app((p, b) => {
      if (p !== '/caseworkers') return [200, {}];
      if (!b) return [200, row ? [Object.assign({ row_version_hex: v }, row)] : []];
      if (row && b.expected_version !== v) return [409, {}];
      row = Object.assign({}, row, b); delete row.expected_version; if (b.expected_version) v = V3; if (lose) { lose = false; return 'down'; } return [200, { id: 'cw1', row_version: v }];
    });
    w.saveCaseworkersLS([{ id: 'cw1', name: 'Bo', phone: '' }]);
    await assert.rejects(w.saveCaseworkerAPI(w.getCaseworkers()[0])); await tick();
    Object.assign(row, change); if (mine) { const c = w.getCaseworkers(); Object.assign(c[0], mine); w.saveCaseworkersLS(c); }
    await s.retry('caseworker:cw1'); return { row, w, s, cw: plain(w.getCaseworkers()[0]) };
  };
  let r = await run({}); assert.deepStrictEqual([r.cw._rowVersion, r.cw._unsaved, posts(r.s, /caseworkers$/).length], [V1, undefined, 2]);
  r = await run({}, { phone: '5' }); assert.deepStrictEqual([r.row.phone, r.cw._rowVersion], ['5', V3]);
  r = await run({ phone: '9' }); assert.strictEqual(r.row.phone, '9'); assert.strictEqual(r.cw._rowVersion, undefined); assert.match(r.w.eval('_saveFails')['caseworker:cw1'].text, /changed by someone else/);
});

// ── history ─────────────────────────────────────────────────────
const ann = (x) => Object.assign({ _name: 'Ann Lee', clientName: 'Ann Lee', _dbId: 7, clientStatus: 'inactive', invoices: [] }, x);
test('a DHS-1210 import is on the client’s and the caseworker’s history, without the numbers', async () => {
  const { w, s } = app((p) => (p === '/homecare-clients' ? [200, { id: 7, row_version: V2, audited: true }] : p === '/caseworkers' ? [200, { id: 'cw1', row_version: V2, audited: true }] : [200, {}]));
  w.saveClients({ c7: ann() }); w.saveCaseworkersLS([{ id: 'cw1', name: 'Bo Diaz', email: 'old@x.gov' }]);
  await w._applyDhsImport({ name: 'f.pdf' }, { hours: 62, minutes: 21, tasks: [], effectiveDate: '08/01/2026' }, { target: 'c7', link: true, match: { id: 'cw1', name: 'Bo Diaz' }, setActive: true, startDate: '2026-08-01',
    updates: [{ target: 'client', field: 'medicaidId', label: 'Client Medicaid ID', to: '1234567890' }, { target: 'caseworker', field: 'email', id: 'cw1', to: 'new@x.gov' }, { target: 'caseworker', field: 'phone', id: 'cw1', to: '5551212' }] });
  await tick();
  assert.deepStrictEqual(posts(s, /homecare-clients$/)[0].audit, ['Authorization imported from a DHS-1210 (effective 08/01/2026); caseworker set to Bo Diaz; Medicaid ID updated; set Active, service start 2026-08-01']);
  assert.deepStrictEqual(posts(s, /caseworkers$/)[0].audit, ['Caseworker email and phone updated from a DHS-1210 import']);
  assert.ok(!posts(s, /audit$/).some((b) => /imported|1234567890|new@x/.test(b.action)));
  // An older form, for a client who is already set up: only what happened.
  await w._applyDhsImport({ name: 'g.pdf' }, { hours: 50, minutes: 0, tasks: [], effectiveDate: '02/01/2026' }, { target: 'c7', setActive: true, startDate: '2026-08-01' });
  assert.deepStrictEqual(posts(s, /homecare-clients$/).pop().audit, ['Older authorization imported from a DHS-1210 (effective 02/01/2026)']);
});
test('an invoice status change is on the client’s history once, whichever server answers', async () => {
  for (const audited of [true, undefined]) {
    const { w, s } = app((p) => (/status$/.test(p) ? [200, { id: 70, row_version: V2, audited }] : [200, {}]));
    stub(w, 'isInvoiceAdmin', () => true); stub(w, 'saveProfileSP', async () => {});
    w.saveClients({ c7: ann({ invoices: [{ billingPeriod: '08/2026', status: 'submitted', dbId: 70, rowVersion: V1, data: {} }] }) });
    w.setInvoiceStatus('c7', '08/2026', 'paid'); await s.ok(); await tick();
    const mine = posts(s, /\/audit$/).filter((b) => b.client_id === 7).map((b) => b.action);
    assert.deepStrictEqual(mine, audited ? [] : ['Invoice 08/2026 changed from submitted to paid']);
    assert.strictEqual(plain(w.getAuditLog())[0].action, 'Invoice 08/2026 changed from submitted to paid');
  }
});
test('a bulk caregiver status change is on each caregiver’s history', async () => {
  const { w, s } = app((p) => [200, { id: 'x', row_version: V2, audited: true }]);
  w.saveCaregiversLS({ a: { name: 'A', status: 'active' }, b: { name: 'B', status: 'active' } }); w.eval('cgBulkSelected={a:true,b:true}');
  w.bulkSetCaregiverStatus('inactive'); await tick(50);
  assert.deepStrictEqual(posts(s, /caregivers$/).map((b) => [b.id, b.audit[0]]).sort(), [['a', 'Caregiver status changed to inactive (bulk action)'], ['b', 'Caregiver status changed to inactive (bulk action)']]);
});

// ── usage events ────────────────────────────────────────────────
test('usage events never say who did it', () => {
  const src = ['app.js', 'index.html'].map((f) => fs.readFileSync(path.join(__dirname, '..', f), 'utf8')).join('\n');
  assert.ok(!/_aiUser|setAuthenticatedUserContext/.test(src));
  const at = src.indexOf('function aiTrack'), sent = [];
  const fn = new Function('window', '_aiScrub', src.slice(at, src.indexOf('\n}', at) + 2) + '; return aiTrack;')({ appInsights: { trackEvent: (e) => sent.push(e) }, _aiUser: 'kim@x.com' }, (p) => p);
  fn('TabOpened', { tab: 'x' }); fn('Plain');
  assert.deepStrictEqual(sent, [{ name: 'TabOpened', properties: { tab: 'x' } }, { name: 'Plain', properties: {} }]);
});
