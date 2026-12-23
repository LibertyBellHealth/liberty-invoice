'use strict';
// Release 7.14: the app no longer has a name-keyed client view or a name→id map. A name finds a client
// only when exactly one client has it; everything else goes by store key and id. The end-to-end tests
// load two clients with the same name from a simulated server and take them through opening, renaming,
// editing, invoicing, tasks, backup and restore. The duplicate-name block stays on until 7.15; these
// tests put duplicates in directly.
const { test, afterEach } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const restore = [];
function stub(w, name, fn) { restore.push([w, name, w[name]]); w[name] = fn; }
afterEach(() => { while (restore.length) { const [w, n, f] = restore.pop(); w[n] = f; } });
const tick = (ms = 30) => new Promise((r) => setTimeout(r, ms));
const raw = (w) => JSON.parse(w._store.getItem('lhca_clients') || '{}');
const eq = (a, b) => assert.deepStrictEqual(JSON.parse(JSON.stringify(a)), b);
const res = (body, status) => ({ ok: (status || 200) < 400, status: status || 200,
  json: () => Promise.resolve(body), text: () => Promise.resolve(JSON.stringify(body)) });

function fresh() {
  const w = loadApp(); resetStorage(w);
  w.eval("activeProfileName=null; _activeKey=null; _savesInFlight=0;");
  stub(w, 'showAlert', () => {}); stub(w, 'showToast', () => {}); stub(w, 'logActivity', () => {});
  stub(w, 'addAuditEntry', () => {}); stub(w, 'saveTaskAPI', () => {});
  return w;
}
const store = (w, c) => { w._store.setItem('lhca_clients', JSON.stringify(c)); w._clientCacheOk = null; };
const twins = () => ({
  c7: { _name: 'Jane Doe', clientName: 'Jane Doe', _dbId: 7, medicaidId: '1111', invoices: [] },
  c8: { _name: 'Jane Doe', clientName: 'Jane Doe', _dbId: 8, medicaidId: '2222', invoices: [] },
  c9: { _name: 'Bo Ray', clientName: 'Bo Ray', _dbId: 9, medicaidId: '3333', invoices: [] },
});

// ── No name view, no id map ─────────────────────────────────────────────────────────────────────
test('the app itself defines no name view and no id map', () => {
  const src = require('fs').readFileSync(require('path').join(__dirname, '..', 'app.js'), 'utf8');
  assert.ok(!/function getProfiles\(|function saveProfilesLS\(|function getIdMap\(/.test(src));
  assert.ok(!/getProfiles\(|saveProfilesLS\(|getIdMap\(/.test(src), 'nothing in the app calls them');
  assert.ok(!/setItem\('lhca_id_map'/.test(src), 'nothing writes the id map');
});

test('a shared name finds no client; a key or a name one client has does', () => {
  const w = fresh(); store(w, twins());
  eq([w._recOf('Jane Doe'), w._clientIdFor('Jane Doe'), w._clientKeyFor('Jane Doe'), w._clientRef('Jane Doe')], [null, null, null, 'Jane Doe']);
  eq([w._recOf('c8').medicaidId, w._clientIdFor('c8'), w._clientKeyFor('Bo Ray'), w._clientIdFor('Bo Ray')], ['2222', 8, 'c9', 9]);
  assert.strictEqual(w._nameNow('Jane Doe'), 'Jane Doe', 'the name is still in the list');
  w._setActiveClient('Jane Doe');
  eq([w.eval('_activeKey'), w.curClient()], [null, null]);
  w._setActiveClient('c8');
  eq([w.eval('_activeKey'), w.curClient().medicaidId], ['c8', '2222']);
});

test('a store write never gives an open client with no key the key of one of two namesakes', () => {
  const w = fresh(); store(w, twins());
  w.eval("activeProfileName='Jane Doe'; _activeKey=null;");
  w.saveClients(w.getClients());
  assert.strictEqual(w.eval('_activeKey'), null);
  w.eval("activeProfileName='Bo Ray'; _activeKey=null;");
  w.saveClients(w.getClients());
  assert.strictEqual(w.eval('_activeKey'), 'c9');
});

// ── The old id map is folded into the records once ─────────────────────────────────────────────
test('an older browser\'s id map gives its ids to the records once, then is gone', () => {
  const w = fresh();
  store(w, { nA: { _name: 'Ann', clientName: 'Ann' }, nB: { _name: 'Jane Doe', clientName: 'Jane Doe' }, nC: { _name: 'Jane Doe', clientName: 'Jane Doe' },
    nD: { _name: 'Dee', clientName: 'Dee' }, c9: { _name: 'Bo Ray', clientName: 'Bo Ray', _dbId: 9 } });
  w._store.setItem('lhca_id_map', JSON.stringify({ Ann: 5, 'Jane Doe': 6, Dee: 9, 'Bo Ray': 44, Gone: 12 }));
  w._clientCacheOk = null;
  const c = w.getClients();
  eq([c.nA._dbId, c.nB._dbId == null, c.nC._dbId == null, c.nD._dbId == null, c.c9._dbId], [5, true, true, true, 9]);
  assert.strictEqual(w._store.getItem('lhca_id_map'), null);
  assert.strictEqual(raw(w).nA._dbId, 5, 'written to the store, not just memory');
});

// ── End to end, against a simulated server ─────────────────────────────────────────────────────
function server(w) {
  const db = {
    clients: {
      7: { id: 7, client_name: 'Jane Doe', medicaid_id: '1111', city: 'Alma', client_status: 'active', row_version_hex: '01', invoices: [] },
      8: { id: 8, client_name: 'Jane Doe', medicaid_id: '2222', city: 'Bath', client_status: 'active', row_version_hex: '01', invoices: [] },
      9: { id: 9, client_name: 'Bo Ray', medicaid_id: '3333', city: 'Caro', client_status: 'active', row_version_hex: '01', invoices: [] },
    },
    posts: [], nextInv: 500,
  };
  stub(w, 'fetch', (url, o) => {
    url = String(url); const method = (o && o.method) || 'GET';
    const body = o && o.body ? JSON.parse(o.body) : null;
    if (body) db.posts.push({ url: url.replace(/^.*\/api/, ''), method, body });
    if (/homecare-clients-with-invoices$/.test(url)) return Promise.resolve(res(Object.values(db.clients).map((c) => JSON.parse(JSON.stringify(c)))));
    if (/\/homecare-clients\/restore$/.test(url)) return Promise.resolve(res({ id: body.client.id || 99 }));
    if (/\/homecare-clients$/.test(url) && method === 'POST') {
      const c = db.clients[body.id]; if (!c) return Promise.resolve(res({ error: 'gone' }, 404));
      Object.assign(c, { client_name: body.client_name, city: body.city, medicaid_id: body.medicaid_id });
      c.row_version_hex = '0' + (parseInt(c.row_version_hex, 16) + 1);
      return Promise.resolve(res({ id: c.id, row_version: c.row_version_hex }));
    }
    if (/\/invoices$/.test(url) && method === 'POST') {
      const c = db.clients[body.homecare_client_id]; const id = body.id || db.nextInv++;
      c.invoices.push({ id, billing_period: body.billing_period, status: body.status, invoice_data: body.invoice_data, saved_at: new Date().toISOString(), row_version_hex: 'aa' });
      return Promise.resolve(res({ id, row_version: 'aa' }));
    }
    if (method === 'PATCH') return Promise.resolve(res({ id: 80, row_version: 'ab' }));
    return Promise.resolve(res(method === 'GET' ? [] : {}));
  });
  return db;
}
const load = async (w) => { await w.loadProfilesAPI(); await tick(60); };
const keyOf = (w, mid) => Object.keys(w.getClients()).find((k) => w.getClients()[k].medicaidId === mid);

test('two clients with one name load as two, each with its own id and details', async () => {
  const w = fresh(); server(w);
  await load(w);
  eq(Object.keys(raw(w)).sort(), ['c7', 'c8', 'c9']);
  eq(['c7', 'c8'].map((k) => w.clientNameOf(k) + ':' + w.getClients()[k].city), ['Jane Doe:Alma', 'Jane Doe:Bath']);
});

test('end to end: rename one twin while the other is open, then edit, invoice, task, back up and restore', async () => {
  const w = fresh(); const db = server(w);
  await load(w);
  // Staff opens the second Jane Doe.
  w._setActiveClient('c8');
  // Someone else renames the first Jane Doe; this browser reloads.
  db.clients[7].client_name = 'Jane A Doe'; db.clients[7].row_version_hex = '05';
  await load(w);
  eq([w.eval('activeProfileName'), w.eval('_activeKey'), w.curClient().medicaidId], ['Jane Doe', 'c8', '2222']);
  // Edit the open client and save: it goes to id 8 only.
  w.curClient().city = 'Bay City';
  await w._saveClientRef(w._curRef(), true);
  eq([db.clients[8].city, db.clients[7].city, db.clients[7].client_name], ['Bay City', 'Alma', 'Jane A Doe']);
  // An invoice for the open client lands on id 8.
  const rec = w.curClient();
  rec.invoices.unshift({ billingPeriod: '11/2026', status: 'draft', savedAt: 'x', data: { svcHH: '10' } });
  w.saveClients(w.getClients());
  await w.syncNewInvoices(w._nameNow('c8'), w.getClients().c8);
  eq([db.clients[8].invoices.length, db.clients[7].invoices.length], [1, 0]);
  // A task for the open client carries id 8 and follows its rename.
  const t = Object.assign({ id: 't1', text: 'Call' }, w._taskClientFields(w._curRef()));
  w.saveTodos([t]);
  db.clients[8].client_name = 'Jane B Doe';
  await load(w);
  eq([w.getTodos()[0].client, w.getTodos()[0].recordId, w._taskIsFor(w.getTodos()[0], 'c8'), w._taskIsFor(w.getTodos()[0], 'c7')], ['Jane B Doe', '8', true, false]);
  eq([w.eval('activeProfileName'), w.eval('_activeKey')], ['Jane B Doe', 'c8']);
  // Back up, wipe this browser, restore: each client goes back by its own id and name.
  const file = JSON.stringify(w._buildBackupPayload(false));
  resetStorage(w); w.eval("activeProfileName=null; _activeKey=null;");
  stub(w, 'showConfirm', (m, ok) => { if (/already here/.test(m)) ok(); });
  stub(w, '_restoreClientNotes', () => Promise.resolve()); stub(w, '_pushSettings', () => Promise.resolve());
  stub(w, 'loadProfilesAPI', () => {});
  w._importProfilesRaw(file, { target: { value: 'x' } });
  await tick(100);
  eq(db.posts.filter((p) => /restore$/.test(p.url)).map((p) => p.body.client.id + ':' + p.body.client.client_name).sort(),
    ['7:Jane A Doe', '8:Jane B Doe', '9:Bo Ray']);
});

test('two employees: one renames a twin, the other saves the other twin, and nothing crosses over', async () => {
  const a = fresh(); const db = server(a);
  await load(a);
  a._setActiveClient('c7');
  a.curClient().city = 'Owosso';
  // Before this save lands, the server renames id 8 to the name id 7 had.
  db.clients[8].client_name = 'Jane Doe';
  await a._saveClientRef(a._curRef(), true);
  eq([db.clients[7].city, db.clients[8].city], ['Owosso', 'Bath']);
  eq(db.posts.filter((p) => /homecare-clients$/.test(p.url)).map((p) => p.body.id), [7]);
});

test('an invoice status change on one twin from the all-invoices list leaves the other alone', async () => {
  const w = fresh(); const db = server(w);
  db.clients[7].invoices.push({ id: 70, billing_period: '11/2026', status: 'draft', invoice_data: '{}', row_version_hex: 'a1' });
  db.clients[8].invoices.push({ id: 80, billing_period: '11/2026', status: 'draft', invoice_data: '{}', row_version_hex: 'a2' });
  await load(w);
  let ok; stub(w, 'showConfirm', (m, fn) => { ok = fn; });
  w.setInvoiceStatus(keyOf(w, '2222'), '11/2026', 'paid', null);
  ok(); await tick(80);
  const st = (k) => w.getClients()[k].invoices[0].status;
  eq([st('c8'), st('c7')], ['paid', 'draft']);
  eq(db.posts.filter((p) => p.method !== 'GET').map((p) => p.method + p.url), ['PATCH/invoices/80/status']);
});

test('a rename elsewhere is reported for the open client, never for its namesake', async () => {
  const w = fresh(); const db = server(w);
  const toasts = []; stub(w, 'showToast', (m) => toasts.push(String(m)));
  await load(w);
  w._setActiveClient('c8');
  db.clients[7].client_name = 'Jane A Doe';
  await load(w);
  eq([toasts.filter((m) => /renamed/.test(m)), w.eval('_activeKey')], [[], 'c8']);
  db.clients[8].client_name = 'Jane B Doe';
  await load(w);
  eq([toasts.filter((m) => /renamed/.test(m)), w.eval('activeProfileName')], [['“Jane Doe” was renamed to “Jane B Doe” by someone else.'], 'Jane B Doe']);
});

test('a new client whose name another client already has is opened and saved as itself', () => {
  const w = fresh(); store(w, twins());
  ['nc-caregiver-val', 'nc-carrier', 'nc-cemail', 'nc-city', 'nc-county', 'nc-dl', 'nc-dob', 'nc-gender', 'nc-hphone', 'nc-lang',
    'nc-medicaid', 'nc-medicare', 'nc-member', 'nc-phone', 'nc-program', 'nc-rate', 'nc-ssn', 'nc-start-date', 'nc-state', 'nc-status',
    'nc-street', 'nc-worker-search', 'nc-worker-val', 'nc-zip'].forEach((id) => {
    if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend', '<input id="' + id + '">');
  });
  if (!w.document.getElementById('nc-live-in')) w.document.body.insertAdjacentHTML('beforeend', '<input type="checkbox" id="nc-live-in"><input type="file" id="nc-auth-file">');
  w.document.getElementById('nc-medicaid').value = '4444';
  w.document.getElementById('nc-status').value = 'inactive';
  const saved = []; stub(w, 'saveProfileSP', (n, d) => { saved.push(n + ':' + d.medicaidId); return Promise.resolve(); });
  let opened = null; stub(w, 'navDetail', (ref) => { opened = ref; });
  w._doCreateClient('Bo Ray', 'Bo', '', 'Ray', '');   // the name check (until 7.15) is in createClient, not here
  const nk = Object.keys(w.getClients()).find((k) => w.getClients()[k].medicaidId === '4444');
  eq([saved, opened, w.clientNameOf(nk), w.getClients().c9.medicaidId], [['Bo Ray:4444'], nk, 'Bo Ray', '3333']);
});

// ── Review fixes ───────────────────────────────────────────────────────────────────────────────
test('the open client deleted elsewhere: the page closes and never turns into the namesake', async () => {
  const w = fresh(); const db = server(w);
  const toasts = []; stub(w, 'showToast', (m) => toasts.push(String(m)));
  let home = 0; stub(w, 'navHome', () => { home++; });
  await load(w);
  w._setActiveClient('c7');
  delete db.clients[7];
  await load(w);
  eq([w.curClient(), w.eval('_activeKey'), w.eval('activeProfileName'), home], [null, null, null, 1]);
  assert.ok(toasts.some((m) => /deleted by someone else/.test(m)));
  // Even if the name were left set, a page with a key is never handed to the namesake.
  w.eval("activeProfileName='Jane Doe'; _activeKey='c7';");
  eq([w.curClient(), w._curRef()], [null, 'c7']);
});

test('restoring a deleted client never takes over another person\'s row with the same name', async () => {
  const w = fresh();
  store(w, { c5: { _name: 'John Smith', clientName: 'John Smith', _dbId: 5, medicaidId: '1111', dob: '1950-01-01',
    invoices: [{ billingPeriod: '11/2026', status: 'draft', savedAt: 'x', data: {} }] } });
  const invPosts = [];
  stub(w, '_askAboutDeletedClient', () => Promise.resolve(true));
  const posts = [];
  stub(w, 'fetch', (url, o) => {
    const m = (o && o.method) || 'GET';
    if (m === 'POST' && /\/invoices$/.test(url)) { invPosts.push(JSON.parse(o.body).homecare_client_id); return Promise.resolve(res({ id: 600, row_version: 'r' })); }
    if (m === 'POST') { const b = JSON.parse(o.body); posts.push(b.id || 'new');
      return Promise.resolve(b.id ? res({}, 404) : res({ id: 12, row_version: 'r' })); }
    return Promise.resolve(res([{ id: 9, client_name: 'John Smith', medicaid_id: '9999', dob: '1980-05-05', row_version_hex: 'x' }]));
  });
  await Promise.resolve(w.saveProfileSP('John Smith', w.getClients().c5, true)).catch(() => {});
  await tick(30);
  eq([posts, w.getClients().c5._dbId, invPosts], [[5, 'new'], 12, [12]]);
});

test('invoice captures run one at a time, so one cannot capture the invoice another put in the form', async () => {
  const w = fresh();
  const log = [];
  let form = null;
  stub(w, 'loadInvoiceForCapture', async (ref) => { form = ref; log.push('load ' + ref); await tick(20); });
  stub(w, 'captureInvoicePDF', async () => { log.push('capture ' + form); return form; });
  const [a, b] = await Promise.all([w._captureInvoiceFor('c7', {}, '11/2026'), w._captureInvoiceFor('c8', {}, '11/2026')]);
  eq([a, b, log], ['c7', 'c8', ['load c7', 'capture c7', 'load c8', 'capture c8']]);
});

test('Email Worker sends nothing if the invoice on screen changed while it was saving', async () => {
  const w = fresh(); store(w, twins());
  ['clientName', 'billingPeriod', 'worker'].forEach((id) => {
    if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend', '<input id="' + id + '">');
  });
  w.document.getElementById('clientName').value = 'Jane Doe';
  w.document.getElementById('billingPeriod').value = '11/2026';
  w.getClients().c7.clientStatus = 'active'; w.getClients().c7.caseworkerId = 'cw1'; w.saveClients(w.getClients());
  w.saveCaseworkersLS([{ id: 'cw1', name: 'Casey', email: 'cw@example.com' }]);
  w._setActiveClient('c7');
  let screen = { svcHH: '10', medicaidId: '1111' };
  stub(w, 'captureFullInvoice', () => JSON.parse(JSON.stringify(screen)));
  stub(w, 'validateInvoiceForSend', () => []);
  let pdfs = 0; stub(w, 'captureInvoicePDF', async () => { pdfs++; return 'B64'; });
  let mails = 0; stub(w, 'sendMailGraph', async () => { mails++; return { ok: true }; });
  const alerts = []; stub(w, 'showAlert', (m) => alerts.push(String(m)));
  w.eval("spToken='t'");
  stub(w, 'saveProfileSP', async () => { screen = { svcHH: '99', medicaidId: '1111' }; const c = w.getClients(); c.c7.invoices.forEach((i) => { i.dbId = 1; }); w.saveClients(c); });
  await w.sendEmail().catch(() => {});
  w.eval("spToken=null");
  eq([pdfs, mails], [0, 0]);
  assert.ok(alerts.some((m) => /changed while it was being saved/.test(m)), alerts.join(' | '));
});

test('a task linked to a client not loaded here keeps its id: never relinked to the namesake', () => {
  const w = fresh(); store(w, { c3: { _name: 'Mary Jones', clientName: 'Mary Jones', _dbId: 3 } });
  const t = { id: 't', text: 'x', client: 'Mary Jones', recordType: 'client', recordId: '12' };
  eq([w._linkTaskClient(t), t.recordId, w._taskKey(t)], [false, '12', null]);
  // The edit modal keeps that link when another field is changed.
  eq(w._taskClientFields('#12#Mary Jones'), { client: 'Mary Jones', recordType: 'client', recordId: '12' });
});

test('the edit modal does not preselect a namesake for a task linked to an absent id', () => {
  const w = fresh(); store(w, { c3: { _name: 'Mary Jones', clientName: 'Mary Jones', _dbId: 3 } });
  const html = require('fs').readFileSync(require('path').join(__dirname, '..', 'index.html'), 'utf8');
  if (!w.document.getElementById('taskEditModal')) {
    const a = html.indexOf('<div class="modal-overlay" id="taskEditModal"'); const b = html.indexOf('id="promptModal"', a);
    w.document.body.insertAdjacentHTML('beforeend', html.slice(a, html.lastIndexOf('<div', b)));
  }
  w.saveTodos([{ id: 't9', text: 'Call', client: 'Mary Jones', recordType: 'client', recordId: '12' }]);
  w.editTodoTask('t9');
  const sel = w.document.getElementById('taskEditClient') || w.document.querySelector('#taskEditModal select');
  const v = [...sel.querySelectorAll('select option, option')].find((o) => o.selected);
  assert.strictEqual(v && v.value, '#12#Mary Jones');
});

test('a DHS-1210 import goes to the client open when it started, not when the read finished', async () => {
  const w = fresh(); store(w, twins());
  w._setActiveClient('c7');
  let finish; stub(w, 'readDHS1210File', () => new Promise((r) => { finish = r; }));
  let shown = null; stub(w, 'showDhsReview', (f, res, target) => { shown = target; });
  w.handleDhsImport({ files: [{ name: 'a.pdf', type: 'application/pdf' }] });
  w._setActiveClient('c8');
  finish({}); await tick(5);
  assert.strictEqual(shown, 'c7');
});

test('the history tab never searches the server by name for a client with no id', () => {
  const w = fresh(); store(w, { nA: { _name: 'John Smith', clientName: 'John Smith' } });
  if (!w.document.getElementById('dpane-audit')) w.document.body.insertAdjacentHTML('beforeend', '<div id="dpane-audit"></div>');
  w._setActiveClient('nA'); w.eval("spToken='t'");
  let called = 0; stub(w, 'fetch', () => { called++; return Promise.resolve(res([])); });
  w.renderAuditPane(); w.eval('spToken=null');
  assert.strictEqual(called, 0);
});

test('automatic tasks for two same-name clients with no id yet are kept apart', () => {
  const w = fresh();
  const cl = { nA: { _name: 'Al Bo', clientName: 'Al Bo', clientStatus: 'active' }, nB: { _name: 'Al Bo', clientName: 'Al Bo', clientStatus: 'active' } };
  store(w, cl);
  const plan = w.autoTaskPlan(w.getClients(), {}, [], [], '2026-12-21');
  const keys = plan.create.map((t) => t.sourceKey).filter((k) => /^noauth:/.test(k)).sort();
  eq(keys, ['noauth:nA', 'noauth:nB']);
});

test('the activity feed links only a whole client name', () => {
  const w = fresh(); store(w, { c1: { _name: 'Ann Lee', clientName: 'Ann Lee', _dbId: 1 } });
  w._store.setItem('lhca_activity', JSON.stringify([{ type: 'invoice', text: 'Invoice saved for Ann Leeds', ts: 'x' },
    { type: 'invoice', text: 'Invoice saved for Ann Lee', ts: 'x' }]));
  w.renderActivityFeed();
  const items = [...w.document.querySelectorAll('#activityList .af-item')];
  eq(items.map((i) => i.textContent.includes('→')), [false, true]);
});
