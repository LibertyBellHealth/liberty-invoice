'use strict';
// Release 7.10: the client page works on the open client's store key. With two clients of the same
// name, or a rename while a dialog is open, every tab acts on the person it was opened for. The
// duplicate-name block stays on; these tests put duplicates in directly.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const tick = (ms = 20) => new Promise((r) => setTimeout(r, ms));
const raw = (w) => JSON.parse(w._store.getItem('lhca_clients') || '{}');
let real = null;
function app() {
  const w = loadApp();
  if (!real) real = { fetch: w.fetch, showConfirm: w.showConfirm, showAlert: w.showAlert, saveProfileSP: w.saveProfileSP,
    addAuditEntry: w.addAuditEntry, navHome: w.navHome, showToast: w.showToast, logActivity: w.logActivity,
    navDetail: w.navDetail, renderSidebarClients: w.renderSidebarClients, updateStats: w.updateStats };
  Object.assign(w, real);
  resetStorage(w);
  w.eval("activeProfileName=null; _activeKey=null; _savesInFlight=0; spToken=null;");
  const s = { saves: [], audits: [], confirms: [], alerts: [], fetches: [] };
  w.saveProfileSP = (n, d) => { s.saves.push({ name: n, id: d._dbId, rec: JSON.parse(JSON.stringify(d)) }); return Promise.resolve(); };
  w.addAuditEntry = (n, a, id) => { s.audits.push({ name: n, action: a, id }); };
  w.showConfirm = (m, ok, o) => { s.confirms.push({ m: String(m), o }); s.ok = ok; };
  w.showAlert = (m) => { s.alerts.push(String(m)); };
  ['navHome', 'showToast', 'logActivity', 'renderSidebarClients', 'updateStats'].forEach((f) => { w[f] = () => {}; });
  return { w, s };
}
// Two Jane Does (ids 7 and 8) and a Bo, as the store would hold them.
function seedTwins(w, extra) {
  const base = { clientStatus: 'active', startDate: '2025-01-01', firstName: 'Jane', lastName: 'Doe', invoices: [],
    authorization: { hours: 10, minutes: 0, tasks: [] } };
  const c = {
    c7: Object.assign({ _name: 'Jane Doe', clientName: 'Jane Doe', _dbId: 7, city: 'Flint' }, base),
    c8: Object.assign({ _name: 'Jane Doe', clientName: 'Jane Doe', _dbId: 8, city: 'Lansing' }, base),
    c9: { _name: 'Bo Ray', clientName: 'Bo Ray', _dbId: 9, clientStatus: 'active', startDate: '2025-01-01', firstName: 'Bo', lastName: 'Ray', invoices: [] },
  };
  Object.keys(extra || {}).forEach((k) => Object.assign(c[k], extra[k]));
  w._store.setItem('lhca_clients', JSON.stringify(c));
  w._profilesCache = null;
}
const open = (w, key) => w.eval("activeProfileName=clientNameOf('" + key + "'); _activeKey='" + key + "';");
// Another browser renames a client: the store is rewritten, as a load would.
function renameElsewhere(w, key, name) {
  const c = raw(w); c[key]._name = name; c[key].clientName = name;
  w._store.setItem('lhca_clients', JSON.stringify(c)); w._profilesCache = null;
  w.saveClients(w.getClients());
}

test('the open twin is the one by key, not the first of that name', () => {
  const { w } = app(); seedTwins(w); open(w, 'c8');
  assert.strictEqual(w.curClient().city, 'Lansing');
  assert.strictEqual(w._curRef(), 'c8');
  assert.ok(w._isCurClient('c8') && !w._isCurClient('c7'));
});

test('a name set without its key takes that name\'s key', () => {
  const { w } = app(); seedTwins(w); open(w, 'c8');
  w.eval("activeProfileName='Bo Ray'");
  assert.strictEqual(w._curRef(), 'c9');
  assert.strictEqual(w.curClient()._dbId, 9);
});

test('removing the authorization acts on the twin that was open, and only on it', () => {
  const { w, s } = app(); seedTwins(w); open(w, 'c8');
  w._clearAuth(); s.ok();
  assert.strictEqual(raw(w).c8.authorization, null);
  assert.ok(raw(w).c7.authorization, 'the namesake keeps hers');
  assert.strictEqual(s.saves[0].id, 8);
  assert.deepStrictEqual([w._auditLines('c:c8').length, w._auditLines('c:c7').length], [1, 0]);
});

test('a rename while the remove dialog is open still removes it from the same person', () => {
  const { w, s } = app(); seedTwins(w); open(w, 'c8');
  w._clearAuth();
  renameElsewhere(w, 'c8', 'Jane Smith');
  s.ok();
  assert.strictEqual(raw(w).c8.authorization, null);
  assert.ok(raw(w).c7.authorization);
  assert.strictEqual(s.saves[0].name, 'Jane Smith', 'saved under the name it has now');
});

test('delete goes to the open client\'s id, even after a rename and with a namesake', async () => {
  const { w, s } = app(); seedTwins(w, { c8: { authorization: null } }); open(w, 'c8');
  w.fetch = (u, o) => { s.fetches.push({ u: String(u), m: o && o.method }); return Promise.resolve({ ok: true, status: 200, text: () => Promise.resolve('{}') }); };
  w.deleteClient();
  renameElsewhere(w, 'c8', 'Jane Smith');
  await s.ok(); await tick();
  const del = s.fetches.filter((f) => f.m === 'DELETE');
  assert.strictEqual(del.length, 1);
  assert.match(del[0].u, /\/homecare-clients\/8\?/);
  assert.deepStrictEqual(Object.keys(raw(w)).sort(), ['c7', 'c9']);
  assert.strictEqual(s.audits[0].id, 8);
});

test('a client deleted elsewhere while the dialog was open: nothing is deleted', async () => {
  const { w, s } = app(); seedTwins(w); open(w, 'c8');
  w.fetch = () => { throw new Error('no request expected'); };
  w.deleteClient();
  const c = raw(w); delete c.c8; w._store.setItem('lhca_clients', JSON.stringify(c)); w._profilesCache = null;
  await s.ok();
  assert.match(s.alerts.join(' '), /no longer in the list/);
  assert.ok(raw(w).c7);
});

test('archiving a twin archives that one only', async () => {
  const { w, s } = app(); seedTwins(w);
  w.archiveClient('c8'); await tick();
  assert.strictEqual(raw(w).c8.clientStatus, 'archived');
  assert.strictEqual(raw(w).c7.clientStatus, 'active');
  assert.deepStrictEqual([s.saves[0].id, s.audits[0].id], [8, 8]);
});

test('renaming the open twin renames it and its own tasks, not the namesake or hers', () => {
  const { w } = app(); seedTwins(w); open(w, 'c8');
  w.document.body.insertAdjacentHTML('beforeend',
    '<div id="infoGrid"></div><div id="detailName"></div><div id="detailMeta"></div><button id="saveInfoBtn"></button>');
  w.saveTodos([{ id: 't7', text: 'a', client: 'Jane Doe', recordType: 'client', recordId: 7, done: false },
               { id: 't8', text: 'b', client: 'Jane Doe', recordType: 'client', recordId: 8, done: false }]);
  w.saveTaskAPI = () => {};
  w.renderInfoPane();
  const ln = w.document.getElementById('ei-last'); ln.value = 'Doe-Smith'; ln.dispatchEvent(new w.Event('input', { bubbles: true }));
  w.saveClientInfo();
  assert.strictEqual(raw(w).c8._name, 'Jane Doe-Smith');
  assert.strictEqual(raw(w).c7._name, 'Jane Doe');
  const t = {}; w.getTodos().forEach((x) => { t[x.id] = x.client; });
  assert.deepStrictEqual(t, { t7: 'Jane Doe', t8: 'Jane Doe-Smith' });
  assert.strictEqual(w.eval('_activeKey'), 'c8');
});

test('card details are applied to the client the scan was for, after a rename', () => {
  const { w, s } = app(); seedTwins(w); open(w, 'c8');
  renameElsewhere(w, 'c8', 'Jane Smith');
  open(w, 'c9');
  w._applyCardFields({ zip: '48823' }, 'c8');
  assert.strictEqual(raw(w).c8.zip, '48823');
  assert.ok(!raw(w).c7.zip && !raw(w).c9.zip);
  assert.strictEqual(s.saves[0].id, 8);
});

test('posted carrier units land on the client by key', () => {
  const { w } = app(); seedTwins(w, { c7: { carrierAuth: { posted: {} } }, c8: { carrierAuth: { posted: {} } } });
  w._caQueueSave = () => Promise.resolve();
  w._carrierPostedChange('c8', '2026-12', 10, '4');
  assert.deepStrictEqual([raw(w).c8.carrierAuth.posted['2026-12'], raw(w).c7.carrierAuth.posted['2026-12']], [4, undefined]);
});

test('a task belongs to the twin whose id it carries', () => {
  const { w } = app(); seedTwins(w);
  const t = { client: 'Jane Doe', recordType: 'client', recordId: 8 };
  assert.ok(w._taskIsFor(t, 'c8') && !w._taskIsFor(t, 'c7'));
});

test('the name→id map is not used for a name two clients share', () => {
  const { w } = app();
  w._store.setItem('lhca_clients', JSON.stringify({ n1: { _name: 'Jane Doe' }, n2: { _name: 'Jane Doe' }, n3: { _name: 'Bo Ray' } }));
  w._store.setItem('lhca_id_map', JSON.stringify({ 'Jane Doe': 5, 'Bo Ray': 6 }));
  w._profilesCache = null;
  assert.strictEqual(w._clientIdFor('n2'), null);
  assert.strictEqual(w._clientIdFor('n3'), 6);
});

test('a history that arrives after another client was opened is not shown', async () => {
  const { w } = app(); seedTwins(w); open(w, 'c8');
  w.document.body.insertAdjacentHTML('beforeend', '<div id="dpane-audit"></div>');
  w.eval("spToken='t'");
  let release; const sent = [];
  w.fetch = (u, o) => { sent.push(JSON.parse(o.body)); return new Promise((r) => { release = () => r({ ok: true, json: () => Promise.resolve([{ action: 'Jane 8 history', who: 'x' }]) }); }); };
  w.renderAuditPane();
  assert.strictEqual(sent[0].client_id, 8);
  open(w, 'c9'); w.document.getElementById('dpane-audit').innerHTML = 'Bo';
  release(); await tick();
  assert.strictEqual(w.document.getElementById('dpane-audit').innerHTML, 'Bo');
});

test('a link to #/client/8 opens that twin', () => {
  const { w } = app(); seedTwins(w);
  let opened = null; w.navDetail = (name) => { opened = [name, w.eval('_activeKey')]; w.eval("activeProfileName='" + name + "'; _activeKey=getProfiles()[activeProfileName]._key;"); };
  w.openClient = (ref) => { opened = ['ref', ref]; };
  w.location.hash = '#/client/8'; w.routeFromHash();
  assert.deepStrictEqual(opened, ['ref', 'c8']);
});

test('a note is added to the open twin\'s id', async () => {
  const { w } = app(); seedTwins(w); open(w, 'c8');
  w.document.body.insertAdjacentHTML('beforeend', '<textarea id="clientNotesArea"></textarea><button id="clientNoteAddBtn"></button><div id="clientNotesList"></div>');
  w.document.getElementById('clientNotesArea').value = 'called her';
  const sent = [];
  w.fetch = (u, o) => { sent.push(JSON.parse(o.body)); return Promise.resolve({ ok: true, json: () => Promise.resolve({ id: 1, client_id: 8, body: 'called her' }) }); };
  await w.addClientNote();
  assert.strictEqual(sent[0].client_id, 8);
});

test('deleting either twin deletes that one, by its own id', async () => {
  for (const [key, other, id] of [['c7', 'c8', 7], ['c8', 'c7', 8]]) {
    const { w, s } = app(); seedTwins(w); open(w, key);
    w.fetch = (u, o) => { s.fetches.push({ u: String(u), m: o && o.method }); return Promise.resolve({ ok: true, status: 200, text: () => Promise.resolve('{}') }); };
    w.deleteClient(); await s.ok(); await tick();
    const del = s.fetches.filter((f) => f.m === 'DELETE');
    assert.match(del[0].u, new RegExp('/homecare-clients/' + id + '\\?'), key);
    assert.ok(raw(w)[other] && !raw(w)[key], key + ' gone, ' + other + ' kept');
  }
});

test('renaming onto a name another client has asks first, even a hidden twin\'s (7.15)', () => {
  const { w, s } = app(); seedTwins(w); open(w, 'c9');
  w.document.body.insertAdjacentHTML('beforeend',
    '<div id="infoGrid"></div><div id="detailName"></div><div id="detailMeta"></div><button id="saveInfoBtn"></button>');
  w.renderInfoPane();
  const set = (id, v) => { const el = w.document.getElementById(id); el.value = v; el.dispatchEvent(new w.Event('input', { bubbles: true })); };
  set('ei-first', 'jane'); set('ei-last', 'doe');
  let ask = null; const prev = w.showConfirm; w.showConfirm = (m, ok) => { ask = { m: String(m), ok }; };
  try { w.saveClientInfo(); } finally { w.showConfirm = prev; }
  assert.strictEqual((ask.m.match(/^• /gm) || []).length, 2, 'both namesakes listed: ' + ask.m);
  assert.strictEqual(raw(w).c9._name, 'Bo Ray');
  assert.strictEqual(s.saves.length, 0);
});

test('changing only the capitals of a client\'s own name is not "taken"', () => {
  const { w, s } = app(); seedTwins(w); open(w, 'c9');
  w.document.body.insertAdjacentHTML('beforeend',
    '<div id="infoGrid"></div><div id="detailName"></div><div id="detailMeta"></div><button id="saveInfoBtn"></button>');
  w.renderInfoPane();
  const el = w.document.getElementById('ei-last'); el.value = 'RAY'; el.dispatchEvent(new w.Event('input', { bubbles: true }));
  w.saveClientInfo();
  assert.deepStrictEqual([s.alerts.length, raw(w).c9._name], [0, 'Bo RAY']);
});

test('showing the SSN fetches the open twin\'s, never her namesake\'s', async () => {
  const { w } = app(); seedTwins(w, { c7: { ssnLast4: '1111' }, c8: { ssnLast4: '2222' } }); open(w, 'c8');
  w.document.body.insertAdjacentHTML('beforeend',
    '<div id="infoGrid"></div><div id="detailName"></div><div id="detailMeta"></div><button id="saveInfoBtn"></button>');
  w.renderInfoPane();
  const urls = [];
  w.fetch = (u) => { urls.push(String(u)); return Promise.resolve({ ok: true, json: () => Promise.resolve({ ssn: '222-22-2222' }) }); };
  const inp = w.document.getElementById('ei-ssn');
  assert.match(inp.getAttribute('onfocus'), /'c8'/);
  w._revealClientSsnField(inp, 'c8'); await tick();
  assert.deepStrictEqual(urls.map((u) => u.replace(/^.*\/homecare-clients\//, '')), ['8/ssn']);
});
