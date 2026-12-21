'use strict';
// Release 7.8 (foundation): clients are kept and loaded by store key / database id. Two clients with the
// same name both survive a load and a save, even while most screens still read the name view, which shows
// only one of them. The duplicate-name block stays on; these tests put duplicates in directly.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const ok = (b) => Promise.resolve({ ok: true, status: 200, json: () => Promise.resolve(b) });
const settle = () => new Promise((r) => setTimeout(r, 30));
const plain = (o) => JSON.parse(JSON.stringify(o));
const raw = (w) => JSON.parse(w._store.getItem('lhca_clients') || '{}');
let realFetch = null;
function app() {
  const w = loadApp();
  realFetch = realFetch || w.fetch; w.fetch = realFetch;
  resetStorage(w);
  w.eval("activeProfileName=null; _activeKey=null; _savesInFlight=0;");
  return w;
}
// Two Jane Does (ids 7 and 8) and a Bo, as the store would hold them.
function seedTwins(w) {
  w._store.setItem('lhca_clients', JSON.stringify({
    c7: { _name: 'Jane Doe', clientName: 'Jane Doe', _dbId: 7, city: 'Flint' },
    c8: { _name: 'Jane Doe', clientName: 'Jane Doe', _dbId: 8, city: 'Lansing' },
    c9: { _name: 'Bo Ray', clientName: 'Bo Ray', _dbId: 9 },
  }));
  w._profilesCache = null;
}
const row = (id, name, extra) => Object.assign({ id, client_name: name, client_status: 'active', invoices: [] }, extra || {});

test('getClients has every client, including two with one name; the name view shows one', () => {
  const w = app(); seedTwins(w);
  assert.deepStrictEqual(plain(Object.keys(w.getClients())), ['c7', 'c8', 'c9']);
  assert.strictEqual(w.clientNameOf('c8'), 'Jane Doe');
  assert.deepStrictEqual(plain(Object.keys(w.getProfiles())), ['Jane Doe', 'Bo Ray']);
});

test('both views share the record objects, so an edit through either is the same edit', () => {
  const w = app(); seedTwins(w);
  w.getClients().c9.city = 'Detroit';
  assert.strictEqual(w.getProfiles()['Bo Ray'].city, 'Detroit');
  w.saveProfilesLS(w.getProfiles());
  assert.strictEqual(raw(w).c9.city, 'Detroit');
});

test('saving the name view never drops the twin it could not show', () => {
  const w = app(); seedTwins(w);
  const p = w.getProfiles(); p['Bo Ray'].city = 'Troy'; w.saveProfilesLS(p);
  assert.deepStrictEqual(plain(Object.keys(raw(w)).sort()), ['c7', 'c8', 'c9']);
  assert.strictEqual(raw(w).c8.city, 'Lansing');
});

test('removing a client from the name view still removes it', () => {
  const w = app(); seedTwins(w);
  const p = w.getProfiles(); delete p['Bo Ray']; w.saveProfilesLS(p);
  assert.deepStrictEqual(plain(Object.keys(raw(w)).sort()), ['c7', 'c8']);
});

test('saveClients keeps keys and names, renames by _name, and keeps the SSN in memory only', () => {
  const w = app(); seedTwins(w);
  const c = w.getClients(); c.c8._name = 'Jane Doe-Smith'; c.c7.ssn = '111-22-3333';
  w.saveClients(c);
  assert.strictEqual(raw(w).c8._name, 'Jane Doe-Smith');
  assert.strictEqual(raw(w).c7._name, 'Jane Doe');
  assert.ok(!/111-22-3333/.test(w._store.getItem('lhca_clients')));
  assert.strictEqual(w.getClients().c7.ssn, '111-22-3333');
  assert.deepStrictEqual(plain(Object.keys(w.getProfiles()).sort()), ['Bo Ray', 'Jane Doe', 'Jane Doe-Smith']);
});

test('the load merge matches by id: two server clients with one name stay two', () => {
  const w = app();
  const out = w._mergeClientsLoad(
    { c7: { _name: 'Jane Doe', clientName: 'Jane Doe', _dbId: 7 }, c8: { _name: 'Jane Doe', clientName: 'Jane Doe', _dbId: 8 } }, {}, {});
  assert.deepStrictEqual(plain(Object.keys(out)).sort(), ['c7', 'c8']);
});

test('the load merge: a client renamed elsewhere keeps its key and is reported', () => {
  const w = app();
  const renames = {};
  const out = w._mergeClientsLoad({ c7: { _name: 'Jane Roe', clientName: 'Jane Roe', _dbId: 7 } },
    { nabc: { clientName: 'Jane Doe', _dbId: 7 } }, renames, { nabc: 'Jane Doe' });
  assert.deepStrictEqual(plain(Object.keys(out)), ['nabc']);
  assert.strictEqual(out.nabc._name, 'Jane Roe');
  assert.deepStrictEqual(plain(renames), { 'Jane Doe': 'Jane Roe' });
});

test('the load merge: an unsaved edit is kept, a clean client takes the server copy', () => {
  const w = app();
  const out = w._mergeClientsLoad(
    { c7: { _name: 'A', clientName: 'A', _dbId: 7, city: 'server' }, c9: { _name: 'B', clientName: 'B', _dbId: 9, city: 'server' } },
    { c7: { clientName: 'A', _dbId: 7, city: 'mine', _unsaved: true }, c9: { clientName: 'B', _dbId: 9, city: 'old' } },
    {}, { c7: 'A', c9: 'B' });
  assert.strictEqual(out.c7.city, 'mine');
  assert.strictEqual(out.c9.city, 'server');
});

test('the load merge: deleted elsewhere is dropped, a new local client is kept, a new server client arrives', () => {
  const w = app();
  const out = w._mergeClientsLoad({ c5: { _name: 'New', clientName: 'New', _dbId: 5 } },
    { c4: { clientName: 'Gone', _dbId: 4 }, nq: { clientName: 'Not saved yet' } }, {}, { c4: 'Gone', nq: 'Not saved yet' });
  assert.deepStrictEqual(plain(Object.keys(out)).sort(), ['c5', 'nq']);
});

test('the load merge: a twin taking the old name does not take the renamed client\'s place', () => {
  const w = app();
  // Locally: 7 is "Ann". On the server: 7 is now "Ann Lee" and 9 has become "Ann".
  const renames = {};
  const out = w._mergeClientsLoad(
    { c7: { _name: 'Ann Lee', clientName: 'Ann Lee', _dbId: 7 }, c9: { _name: 'Ann', clientName: 'Ann', _dbId: 9 } },
    { c7: { clientName: 'Ann', _dbId: 7, city: 'mine', _unsaved: true }, c9: { clientName: 'Bo', _dbId: 9 } },
    renames, { c7: 'Ann', c9: 'Bo' });
  assert.strictEqual(out.c7._name, 'Ann Lee');
  assert.strictEqual(out.c7.city, 'mine', 'the unsaved edit stays with client 7');
  assert.strictEqual(out.c9._name, 'Ann');
});

test('a full load with two same-name clients keeps both, each under its id', async () => {
  const w = app();
  w.eval('spToken = "tok";');
  w.fetch = (url) => /homecare-clients-with-invoices/.test(String(url))
    ? ok([row(7, 'Jane Doe', { city: 'Flint' }), row(8, 'Jane Doe', { city: 'Lansing' })]) : ok([]);
  await w.loadProfilesAPI(); await settle();
  const c = w.getClients();
  assert.deepStrictEqual(plain(Object.keys(c)).sort(), ['c7', 'c8']);
  assert.deepStrictEqual(plain([c.c7.city, c.c8.city]), ['Flint', 'Lansing']);
  // and a second load changes nothing
  await w.loadProfilesAPI(); await settle();
  assert.deepStrictEqual(plain(Object.keys(w.getClients())).sort(), ['c7', 'c8']);
});

test('the id map takes ids from the records over a stale stored map', () => {
  const w = app(); seedTwins(w);
  w._store.setItem('lhca_id_map', JSON.stringify({ 'Bo Ray': 99 }));
  assert.strictEqual(w.getIdMap()['Bo Ray'], 9);
});

test('the open page follows its key, even when a rename and a takeover of the old name arrive together', () => {
  const w = app(); seedTwins(w);
  w.eval("activeProfileName='Bo Ray'; _activeKey='c9'");
  const c = w.getClients(); c.c9._name = 'Bo Ray-Kent'; c.c7._name = 'Bo Ray';
  w.saveClients(c);
  assert.strictEqual(w.eval('activeProfileName'), 'Bo Ray-Kent');
  assert.strictEqual(w.eval('_activeKey'), 'c9');
});

test('with no key yet, the open page adopts the key of its name', () => {
  const w = app(); seedTwins(w);
  w.eval("activeProfileName='Bo Ray'; _activeKey=null");
  w.saveClients(w.getClients());
  assert.strictEqual(w.eval('_activeKey'), 'c9');
});

test('opening a client that is not there clears the open key', () => {
  const w = app(); seedTwins(w);
  w.eval("_activeKey='c9'");
  w.navDetail('Nobody');
  assert.strictEqual(w.eval('_activeKey'), null);
});

test('two local copies of one client never both take its server copy', () => {
  const w = app();
  const out = w._mergeClientsLoad({ c7: { _name: 'A', clientName: 'A', _dbId: 7 } },
    { c7: { clientName: 'A', _dbId: 7 }, nx: { clientName: 'A', _dbId: 7 } }, {}, { c7: 'A', nx: 'A' });
  assert.strictEqual(Object.values(out).filter((c) => c._dbId === 7).length, 1);
});
