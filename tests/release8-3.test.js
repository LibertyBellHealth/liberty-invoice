'use strict';
// Release 8.3: a save no longer re-reads the whole client store, and a confirmed client save writes the
// store once (it was three times, each rewriting every client). Names must come out exactly as before.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

function seed(w, recs) { w._store.setItem('lhca_clients', JSON.stringify(recs)); w._profilesCache = null; w._clientCacheOk = false; }
const stored = (w) => JSON.parse(w._store.getItem('lhca_clients'));

test('a save keeps every stored name, including ones the caller never touched', () => {
  const w = loadApp(); resetStorage(w);
  seed(w, { c1: { _name: 'Ann Leeds', clientName: 'Ann Leeds' }, c2: { _name: 'Bo Hart', clientName: 'Bo Hart' } });
  const c = w.getClients(); c.c1.phone = '313-555-0101'; w.saveClients(c);
  assert.strictEqual(stored(w).c1._name, 'Ann Leeds'); assert.strictEqual(stored(w).c2._name, 'Bo Hart');
});

test('a store written behind saveClients\' back is read fresh, not from a stale memo', () => {
  const w = loadApp(); resetStorage(w);
  seed(w, { c1: { _name: 'Ann Leeds' } });
  w.saveClients(w.getClients());                                   // memo now holds Ann Leeds
  w._store.setItem('lhca_clients', JSON.stringify({ c1: { _name: 'Ann Leeds-Hart' } }));   // a direct write
  w.saveClients({ c1: { phone: '1' } });                           // a record with no _name of its own
  assert.strictEqual(stored(w).c1._name, 'Ann Leeds-Hart');
});

test('a rename passed in wins over the stored name', () => {
  const w = loadApp(); resetStorage(w);
  seed(w, { c1: { _name: 'Ann Leeds' } });
  const c = w.getClients(); c.c1._name = 'Ann Hart'; w.saveClients(c);
  assert.strictEqual(stored(w).c1._name, 'Ann Hart');
});

test('a confirmed client save writes the store once, with the id, version and baseline', async () => {
  const w = loadApp(); resetStorage(w);
  w.spToken = 'x';
  seed(w, { n1: { _name: 'New Person', clientName: 'New Person', invoices: [] } });
  let writes = 0;   // counted from the request on: a new client's insert key is stored before it
  w.fetch = (u, o) => { if (o && o.method === 'POST') { writes = 0; assert.ok(stored(w).n1._createKey); } return Promise.resolve({ ok: true, status: 200,
    json: () => Promise.resolve(o && o.method === 'POST' ? { id: 42, row_version: '00000000000000AA' } : []) }); };
  const set = w._store.setItem.bind(w._store);
  w._store.setItem = (k, v) => { if (k === 'lhca_clients') writes++; return set(k, v); };
  await w.saveProfileSP('New Person', w.getClients().n1, true);
  const rec = stored(w).n1;
  assert.strictEqual(rec._dbId, 42); assert.strictEqual(rec._rowVersion, '00000000000000AA');
  assert.ok(rec._base, 'the baseline was not stored');
  assert.strictEqual(writes, 1, 'a confirmed save should write the store once, not ' + writes + ' times');
});
