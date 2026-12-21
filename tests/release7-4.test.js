'use strict';
// Release 7.4: clients are stored by a fixed key (c<id>, or n<random> before the server has them). The
// rest of the app still reads by name; a rename changes only the name, and the SSN and the other
// memory-only data stay with the right client.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
const plain = (o) => JSON.parse(JSON.stringify(o));
const raw = (w) => JSON.parse(w._store.getItem('lhca_clients') || '{}');

test('a saved client is stored under c<id>; one not yet saved under a new key', () => {
  const w = loadApp(); resetStorage(w);
  w.saveProfilesLS({ 'Ann Lee': { clientName: 'Ann Lee', _dbId: 7 }, 'New Person': { clientName: 'New Person' } });
  const keys = Object.keys(raw(w)).sort();
  assert.strictEqual(keys[0], 'c7');
  assert.match(keys[1], /^n[0-9a-z]+$/);
  assert.strictEqual(w.getProfiles()['Ann Lee']._key, 'c7');
  assert.ok(!('_name' in w.getProfiles()['Ann Lee']), 'the stored name is not part of the record');
});

test('a rename keeps the key, and the SSN stays with the client', () => {
  const w = loadApp(); resetStorage(w);
  w.saveProfilesLS({ 'Ann Lee': { clientName: 'Ann Lee', _dbId: 7, ssn: '123-45-6789' } });
  const p = w.getProfiles(); p['Ann Lee-Smith'] = p['Ann Lee']; delete p['Ann Lee']; w.saveProfilesLS(p);
  w._profilesCache = null;
  assert.deepStrictEqual(Object.keys(raw(w)), ['c7']);
  assert.strictEqual(w.getProfiles()['Ann Lee-Smith'].ssn, '123-45-6789');
  assert.strictEqual(w.getProfiles()['Ann Lee'], undefined);
});

test('a fresh copy from the server finds the stored client by id', () => {
  const w = loadApp(); resetStorage(w);
  w.saveProfilesLS({ 'Pat Kim': { clientName: 'Pat Kim' } });
  const k = w.getProfiles()['Pat Kim']._key;
  const p = w.getProfiles(); p['Pat Kim']._dbId = 12; w.saveProfilesLS(p);
  w.saveProfilesLS({ 'Pat Kim-Ray': { clientName: 'Pat Kim-Ray', _dbId: 12, city: 'Flint' } });   // no _key, renamed elsewhere
  assert.deepStrictEqual(Object.keys(raw(w)), [k], 'one client, same key');
  assert.strictEqual(w.getClientById(12).city, 'Flint');
  assert.strictEqual(w.getClientById(99), null);
});

test('two clients never share a key, even if a copy carries the wrong one', () => {
  const w = loadApp(); resetStorage(w);
  w.saveProfilesLS({ A: { clientName: 'A', _dbId: 1 }, B: { clientName: 'B', _dbId: 2 } });
  const p = w.getProfiles(); p.B._key = 'c1'; w.saveProfilesLS(p);
  const st = raw(w);
  assert.strictEqual(Object.keys(st).length, 2);
  assert.deepStrictEqual(Object.values(st).map((c) => c._dbId).sort(), [1, 2]);
  assert.strictEqual(st.c1._dbId, 1, 'A kept its key');
});

test('a key belonging to another id is not reused for a different client', () => {
  const w = loadApp(); resetStorage(w);
  w.saveProfilesLS({ A: { clientName: 'A', _dbId: 1 } });
  w.saveProfilesLS({ Z: { clientName: 'Z', _dbId: 5, _key: 'c1' }, A: { clientName: 'A', _dbId: 1 } });
  const st = raw(w);
  assert.strictEqual(st.c1._dbId, 1);
  assert.ok(Object.values(st).some((c) => c._dbId === 5));
});

test('removing a client drops its memory-only SSN', () => {
  const w = loadApp(); resetStorage(w);
  w.saveProfilesLS({ A: { clientName: 'A', _dbId: 1, ssn: '111-11-1111' }, B: { clientName: 'B', _dbId: 2 } });
  const p = w.getProfiles(); delete p.A; w.saveProfilesLS(p);
  assert.deepStrictEqual(plain(Object.keys(w._ssnMem)), []);
});

test('deleting a client forgets its SSN', () => {
  const w = loadApp(); resetStorage(w);
  w.saveProfilesLS({ A: { clientName: 'A', _dbId: 1, ssn: '111-11-1111' } });
  w._forgetDeletedClient('A');
  assert.strictEqual(w._ssnMem.c1, undefined);
  assert.strictEqual(w.getProfiles().A, undefined);
});

test('the backup file does not carry the store key', () => {
  const w = loadApp(); resetStorage(w);
  w.saveProfilesLS({ A: { clientName: 'A', _dbId: 1 } });
  const copy = w._stripInternalPHI(JSON.parse(JSON.stringify(w.getProfiles())));
  assert.strictEqual(copy.A._key, undefined);
});

test('a client not yet on the server keeps its key when a fresh copy of it is saved', () => {
  const w = loadApp(); resetStorage(w);
  w.saveProfilesLS({ X: { clientName: 'X' } });
  const k = w.getProfiles().X._key;
  w.saveProfilesLS({ X: { clientName: 'X', city: 'Flint' } });
  assert.deepStrictEqual(Object.keys(raw(w)), [k]);
});

test('two copies with the same id are both kept rather than one silently lost', () => {
  const w = loadApp(); resetStorage(w);
  w.saveProfilesLS({ A: { clientName: 'A', _dbId: 7 }, B: { clientName: 'B', _dbId: 7 } });
  assert.strictEqual(Object.keys(raw(w)).length, 2);
});
