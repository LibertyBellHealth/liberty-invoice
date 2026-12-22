'use strict';
// Release 5.4: a client save sends only the fields changed since the server's last confirmed copy, and a
// conflict on different fields is re-sent once on top of the other person's version.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const tick = () => new Promise((r) => setTimeout(r, 0));
const settle = async () => { for (let i = 0; i < 10; i++) await tick(); };
const res = (status, body) => Promise.resolve({ ok: status < 400, status, json: () => Promise.resolve(body), text: () => Promise.resolve(JSON.stringify(body)) });

function seed(w, extra) {
  resetStorage(w);
  const prof = Object.assign({ clientName: 'Ann Lee', phone: '555-1111', city: 'Flint', _dbId: 7, _rowVersion: '00000000000000AA', invoices: [] }, extra || {});
  prof._base = w._clientBase('Ann Lee', prof);
  w.saveProfilesLS({ 'Ann Lee': prof });
  w.localStorage.setItem('x', 'y');
  w._store.setItem('lhca_id_map', JSON.stringify({ 'Ann Lee': 7 }));
  return prof;
}
function edit(w, changes) {
  const all = w.getProfiles(); Object.assign(all['Ann Lee'], changes); w.saveProfilesLS(all);
  return w.getProfiles()['Ann Lee'];
}

const byName = (c, n) => Object.values(c).find((r) => r && r._name === n);   // 7.13: backups are keyed by store key

test('only the changed fields are sent, with the version', async () => {
  const w = loadApp(); seed(w);
  const posts = [];
  w.fetch = (url, opt) => { if (opt && opt.method === 'POST') { posts.push(JSON.parse(opt.body)); return res(200, { id: 7, row_version: '00000000000000AB' }); } return res(200, []); };
  await w.saveProfileSP('Ann Lee', edit(w, { phone: '555-2222' }), true);
  assert.deepStrictEqual(posts[0], { id: 7, expected_version: '00000000000000AA', phone: '555-2222' }, 'the name goes only when it changed (7.1)');
  assert.strictEqual(w.getProfiles()['Ann Lee']._base.phone, '555-2222', 'the confirmed copy moves forward');
  assert.strictEqual(w.getProfiles()['Ann Lee']._rowVersion, '00000000000000AB');
});

test('with no confirmed copy to compare with, the whole record is sent', async () => {
  const w = loadApp(); const p = seed(w);
  const all = w.getProfiles(); delete all['Ann Lee']._base; w.saveProfilesLS(all);
  const posts = [];
  w.fetch = (url, opt) => { if (opt && opt.method === 'POST') { posts.push(JSON.parse(opt.body)); return res(200, { id: 7, row_version: 'AB' }); } return res(200, []); };
  await w.saveProfileSP('Ann Lee', edit(w, { phone: '555-2222' }), true);
  assert.strictEqual(posts[0].city, 'Flint');
  assert.ok('client_status' in posts[0]);
});

const realLoad = loadApp().loadProfilesAPI;
test('a load records the server’s copy as the confirmed copy', async () => {
  const w = loadApp(); resetStorage(w);
  w.loadProfilesAPI = realLoad; w.eval('spToken = "tok";');
  w.fetch = (url) => (/homecare-clients-with-invoices/.test(String(url))
    ? res(200, [{ id: 7, client_name: 'Ann Lee', phone: '555-1111', live_in: true, row_version_hex: 'AA', invoices: [] }])
    : res(200, []));
  await w.loadProfilesAPI(); await settle();
  const b = w.getProfiles()['Ann Lee'] && w.getProfiles()['Ann Lee']._base;
  assert.ok(b, 'no confirmed copy after load');
  assert.strictEqual(b.phone, '555-1111'); assert.strictEqual(b.live_in, 1);
});

function conflictWorld(w, serverRow) {
  const s = { posts: [], reloads: 0 };
  w.loadProfilesAPI = () => { s.reloads++; };
  w.fetch = (url, opt) => {
    if (opt && opt.method === 'POST') {
      const b = JSON.parse(opt.body); s.posts.push(b);
      return b.expected_version === '00000000000000AA' ? res(409, { error: 'changed' }) : res(200, { id: 7, row_version: '00000000000000CC' });
    }
    return res(200, [serverRow]);
  };
  return s;
}

test('a conflict on a different field is re-sent once on top of the other version', async () => {
  const w = loadApp(); seed(w);
  const s = conflictWorld(w, { id: 7, client_name: 'Ann Lee', phone: '555-1111', city: 'Detroit', row_version_hex: '00000000000000BB' });
  await w.saveProfileSP('Ann Lee', edit(w, { phone: '555-2222' }), true);
  assert.strictEqual(s.posts.length, 2);
  assert.deepStrictEqual(s.posts[1], { id: 7, expected_version: '00000000000000BB', phone: '555-2222' },
    'only our field, so their city change stays');
  assert.strictEqual(w.getProfiles()['Ann Lee']._rowVersion, '00000000000000CC');
  for (let i = 0; i < 40 && !s.reloads; i++) await new Promise((r) => setTimeout(r, 25));   // waits for the save to finish (7.1)
  assert.ok(s.reloads >= 1, 'the app reloads to show their change');
});

test('a conflict on the same field is not re-sent; the user is told to reload', async () => {
  const w = loadApp(); seed(w);
  const s = conflictWorld(w, { id: 7, client_name: 'Ann Lee', phone: '555-9999', city: 'Flint', row_version_hex: '00000000000000BB' });
  const err = await w.saveProfileSP('Ann Lee', edit(w, { phone: '555-2222' }), true).catch((e) => e);
  assert.strictEqual(s.posts.length, 1);
  assert.ok(err && err.isConflict, String(err));
});

test('a conflict while an SSN is being saved is never re-sent automatically', async () => {
  const w = loadApp(); seed(w);
  const s = conflictWorld(w, { id: 7, client_name: 'Ann Lee', phone: '555-1111', city: 'Flint', row_version_hex: '00000000000000BB' });
  const err = await w.saveProfileSP('Ann Lee', edit(w, { ssn: '123-45-6789' }), true).catch((e) => e);
  assert.strictEqual(s.posts.length, 1);
  assert.ok(err && err.isConflict);
});

test('yes/no fields and empty values compare as the server stores them', () => {
  const w = loadApp();
  assert.deepStrictEqual(Array.from(w._changedFields({ live_in: 0, phone: '', dhs_authorization: null }, { live_in: false, phone: null, dhs_authorization: null })), []);
  assert.deepStrictEqual(Array.from(w._changedFields({ live_in: 0 }, { live_in: 1 })), ['live_in']);
});

test('the confirmed copy never goes into a backup', () => {
  const w = loadApp(); seed(w);
  const payload = w._buildBackupPayload(false);
  assert.ok(!('_base' in byName(payload.clients, 'Ann Lee')));
});
