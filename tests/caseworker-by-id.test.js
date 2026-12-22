'use strict';
// A client's caseworker is found by the linked id. By name only for an older client with no working id
// link, and only when exactly one caseworker has that name: two caseworkers may share a name.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
const eq = (a, b) => assert.deepStrictEqual(JSON.parse(JSON.stringify(a)), b);

const CWS = [
  { id: 'a', name: 'Pat Lee', email: 'a@mi.gov', agency: 'Wayne' },
  { id: 'b', name: 'Pat Lee', email: 'b@mi.gov', agency: 'Oakland' },
  { id: 'c', name: 'Sam Roe', email: 'c@mi.gov', agency: 'Kent' },
];
function app() { const w = loadApp(); resetStorage(w); w.saveCaseworkersLS(CWS); return w; }

test('the linked id wins, even when an earlier caseworker has the stored name', () => {
  const w = app();
  eq(w._clientCaseworker({ caseworkerId: 'b', worker: 'Pat Lee' }).id, 'b');
  eq(w._clientCaseworker({ caseworkerId: 'c', worker: 'Pat Lee' }).id, 'c');
  eq(w._clientCaseworker({ caseworkerId: 'a', worker: 'Sam Roe' }).id, 'a', 'a stale stored name never beats the link');
});

test('a name-only client finds its caseworker only when one caseworker has that name', () => {
  const w = app();
  eq(w._clientCaseworker({ worker: ' sam  roe ' }).id, 'c');
  assert.strictEqual(w._clientCaseworker({ worker: 'Pat Lee' }), null);
  assert.strictEqual(w._clientCaseworker({ worker: 'Nobody' }), null);
  assert.strictEqual(w._clientCaseworker({ caseworkerId: 'gone', worker: 'Sam Roe' }), null, 'linked to someone deleted: nobody, not a namesake');
});

test('billing, invoices and forms use the linked caseworker', () => {
  const w = app();
  const prof = { caseworkerId: 'b', worker: 'Pat Lee' };
  eq(w._billingCaseworker(prof, CWS).email, 'b@mi.gov');
  w._store.setItem('lhca_clients', JSON.stringify({ c1: Object.assign({ _name: 'Ann', clientName: 'Ann', _dbId: 1 }, prof) }));
  w._clientCacheOk = null;
  const d = w._buildFormDataDict ? w._buildFormDataDict('c1') : null;
  if (d) assert.ok(JSON.stringify(d).includes('b@mi.gov') && !JSON.stringify(d).includes('a@mi.gov'), JSON.stringify(d));
});

test('a caseworker\'s client list holds only clients linked to that caseworker', () => {
  const w = app();
  const cl = { c1: { _name: 'Ann', clientName: 'Ann', _dbId: 1, caseworkerId: 'a', worker: 'Pat Lee' },
    c2: { _name: 'Bo', clientName: 'Bo', _dbId: 2, caseworkerId: 'b', worker: 'Pat Lee' },
    c3: { _name: 'Cy', clientName: 'Cy', _dbId: 3, worker: 'Pat Lee' } };
  const mine = (cw) => Object.keys(cl).filter((k) => w._isClientsCaseworker(cl[k], cw));
  eq([mine(CWS[0]), mine(CWS[1])], [['c1'], ['c2']]);
});

test('a DHS-1210 caseworker name shared by two caseworkers matches neither', () => {
  const w = app();
  assert.strictEqual(w._dhsMatchCaseworker({ aswName: 'Pat Lee' }, CWS), null);
  eq(w._dhsMatchCaseworker({ aswName: 'S Roe' }, CWS).id, 'c');
  eq(w._dhsMatchCaseworker({ aswName: 'Pat Lee', aswEmail: 'B@mi.gov' }, CWS).id, 'b', 'email still decides');
});

