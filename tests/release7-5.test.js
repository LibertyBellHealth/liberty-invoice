'use strict';
// Release 7.5: the open client page, the lists, search, links and "recently viewed" find a client by its
// key/id, so a rename (here or elsewhere) can't send them to nobody or to the wrong person.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

let realNav = null, realToast = null, realRemember = null;
function seed(w) {
  // One window per file: put back what an earlier test stubbed.
  realNav = realNav || w.navDetail; realToast = realToast || w.showToast; realRemember = realRemember || w._dashRemember;
  w.navDetail = realNav; w.showToast = realToast; w._dashRemember = realRemember;
  w.eval('activeProfileName=null; _activeKey=null');
  resetStorage(w);
  w.localStorage.removeItem('lhca_recent');
  w.saveProfilesLS({ 'Ann Lee': { clientName: 'Ann Lee', _dbId: 7, invoices: [] }, 'Bo Ray': { clientName: 'Bo Ray', _dbId: 9, invoices: [] } });
  w._store.setItem('lhca_id_map', JSON.stringify({ 'Ann Lee': 7, 'Bo Ray': 9 }));
}
const rename = (w, from, to) => { const p = w.getProfiles(); p[to] = p[from]; p[to].clientName = to; delete p[from]; w.saveProfilesLS(p); };

test('the open client page follows a rename of that client', () => {
  const w = loadApp(); seed(w);
  w.eval("activeProfileName='Ann Lee'; _activeKey='c7'");
  rename(w, 'Ann Lee', 'Ann Lee-Smith');
  assert.strictEqual(w.eval('activeProfileName'), 'Ann Lee-Smith');
  assert.strictEqual(w.curClient()._dbId, 7);
});

test('renaming another client leaves the open page alone', () => {
  const w = loadApp(); seed(w);
  w.eval("activeProfileName='Ann Lee'; _activeKey='c7'");
  rename(w, 'Bo Ray', 'Bo Ray-Kent');
  assert.strictEqual(w.eval('activeProfileName'), 'Ann Lee');
});

test('a list click opens the client under their current name, by key', () => {
  const w = loadApp(); seed(w);
  const opened = []; w.navDetail = (n, t) => opened.push([n, t || null]);
  rename(w, 'Ann Lee', 'Ann Lee-Smith');
  w.openClient('c7', 'notes');
  w.openClient('Bo Ray');
  assert.deepStrictEqual(opened, [['c7', 'notes'], ['Bo Ray', null]]);   // the key goes through (7.11)
  assert.strictEqual(w.clientNameOf('c7'), 'Ann Lee-Smith');
});

test('a client that is gone shows a message instead of opening nothing', () => {
  const w = loadApp(); seed(w);
  const opened = [], toasts = []; w.navDetail = (n) => opened.push(n); w.showToast = (m) => toasts.push(m);
  w.openClient('c999');
  assert.deepStrictEqual(opened, []);
  assert.match(toasts[0], /no longer in the list/);
});

test('search results open by key', () => {
  const w = loadApp(); seed(w);
  const opened = []; w.navDetail = (n) => opened.push(n);
  const r = w.gsResults('ann').find((x) => x.kind === 'Clients');
  rename(w, 'Ann Lee', 'Ann Lee-Smith');   // renamed while the results were showing
  r.go();
  assert.deepStrictEqual(opened, ['c7']);
});

test('a client link uses the id from the record, and the router finds the client by it', () => {
  const w = loadApp(); seed(w);
  w._store.setItem('lhca_id_map', '{}');   // the id map no longer needed for this
  assert.strictEqual(w.buildClientUrl('Ann Lee'), '#/client/7');
  const opened = []; w.navDetail = (n) => opened.push(n);
  w.location.hash = '#/client/7'; w.routeFromHash();
  assert.deepStrictEqual(opened, ['c7']);
});

test('recently viewed keeps the id, never the name, and shows the current name', () => {
  const w = loadApp(); seed(w);
  w._dashRemember('client', 'c7');
  rename(w, 'Ann Lee', 'Ann Lee-Smith');
  const shown = w._dashRecent().filter((r) => r.kind === 'Client');
  assert.deepStrictEqual(JSON.parse(JSON.stringify(shown.map((r) => [r.label, r.href]))), [['Ann Lee-Smith', '#/client/7']]);
  assert.ok(!/Ann/.test(w.localStorage.getItem('lhca_recent')));
});

test('opening a client page remembers its id, not its name', () => {
  const w = loadApp(); seed(w);
  const remembered = []; w._dashRemember = (t, id) => remembered.push([t, id]);
  try { w.navDetail('Ann Lee'); } catch (e) { /* the page around it is not all there */ }
  assert.deepStrictEqual(remembered, [['client', 'c7']]);
  assert.strictEqual(w.eval('_activeKey'), 'c7');
});
