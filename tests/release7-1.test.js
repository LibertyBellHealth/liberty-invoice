'use strict';
// Release 7.1: a rename by someone else is never undone by another person's save, and a page that has
// the client open follows the new name.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const tick = () => new Promise((r) => setTimeout(r, 0));
const settle = async () => { for (let i = 0; i < 10; i++) await tick(); };
const res = (status, body) => Promise.resolve({ ok: status < 400, status, json: () => Promise.resolve(body), text: () => Promise.resolve(JSON.stringify(body)) });

function seed(w) {
  resetStorage(w);
  const prof = { clientName: 'Ann Lee', firstName: 'Ann', lastName: 'Lee', nickname: '', phone: '555-1111', city: 'Flint', _dbId: 7, _rowVersion: '00000000000000AA', invoices: [] };
  prof._base = w._clientBase('Ann Lee', prof);
  prof._clientSynced = w._clientSig(prof);
  w.saveProfilesLS({ 'Ann Lee': prof });
  w._store.setItem('lhca_id_map', JSON.stringify({ 'Ann Lee': 7 }));
  return prof;
}
// The server's copy after someone else renamed Ann Lee to Ann Lee-Smith.
function renamedOnServer(w) {
  const s = { clientName: 'Ann Lee-Smith', firstName: 'Ann', lastName: 'Lee-Smith', nickname: '', phone: '555-1111', city: 'Flint', _dbId: 7, _rowVersion: '00000000000000AB', invoices: [] };
  s._base = w._clientBase('Ann Lee-Smith', s); s._clientSynced = w._clientSig(s);
  return { 'Ann Lee-Smith': s };
}

test('a save after someone else renamed the client does not send the old name back', async () => {
  const w = loadApp(); seed(w);
  const posts = [];
  w.fetch = (url, opt) => {
    if (opt && opt.method === 'POST') { posts.push(JSON.parse(opt.body)); return posts.length === 1 ? res(409, {}) : res(200, { id: 7, row_version: '00000000000000AC' }); }
    return res(200, [{ id: 7, client_name: 'Ann Lee-Smith', last_name: 'Lee-Smith', first_name: 'Ann', phone: '555-1111', city: 'Flint', row_version_hex: '00000000000000AB' }]);
  };
  w.loadProfilesAPI = () => {};
  const all = w.getProfiles(); all['Ann Lee'].phone = '555-9999'; w.saveProfilesLS(all);
  await w.saveProfileSP('Ann Lee', w.getProfiles()['Ann Lee'], true); await settle();
  assert.strictEqual(posts.length, 2, 'the phone edit should be re-sent once on the new version');
  for (const b of posts) assert.ok(!('client_name' in b) && !('last_name' in b), 'a name went out: ' + JSON.stringify(b));
  assert.strictEqual(posts[1].phone, '555-9999');
});

test('a reload after a rename elsewhere: the open client follows the new name, once in the list', () => {
  const w = loadApp(); seed(w);
  w.eval("activeProfileName='Ann Lee'");
  const renames = {};
  const out = w._mergeProfilesLoad(renamedOnServer(w), w.getProfiles(), renames);
  assert.deepStrictEqual(Object.keys(out), ['Ann Lee-Smith']);
  assert.deepStrictEqual(Object.assign({}, renames), { 'Ann Lee': 'Ann Lee-Smith' });
  w.saveProfilesLS(out);
  w._followRenames(renames);
  assert.strictEqual(w.eval('activeProfileName'), 'Ann Lee-Smith');
});

test('unsaved edits move to the new name and keep it', () => {
  const w = loadApp(); seed(w);
  const all = w.getProfiles(); all['Ann Lee'].phone = '555-9999'; all['Ann Lee']._unsaved = true; w.saveProfilesLS(all);
  const out = w._mergeProfilesLoad(renamedOnServer(w), w.getProfiles(), {});
  assert.deepStrictEqual(Object.keys(out), ['Ann Lee-Smith'], 'the client appears twice');
  const m = out['Ann Lee-Smith'];
  assert.strictEqual(m.phone, '555-9999', 'the unsaved edit was lost');
  assert.strictEqual(m.lastName, 'Lee-Smith');
  const changed = Array.from(w._changedFields(m._base, w._clientBase('Ann Lee-Smith', m)));
  assert.deepStrictEqual(changed, ['phone'], 'only the edit is pending, not a name change');
});

test('tasks and memory keyed by the old name follow the rename, without re-saving tasks', () => {
  const w = loadApp(); seed(w);
  let saves = 0; w.saveTaskAPI = () => { saves++; };
  w.saveTodos([{ id: 't1', text: 'Call', client: 'Ann Lee', done: false }, { id: 't2', text: 'Other', client: 'Bo Ray', done: false }]);
  // The store is renamed first, as the load does; a name-only task follows only once no one has the old name.
  const st = JSON.parse(w._store.getItem('lhca_clients'));
  for (const k in st) if (st[k]._name === 'Ann Lee') { st[k]._name = 'Ann Lee-Smith'; st[k].clientName = 'Ann Lee-Smith'; }
  w._store.setItem('lhca_clients', JSON.stringify(st)); w._profilesCache = null;
  w._followRenames({ 'Ann Lee': 'Ann Lee-Smith' });
  assert.deepStrictEqual(Array.from(w.getTodos(), (t) => t.client), ['Ann Lee-Smith', 'Bo Ray']);
  assert.strictEqual(saves, 0);
});

function openForm(w) {
  w.eval("activeProfileName='Ann Lee'");
  const g = w.document.createElement('div'); g.id = 'formHost';
  const fields = { 'ei-first': 'Ann', 'ei-middle': '', 'ei-last': 'Lee', 'ei-nickname': '', 'ei-phone': '555-1111', 'ei-city': 'Flint' };
  for (const [id, v] of Object.entries(fields)) {
    const old = w.document.getElementById(id); if (old) old.remove();
    const el = w.document.createElement('input'); el.id = id; el.value = v; g.appendChild(el);
  }
  w.document.body.appendChild(g);
  w._markOpened(g);
  return g;
}

test('the edit form writes only what this person changed', () => {
  const w = loadApp(); seed(w);
  openForm(w);
  // Someone else changed the city while this form was open; this person changes only the phone.
  const all = w.getProfiles(); all['Ann Lee'].city = 'Detroit'; w.saveProfilesLS(all);
  w.document.getElementById('ei-phone').value = '555-2222';
  const T = (id) => w._touched(w.document.getElementById(id));
  assert.deepStrictEqual([T('ei-phone'), T('ei-city'), T('ei-first'), T('ei-last')], [true, false, false, false]);
});

test('a field with no record of how it opened counts as changed (old behavior kept)', () => {
  const w = loadApp();
  const el = w.document.createElement('input'); el.value = 'x';
  assert.strictEqual(w._touched(el), true);
  el.dataset.opened = 'x'; assert.strictEqual(w._touched(el), false);
  const cb = w.document.createElement('input'); cb.type = 'checkbox'; cb.checked = true; cb.dataset.opened = 'true';
  assert.strictEqual(w._touched(cb), false); cb.checked = false; assert.strictEqual(w._touched(cb), true);
});

test('the reload after a retried save waits for saves to finish, then runs', async () => {
  const w = loadApp();
  let loads = 0; w.loadProfilesAPI = () => { loads++; };
  w.eval('_savesInFlight=1');
  w._reloadWhenSaved();
  await new Promise((r) => setTimeout(r, 300));
  assert.strictEqual(loads, 0, 'a load during a save would be thrown away');
  w.eval('_savesInFlight=0');
  await new Promise((r) => setTimeout(r, 300));
  assert.ok(loads >= 1, 'it never reloaded');   // the shared test page may hold an earlier test's reload too
});
