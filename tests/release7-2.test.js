'use strict';
// Release 7.2: audit entries and tasks about a client carry the client's database id, so a rename no
// longer splits the history or strands tasks.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const res = (status, body) => Promise.resolve({ ok: status < 400, status, json: () => Promise.resolve(body), text: () => Promise.resolve(JSON.stringify(body)) });
const plain = (o) => JSON.parse(JSON.stringify(o));

function seed(w) {
  resetStorage(w);
  w.saveProfilesLS({ 'Ann Lee': { clientName: 'Ann Lee', _dbId: 7, invoices: [] }, 'Bo Ray': { clientName: 'Bo Ray', _dbId: 9, invoices: [] } });
  w._store.setItem('lhca_id_map', JSON.stringify({ 'Ann Lee': 7, 'Bo Ray': 9 }));
}
function capture(w) {
  const posts = [];
  w.eval("spToken='t'");
  w.fetch = (url, opt) => { if (opt && opt.method === 'POST') posts.push({ url, body: JSON.parse(opt.body) }); return res(200, { id: 55 }); };
  return posts;
}

test("a client's audit entry carries the client id; a caregiver's does not", () => {
  const w = loadApp(); seed(w); const posts = capture(w);
  w.addAuditEntry('Ann Lee', 'Profile information updated');
  w.addAuditEntry('Ann Lee', 'Caregiver profile updated', { kind: 'caregiver', id: 'cg1' });
  w.addAuditEntry('Nobody Here', 'x');
  const a = posts.filter((p) => /\/audit$/.test(p.url)).map((p) => p.body.client_id);
  assert.deepStrictEqual(a, [7, undefined, undefined]);
});

test("the client's Audit tab asks for the history by id", () => {
  const w = loadApp(); seed(w); const posts = capture(w);
  w.eval("activeProfileName='Ann Lee'");
  let pane = w.document.getElementById('dpane-audit');
  if (!pane) { pane = w.document.createElement('div'); pane.id = 'dpane-audit'; w.document.body.appendChild(pane); }
  w.renderAuditPane();
  const s = posts.find((p) => /audit\/search/.test(p.url));
  assert.strictEqual(s.body.client_id, 7);
  assert.strictEqual(s.body.client, 'Ann Lee');
});

test('a task about a client is saved with the client id', () => {
  const w = loadApp(); seed(w); const posts = capture(w);
  w.saveTodos([{ id: 'r72t1', text: 'Call', client: 'Ann Lee', done: false }]);
  w.saveTaskAPI(w.getTodos()[0]);
  const b = posts.find((p) => /\/tasks$/.test(p.url)).body;
  assert.strictEqual(b.record_type, 'client');
  assert.strictEqual(b.record_id, '7');
  assert.deepStrictEqual(plain(w.getTodos()[0]).recordId, '7', 'the link is kept locally too');
});

test('moving a task to another client moves its link; removing the client removes it', () => {
  const w = loadApp(); seed(w); const posts = capture(w);
  // As the task dialog does it (7.7): the chosen client's fields replace the old link.
  w.saveTodos([Object.assign({ id: 'r72t2', text: 'Call', recordType: 'client', recordId: '7', done: false }, w._taskClientFields(w._clientRef('Bo Ray')))]);
  w.saveTaskAPI(w.getTodos()[0]);
  w.saveTodos([Object.assign({ id: 'r72t3', text: 'Call', recordType: 'client', recordId: '7', done: false }, w._taskClientFields(''))]);
  w.saveTaskAPI(w.getTodos()[0]);
  const t = posts.filter((p) => /\/tasks$/.test(p.url)).map((p) => [p.body.client, p.body.record_id]);
  assert.deepStrictEqual(t, [['Bo Ray', '9'], ['', null]]);
});

test('tasks about other kinds of records are left alone', () => {
  const w = loadApp(); seed(w); const posts = capture(w);
  w.saveTodos([{ id: 'r72t4', text: 'x', client: 'Ann Lee', recordType: 'caregiver', recordId: 'cg-1', done: false }]);
  w.saveTaskAPI(w.getTodos()[0]);
  const b = posts.find((p) => /\/tasks$/.test(p.url)).body;
  assert.deepStrictEqual([b.record_type, b.record_id], ['caregiver', 'cg-1']);
});

test('a linked task shows the client under their current name', () => {
  const w = loadApp(); seed(w);
  w.saveTodos([{ id: 'r72t5', text: 'Call', client: 'Ann Old', recordType: 'client', recordId: '7' },
               { id: 'r72t6', text: 'Other', client: 'Zed', recordType: 'client', recordId: '999' },
               { id: 'r72t7', text: 'Loose', client: 'Ann Old' }]);
  assert.strictEqual(w._relabelTasksById(), true);
  assert.deepStrictEqual(Array.from(w.getTodos(), (t) => t.client), ['Ann Lee', 'Zed', 'Ann Old'],
    'unknown ids and unlinked tasks keep their name');
});

test('a renamed task saved from a page that missed the rename keeps its client', () => {
  const w = loadApp(); seed(w); const posts = capture(w);
  w.saveTodos([{ id: 'r72t8', text: 'Call', client: 'Ann Old', recordType: 'client', recordId: '7', done: false }]);
  w.saveTaskAPI(w.getTodos()[0]);
  const b = posts.find((p) => /\/tasks$/.test(p.url)).body;
  assert.deepStrictEqual([b.client, b.record_id], ['Ann Lee', '7']);
});

test('a rename writes one audit entry with the id, and does not re-save linked tasks', () => {
  const w = loadApp(); seed(w);
  const audits = []; w.addAuditEntry = (n, a, o) => audits.push([n, a, o]);
  let taskSaves = 0; w.saveTaskAPI = () => { taskSaves++; };
  w.saveProfileSP = () => Promise.resolve();
  w.saveTodos([{ id: 'r72t9', text: 'a', client: 'Ann Lee', recordType: 'client', recordId: '7' }, { id: 'r72t10', text: 'b', client: 'Ann Lee' }]);
  w.eval("activeProfileName='Ann Lee'");
  const g = w.document.createElement('div');
  for (const [id, v] of Object.entries({ 'ei-first': 'Ann', 'ei-middle': '', 'ei-last': 'Lee', 'ei-nickname': '', 'ei-medicaid': '', 'ei-rate': '', 'ei-phone': '', 'ei-cemail': '', 'ei-street': '', 'ei-city': '', 'ei-state': '', 'ei-zip': '', 'ei-county': '' })) {
    const old = w.document.getElementById(id); if (old) old.remove();
    const el = w.document.createElement('input'); el.id = id; el.value = v; g.appendChild(el);
  }
  w.document.body.appendChild(g); w._markOpened(g);
  w.document.getElementById('ei-last').value = 'Lee-Smith';
  try { w.saveClientInfo(); } catch (e) { /* the rest of the page is not in this test */ }
  // The line goes out with the save (tests/release9-7.test.js covers when it is written).
  assert.strictEqual(audits.length, 0);
  assert.deepStrictEqual(plain(w._auditLines('c:' + w._clientKeyById(7))).filter((x) => /renamed/.test(x)), ['Client renamed from "Ann Lee" to "Ann Lee-Smith"']);
  assert.strictEqual(taskSaves, 1, 'only the unlinked task needs its name changed on the server');
});

test('loading tasks shows a linked task under the client\'s current name', async () => {
  const w = loadApp(); seed(w);
  w.eval("spToken='t'");
  w.fetch = () => res(200, [
    { id: 501, task_text: 'Call', done: 0, client_name: 'Ann Old', record_type: 'client', record_id: '7', source: 'homecare' },
    { id: 502, task_text: 'Loose', done: 0, client_name: 'Ann Old', source: 'homecare' },
  ]);
  await w.loadTasksAPI();
  const byId = Object.fromEntries(Array.from(w.getTodos(), (t) => [t.text, t.client]));
  assert.deepStrictEqual(plain(byId), { Call: 'Ann Lee', Loose: 'Ann Old' });
});
