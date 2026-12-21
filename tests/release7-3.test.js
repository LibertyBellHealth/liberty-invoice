'use strict';
// Release 7.3: client notes are dated entries. The box is a draft until Add note; nothing typed is lost
// to a reload, a retry never adds a note twice, and notes go into backups and come back on restore.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const tick = () => new Promise((r) => setTimeout(r, 0));
const settle = async () => { for (let i = 0; i < 10; i++) await tick(); };
const res = (status, body) => Promise.resolve({ ok: status < 400, status, json: () => Promise.resolve(body), text: () => Promise.resolve(JSON.stringify(body)) });
const plain = (o) => JSON.parse(JSON.stringify(o));

function seed(w) {
  resetStorage(w);
  w.saveProfilesLS({ 'Ann Lee': { clientName: 'Ann Lee', _dbId: 7, invoices: [] }, 'Bo Ray': { clientName: 'Bo Ray', _dbId: 9, invoices: [] } });
  w._store.setItem('lhca_id_map', JSON.stringify({ 'Ann Lee': 7, 'Bo Ray': 9 }));
  for (const id of ['clientNotesArea', 'clientNotesList', 'clientNoteAddBtn', 'invNotesContent', 'notesSavedFlash']) {
    const old = w.document.getElementById(id); if (old) old.remove();
  }
  w.document.body.insertAdjacentHTML('beforeend', '<textarea id="clientNotesArea"></textarea><div id="clientNotesList"></div>' +
    '<button id="clientNoteAddBtn"></button><div id="invNotesContent"></div><span id="notesSavedFlash"></span>');
  w.eval("spToken='t'");
}
const type = (w, text) => { const ta = w.document.getElementById('clientNotesArea'); ta.value = text; ta.dispatchEvent(new w.Event('input')); };
const listText = (w) => w.document.getElementById('clientNotesList').textContent;

test('notes show newest first with who wrote them and when; the old notes are marked as such', () => {
  const w = loadApp(); seed(w);
  w.saveClientNotesMap({ 7: [
    { id: 2, client_id: 7, body: 'Called the daughter.', author: 'rob@mybellcare.com', created_at: '2026-12-21T15:00:00Z' },
    { id: 1, client_id: 7, body: 'Prefers mornings.', author: 'Earlier notes', created_at: '2026-10-01T00:00:00Z', source: 'legacy' },
  ] });
  w.eval("activeProfileName='Ann Lee'"); w.renderNotesPane();
  const t = listText(w);
  assert.ok(t.indexOf('Called the daughter.') < t.indexOf('Prefers mornings.'));
  assert.match(t, /rob@mybellcare\.com · /);
  assert.match(t, /Earlier notes \(before dated entries\)/);
});

test('Add note sends the text with a key; the box clears and the note shows', async () => {
  const w = loadApp(); seed(w);
  const posts = [];
  w.fetch = (url, opt) => { posts.push(JSON.parse(opt.body)); return res(201, { id: 11, client_id: 7, body: 'Hello', author: 'me', created_at: '2026-12-21T16:00:00Z' }); };
  w.eval("activeProfileName='Ann Lee'"); w.renderNotesPane();
  type(w, '  Hello  ');
  await w.addClientNote();
  assert.strictEqual(posts.length, 1);
  assert.deepStrictEqual([posts[0].client_id, posts[0].body], [7, 'Hello']);
  assert.match(posts[0].note_key, /^[A-Za-z0-9_-]{8,64}$/);
  assert.strictEqual(w.document.getElementById('clientNotesArea').value, '');
  assert.match(listText(w), /Hello/);
  assert.strictEqual(w._hasNoteDraft(), false);
});

test('a failed add keeps the text; the retry uses the same key, edited text a new one', async () => {
  const w = loadApp(); seed(w);
  const posts = []; let fail = true;
  w.fetch = (url, opt) => { posts.push(JSON.parse(opt.body)); return fail ? res(500, { error: 'down' }) : res(201, { id: 12, client_id: 7, body: 'x' }); };
  w.eval("activeProfileName='Ann Lee'"); w.renderNotesPane();
  type(w, 'Visit moved');
  await w.addClientNote();
  assert.strictEqual(w.document.getElementById('clientNotesArea').value, 'Visit moved');
  assert.strictEqual(w._hasNoteDraft(), true, 'leaving the page now would warn');
  await w.addClientNote();
  assert.strictEqual(posts[1].note_key, posts[0].note_key);
  type(w, 'Visit moved to Tuesday');
  fail = false; await w.addClientNote();
  assert.notStrictEqual(posts[2].note_key, posts[0].note_key);
});

test('a second press while the first is on its way does nothing', async () => {
  const w = loadApp(); seed(w);
  let n = 0, release;
  w.fetch = () => { n++; return new Promise((r) => { release = () => r(res(201, { id: 13, client_id: 7, body: 'a' })); }).then((x) => x); };
  w.eval("activeProfileName='Ann Lee'"); w.renderNotesPane();
  type(w, 'a');
  const p = w.addClientNote(); w.addClientNote();
  assert.strictEqual(n, 1);
  release(); await p;
});

test('a draft is kept per client and survives a reload of the notes', async () => {
  const w = loadApp(); seed(w);
  w.eval("activeProfileName='Ann Lee'"); w.renderNotesPane();
  type(w, 'half written');
  w.eval("activeProfileName='Bo Ray'"); w.renderNotesPane();
  assert.strictEqual(w.document.getElementById('clientNotesArea').value, '');
  w.fetch = () => res(200, [{ id: 1, client_id: 7, body: 'server note', author: 'a', created_at: '2026-12-01T00:00:00Z' }]);
  await w.loadClientNotesAPI();
  w.eval("activeProfileName='Ann Lee'"); w.renderNotesPane();
  assert.strictEqual(w.document.getElementById('clientNotesArea').value, 'half written');
  assert.match(listText(w), /server note/);
});

test('a note added while a load was on its way is not dropped by that load', async () => {
  const w = loadApp(); seed(w);
  w.saveClientNotesMap({ 7: [{ id: 20, client_id: 7, body: 'just added', _local: true }] });
  w.fetch = () => res(200, [{ id: 1, client_id: 7, body: 'older' }]);
  await w.loadClientNotesAPI();
  assert.deepStrictEqual(plain(w.getClientNotesMap()[7].map((n) => n.id)), [20, 1]);
});

test('the overview and the spreadsheet export use the dated notes', () => {
  const w = loadApp(); seed(w);
  w.saveClientNotesMap({ 7: [{ id: 2, body: 'Newest', created_at: '2026-12-21T15:00:00Z' }, { id: 1, body: 'Old box', source: 'legacy' }] });
  const t = w._notesExportText('Ann Lee', { clientNotes: 'ignored' });
  assert.match(t, /: Newest \| Old box$/);
  assert.strictEqual(w._notesExportText('Bo Ray', { clientNotes: 'from the old box' }), 'from the old box');
});

test('restore adds a backup\'s notes back, saying who wrote them, and skips ones already there', async () => {
  const w = loadApp(); seed(w);
  w.saveClientNotesMap({ 7: [{ id: 1, body: 'Already here' }] });
  const posts = [];
  w.fetch = (url, opt) => { posts.push(JSON.parse(opt.body)); return res(201, {}); };
  await w._restoreClientNotes(7, { notesLog: [
    { body: 'Second', author: 'rob@x.com', created_at: '2026-12-02T00:00:00Z' },
    { body: 'Already here', author: 'a', created_at: '2026-12-01T00:00:00Z' },
    { body: 'Box text', source: 'legacy' },
  ] });
  assert.deepStrictEqual(posts.map((p) => p.body.split('\n')[1]), ['Box text', 'Second'], 'oldest first, the existing one skipped');
  assert.match(posts[1].body, /^Restored from backup\. Written by rob@x\.com on /);
  await w._restoreClientNotes(7, { notesLog: [{ body: 'Second', author: 'rob@x.com', created_at: '2026-12-02T00:00:00Z' }] });
  assert.strictEqual(posts[2].note_key, posts[1].note_key, 'restoring again reuses the key, so it is not added twice');
  posts.length = 0;
  await w._restoreClientNotes(9, { clientNotes: 'From an old backup' });
  assert.match(posts[0].body, /^Restored from backup \(earlier notes\):\nFrom an old backup$/);
});

test('leaving the page with a typed note not yet added asks first', () => {
  const w = loadApp(); seed(w);
  w.eval("activeProfileName='Ann Lee'"); w.renderNotesPane();
  w.eval('unsavedChanges=false');
  const fire = () => { const e = new w.Event('beforeunload', { cancelable: true }); w.dispatchEvent(e); return e.defaultPrevented; };
  type(w, ''); assert.strictEqual(fire(), false);
  type(w, 'not added yet'); assert.strictEqual(fire(), true);
});

test('the backup file carries each client\'s notes', async () => {
  const w = loadApp(); seed(w);
  w.saveClientNotesMap({ 7: [{ id: 2, body: 'Keep me', author: 'rob@x.com', created_at: '2026-12-21T15:00:00Z' }] });
  let saved = null;
  w.Blob = function (parts) { saved = parts.join(''); };
  w.URL.createObjectURL = () => 'blob:x'; w.URL.revokeObjectURL = () => {};
  w.logActivity = () => {}; w.addAuditEntry = () => {};
  await w._doExportProfiles(false, { ssns: {}, failed: [] }, true);
  const file = JSON.parse(saved);
  const prof = file['Ann Lee'] || (file.clients && file.clients['Ann Lee']) || Object.values(file).find((x) => x && x['Ann Lee']);
  const ann = prof && prof.notesLog ? prof : (prof && prof['Ann Lee']);
  assert.deepStrictEqual(plain(ann.notesLog), [{ body: 'Keep me', author: 'rob@x.com', created_at: '2026-12-21T15:00:00Z', source: null }]);
});

test('notes load with the client list, and a restore adds each client\'s notes', () => {
  const src = require('fs').readFileSync(require('path').join(__dirname, '..', 'app.js'), 'utf8');
  assert.match(src, /loadTasksAPI\(\);\n\s+if \(typeof loadClientNotesAPI === 'function'\) loadClientNotesAPI\(\);/);
  assert.match(src, /var _afterRestore=function\(name,r\)\{[\s\S]{0,200}return _restoreClientNotes\(r&&r\.id, imp\[name\]\); \};/);
  assert.match(src, /restoreClientOnServer\(name, imp\[name\], \{id:backupId\(name\)\}\); \}\)[\s\S]{0,200}return _afterRestore\(name,r\);/);
});
