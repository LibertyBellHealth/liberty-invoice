'use strict';
// Release 9.5: a backup holds everything and says when it doesn't; a restore puts people before the records
// that point at them, never merges on a guess, and reports every failure.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const plain = (x) => JSON.parse(JSON.stringify(x));
const reply = (status, body) => Promise.resolve({ ok: status < 400, status, text: async () => JSON.stringify(body), json: async () => body });
const tick = (ms = 5) => new Promise((r) => setTimeout(r, ms));
const real = {};
function stub(w, n, f) { if (!(n in real)) real[n] = w[n]; w[n] = f; }
// server(path, body, method) -> [status, body] or undefined for {}
function app(server) {
  const w = loadApp(); Object.keys(real).forEach((n) => { w[n] = real[n]; }); resetStorage(w);
  w.eval("_apiToken='t'; spToken='x'");
  const s = { calls: [], shown: [], pushed: [], answers: [] };
  stub(w, 'fetch', async (url, o) => {
    const path = String(url).replace(/^.*\/api/, ''), body = o && o.body ? JSON.parse(o.body) : null; s.calls.push({ path, body, method: (o && o.method) || 'GET' });
    const r = server && server(path, body, s); if (r === 'down') throw new Error('offline'); return reply(...(r || [200, {}])); });
  stub(w, 'showToast', () => {}); stub(w, 'loadProfilesAPI', () => { s.reloaded = true; }); stub(w, 'logActivity', () => {});
  stub(w, 'showAlert', (m) => s.shown.push(String(m)));
  stub(w, 'showConfirm', (m, ok, o) => { o = o || {}; s.shown.push(String(m)); s.titles = (s.titles || []).concat(o.title);
    if (/Import/.test(o.title)) { s.done = o.title; return; }
    if (o.title === 'Restore from backup') return ok();
    if (/person/.test(o.title)) return s.answers.shift() ? ok() : o.onCancel(); });
  stub(w, '_pushSettings', (x) => { s.pushed.push(plain(x)); return Promise.resolve(); });
  stub(w, '_refreshForBackup', async () => []);
  return { w, s };
}
async function restore(w, s, file) { w._importProfilesRaw(JSON.stringify(file), { target: {} }); for (let i = 0; i < 300 && !s.done; i++) await tick(); assert.ok(s.done, s.shown.join(' | ')); return s.shown[s.shown.length - 1]; }
const posts = (s, re) => s.calls.filter((c) => c.method === 'POST' && (re || /restore$/).test(c.path)).map((c) => c.body);
const file = (clients, x) => Object.assign({ _clientsKeyedBy: 'store', clients }, x);
const ann = (x) => Object.assign({ _name: 'Ann Lee', clientName: 'Ann Lee' }, x);

test('both backups are one file: notes, database name and counts included', async () => {
  const { w } = app();
  w.saveClients({ c7: { _name: 'Ann Lee', _dbId: 7, invoices: [{ billingPeriod: '05/2026' }] } });
  w.saveClientNotesMap({ 7: [{ id: 3, body: 'No answer', author: 'k@x.com', created_at: '2026-12-08T10:00:00Z' }] });
  w.eval("_databaseId='db-1'");
  let cloud = null, local = null;
  stub(w, '_oneDrivePut', async (p, c) => { cloud = JSON.parse(c); return { ok: true, json: async () => ({ id: 'f', size: Buffer.byteLength(c) }) }; });
  stub(w, 'Blob', function (parts) { local = parts.join(''); this.size = Buffer.byteLength(local); }); w.URL.createObjectURL = () => 'blob:x'; w.URL.revokeObjectURL = () => {};
  await w.doBackupToOneDrive(false, true); await w.doExportProfiles(false); local = JSON.parse(local);
  for (const f of [cloud, local]) {
    assert.deepStrictEqual(f.clients.c7.notesLog, [{ id: 3, body: 'No answer', author: 'k@x.com', created_at: '2026-12-08T10:00:00Z', source: null }]);
    assert.strictEqual(f._databaseId, 'db-1'); assert.deepStrictEqual([f._manifest.clients, f._manifest.invoices, f._manifest.notes], [1, 1, 1]);
    assert.ok(!('_incomplete' in f));
  }
  assert.match(w._backupCounts(cloud), /1 dated notes/);
});

test('a backup needs the latest notes and settings too', async () => {
  const { w } = app((p) => (/client-notes|settings/.test(p) ? [500, {}] : [200, []]));
  stub(w, 'loadProfilesAPI', real.loadProfilesAPI);
  const stale = await w._realRefreshForBackup();
  assert.ok(stale.includes('client notes') && stale.includes('settings') && !stale.includes('caregivers'), stale.join());
  const ok = app((p) => (/settings/.test(p) ? [200, { database_id: 'db-9' }] : [200, []])); stub(ok.w, 'loadProfilesAPI', real.loadProfilesAPI);
  assert.deepStrictEqual(plain(await ok.w._realRefreshForBackup()), []); assert.strictEqual(ok.w.eval('_databaseId'), 'db-9');
});

test('a full backup counts what is stored but unreadable, and says so in the file, its name and the dialog', async () => {
  const { w, s } = app((p) => (/milogin$/.test(p) ? [200, {}] : /cg2\/ssn|clients\/8\/ssn/.test(p) ? [200, { ssn: '111-22-3333' }] : [200, { ssn: '' }]));
  w.saveClients({ c7: { _name: 'Ann Lee', _dbId: 7, ssnOnFile: true }, c8: { _name: 'Bo Ray', _dbId: 8, ssnLast4: '3333', ssnOnFile: true }, c9: { _name: 'Cy Poe', _dbId: 9 } });
  w.saveCaregiversLS({ cg1: { name: 'G1', ssnOnFile: true, miloginOnFile: true }, cg2: { name: 'G2', ssnLast4: '3333' }, cg3: { name: 'G3', miloginUsername: 'u' } });
  const sec = await w._backupSecrets();
  assert.deepStrictEqual(plain(sec.missing), ['1 MI Login password', '1 caregiver SSN', '1 client SSN']);
  assert.deepStrictEqual(plain(sec.manifest), { miloginPasswords: { expected: 1, included: 0 }, caregiverSsns: { expected: 2, included: 1 }, clientSsns: { expected: 2, included: 1 } });
  let path = null, body = null; stub(w, '_encryptBackup', async (t) => t); stub(w, '_oneDrivePut', async (p, c) => { path = p; body = c; return { ok: true, json: async () => ({ id: 'f', size: Buffer.byteLength(c) }) }; });
  stub(w, 'pruneOldOneDriveBackups', () => {});
  await w.doBackupToOneDrive(true, false, 'correct horse battery');
  assert.match(path, /_FULL_INCOMPLETE\.json$/); assert.match(s.shown.pop(), /Could not read 1 MI Login password and 1 caregiver SSN and 1 client SSN\. The file is marked INCOMPLETE/);
  assert.strictEqual(s.titles.pop(), 'Backup is not complete');
  const f = JSON.parse(body);
  assert.strictEqual(f._incomplete.length, 3); assert.strictEqual(f.clients.c8.ssn, '111-22-3333');
  // The person restoring it is told before anything is sent.
  const r = app(() => [200, { id: 1, notesAdded: 0 }]); stub(r.w, 'showConfirm', (m, ok, o) => { r.s.shown.push(m); r.s.title = o.title; });
  r.w._importProfilesRaw(JSON.stringify(f), { target: {} }); await tick(20);
  assert.strictEqual(r.s.title, 'Restore from backup'); assert.match(r.s.shown[0], /This backup is INCOMPLETE/); assert.strictEqual(r.s.calls.length, 0);
});

test('the lists keep what is stored even when it has no last 4', async () => {
  const { w } = app((p) => (/with-invoices/.test(p) ? [200, [{ id: 7, client_name: 'Ann Lee', ssn_present: true, ssn_last4: '' }]] : /caregivers/.test(p) ? [200, [{ id: 'cg1', name: 'G', ssn_present: true, milogin_present: true }]] : [200, []]));
  ['renderSidebarClients', 'renderClientTable', 'renderCaregiverGrid', 'updateStats'].forEach((n) => stub(w, n, () => {}));
  await real.loadProfilesAPI(); await w.loadCaregiversAPI();
  const c = w.getCaregivers().cg1; assert.deepStrictEqual([w.getClients().c7.ssnOnFile, c.ssnOnFile, c.miloginOnFile], [true, true, true]);
});

test('a first SSN is known to be on file right after it is saved', async () => {
  const { w } = app(() => [200, { id: 7, row_version: 'BB' }]);
  w.saveClients({ c7: { _name: 'Ann Lee', _dbId: 7, _rowVersion: 'AA', ssn: '123-45-6789', invoices: [] } });
  await w.saveProfileSP('Ann Lee', w.getClients().c7, true);
  assert.deepStrictEqual([w.getClients().c7.ssn, w.getClients().c7.ssnLast4], [undefined, '6789']);
  w.saveCaregiversLS({ cg1: { name: 'G' } });
  await w.saveCaregiverAPI('cg1', { name: 'G', ssn: '123-45-6789', miloginPassword: 'p' }, true);
  const c = w.getCaregivers().cg1; assert.deepStrictEqual([c.ssnLast4, c.miloginOnFile], ['6789', true]);
});

test('the weekly backup runs for the owner only', async () => {
  const { w } = app(); let ran = 0; stub(w, 'doBackupToOneDrive', async () => { ran++; }); stub(w, 'pruneOldOneDriveBackups', async () => {}); stub(w, 'renderOneDriveBackupBanner', () => {});
  w.saveClients({ c7: { _name: 'Ann Lee' } });
  stub(w, 'isInvoiceAdmin', () => false); await w.maybeAutoBackupOneDrive(); assert.strictEqual(ran, 0);
  w.isInvoiceAdmin = () => true; await w.maybeAutoBackupOneDrive(); assert.strictEqual(ran, 1);
});

test('supervisors and caregivers land before caseworkers, and those before clients; only what is missing is sent', async () => {
  const { w, s } = app((p) => (/restore$/.test(p) ? [200, { id: 1, notesAdded: 2 }] : /caregivers$/.test(p) ? [200, { existing: true }] : [200, {}]));
  w.saveSupervisorsLS({ s0: { id: 's0', name: 'Here' } });
  const msg = await restore(w, s, file({ c1: ann({ _dbId: 1 }) }, { supervisors: { s0: { name: 'Old' }, s1: { id: 's1', name: 'Sup', _rowVersion: 'x' } },
    caregivers: { g1: { name: 'Giver', ssn: '***-**-1234', miloginPassword: '' } }, caseworkers: [{ id: 'w1', name: 'Worker', supervisor_id: 's1' }], signatures: [{ id: 'g', data: 'D' }] }));
  assert.deepStrictEqual(s.calls.map((c) => c.path), ['/supervisors', '/caregivers', '/caseworkers', '/signatures', '/homecare-clients/restore']);
  const [sup, cg, cw] = s.calls.map((c) => c.body);
  assert.ok(sup.only_if_missing && cg.only_if_missing && cw.only_if_missing && !('_rowVersion' in sup));
  assert.ok(!('ssn' in cg) && !('milogin_password' in cg), 'a masked SSN or empty password is not a value');
  assert.match(msg, /^Imported 1 client, plus 1 caseworker, 1 supervisor, 1 signature, 2 dated notes\./, 'a caregiver someone added meanwhile is not counted');
  assert.ok(s.reloaded && !w.getSupervisors().s1, 'shown from the server, never written here first');
});

test('nothing is restored when what is here cannot be loaded, or a restore is running', async () => {
  const { w, s } = app(); stub(w, '_refreshForBackup', async () => ['caseworkers']);
  assert.match(await restore(w, s, file({ c1: ann() })), /Nothing was restored\. The latest caseworkers/); assert.strictEqual(s.calls.length, 0);
  w._refreshForBackup = () => new Promise(() => {}); w._runRestore(w._parseBackupFile(JSON.stringify(file({ c1: ann() }))));
  assert.ok(w._hasUnsavedWork(), 'leaving asks first'); w._runRestore({ clients: {} }); assert.match(s.shown.pop(), /already running/);
});

test('ids go only to the database they came from, with a key that survives a rebuild', async () => {
  const go = async (here, x) => { const { w, s } = app(() => [200, { id: 1, notesAdded: 0 }]); w.eval(`_databaseId=${JSON.stringify(here)}`); await restore(w, s, file({ c5: ann({ _dbId: 5 }) }, Object.assign({ _apiBase: w.eval('API_BASE') }, x))); const b = posts(s)[0]; return [b.client.id, b.database_id, b.restore_key]; };
  assert.deepStrictEqual(await go('db-1', { _databaseId: 'db-1' }), [5, 'db-1', 'bk_db-1_5']);
  assert.deepStrictEqual(await go('db-2', { _databaseId: 'db-1' }), [undefined, undefined, 'bk_db-1_5'], 'same address, rebuilt database');
  assert.deepStrictEqual(await go('db-1', {}), [5, undefined, undefined], 'before 9.5: the server compares the people');
  assert.deepStrictEqual(await go('db-1', { _apiBase: 'other' }), [undefined, undefined, undefined]);
});

test('two people with one name in a file are both restored without a question', async () => {
  let id = 40;
  const { w, s } = app((p, b) => (b.create_new || !(b.not_ids || []).length ? [200, { id: ++id, notesAdded: 0 }] : [409, { code: 'same_name', candidates: [{ id: 41 }] }]));   // an older server ignores not_ids
  await restore(w, s, file({ c1: ann({ medicaidId: '1' }), c2: ann({ medicaidId: '2' }) }));
  const b = posts(s); assert.deepStrictEqual(b.map((x) => [x.not_ids, x.create_new]), [[undefined, undefined], [[41], undefined], [[41], true]]);
  assert.ok(!s.titles.some((t) => /person/.test(t)));
});

test('a namesake here: all candidates are offered, then a separate client, then skip', async () => {
  const srv = (p, b) => (b.create_new || b.target_id ? [200, { id: b.target_id || 50, notesAdded: 0 }] : [409, { code: 'same_name', candidates: [{ id: 8 }, { id: 9 }] }]);
  const run = async (answers) => { const { w, s } = app(srv); s.answers = answers; const m = await restore(w, s, file({ c1: ann() })); const b = posts(s)[1]; return [b && (b.target_id || b.create_new), m, s]; };
  assert.strictEqual((await run([false, true]))[0], 9);
  assert.strictEqual((await run([false, false, true]))[0], true);
  const [b, m, s] = await run([false, false, false]); assert.strictEqual(b, undefined);
  assert.match(m, /^Imported 0 of 1 client\.[^]*Skipped, as you chose: Ann Lee\.[^]*Nothing was written/); assert.deepStrictEqual(s.pushed[0].restore_last.failed, []);
});

test('a failure after the same-name question reaches the owner’s dashboard', async () => {
  const { w, s } = app((p, b) => (b.target_id ? [500, { error: 'boom' }] : [409, { code: 'same_name', candidates: [{ id: 8 }] }])); s.answers = [true];
  const m = await restore(w, s, file({ c1: ann() }));
  assert.strictEqual(s.done, 'Import INCOMPLETE'); assert.match(m, /Those records were not saved/);
  assert.deepStrictEqual([s.pushed.length, s.pushed[0].restore_last.total, s.pushed[0].restore_last.failed], [1, 1, ['client Ann Lee (boom)']]);
});

test('notes travel with the client; an older server gets them one by one', async () => {
  const N = [{ body: 'No answer', author: 'k', created_at: '2026-12-08' }];
  let r = app(() => [200, { id: 7, notesAdded: 1 }]); await restore(r.w, r.s, file({ c1: ann({ notesLog: N }) }));
  assert.deepStrictEqual(posts(r.s)[0].notes, N); assert.strictEqual(posts(r.s, /client-notes/).length, 0);
  r = app(() => [200, { id: 7 }]); await restore(r.w, r.s, file({ c1: ann({ notesLog: N }) })); assert.strictEqual(posts(r.s, /client-notes/).length, 1);
  r = app(() => [200, { id: 7, notesAdded: 1 }]); await restore(r.w, r.s, file({ c1: ann({ clientNotes: 'Old box' }) })); assert.deepStrictEqual(posts(r.s)[0].notes, [{ body: 'Old box', source: 'legacy' }]);
});
