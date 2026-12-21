'use strict';
// Release 7.9: a restore matches clients by id, never by name. A backup's ids are sent only if it was
// taken from this database; an older backup's same-name clients are put to the owner, one at a time.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const reply = (status, body) => Promise.resolve({ ok: status < 400, status, text: () => Promise.resolve(JSON.stringify(body)) });
const tick = (ms = 5) => new Promise((r) => setTimeout(r, ms));

function setup(w, server) {
  const calls = [], shown = [];
  w.fetch = (url, opt) => {
    const body = JSON.parse(opt.body); calls.push(body);
    return server(body, calls.length);
  };
  w.showToast = () => {}; w.loadProfilesAPI = () => {}; w.logActivity = () => {};
  ['renderSidebarClients', 'renderClientGrid', 'updateStats'].forEach((f) => { w[f] = () => {}; });
  w._restoreClientNotes = () => Promise.resolve();
  w._pushSettings = () => Promise.resolve();
  return { calls, shown };
}
async function importFile(w, payload, until) {
  w.importProfiles({ target: { files: [new w.File([JSON.stringify(payload)], 'b.json')], value: '' } });
  for (let i = 0; i < 200 && !until(); i++) await tick();
}

test('a new backup records which database its ids belong to', () => {
  const w = loadApp(); resetStorage(w);
  const b = w._buildBackupPayload(false);
  assert.strictEqual(b._apiBase, w.API_BASE);
  assert.strictEqual(w._parseBackupFile(JSON.stringify(b)).meta.apiBase, w.API_BASE);
});

test('restoreClientOnServer sends an id only when told to, and the owner\'s choice as target_id', async () => {
  const w = loadApp(); resetStorage(w);
  const sent = [];
  w.fetch = (u, o) => { sent.push(JSON.parse(o.body)); return reply(200, { id: 5 }); };
  await w.restoreClientOnServer('Ann Lee', { _dbId: 99 });
  await w.restoreClientOnServer('Ann Lee', { _dbId: 99 }, { id: 5 });
  await w.restoreClientOnServer('Ann Lee', {}, { targetId: 9 });
  assert.ok(!('id' in sent[0].client), 'the record\'s own _dbId is never trusted by itself');
  assert.strictEqual(sent[1].client.id, 5);
  assert.deepStrictEqual([sent[2].target_id, 'id' in sent[2].client], [9, false]);
});

test('a same-name answer comes back as candidates, not an error', async () => {
  const w = loadApp(); resetStorage(w);
  w.fetch = () => reply(409, { code: 'same_name', candidates: [{ id: 9 }] });
  const r = await w.restoreClientOnServer('Ann Lee', {});
  assert.deepStrictEqual(JSON.parse(JSON.stringify(r)), { sameName: [{ id: 9 }] });
  w.fetch = () => reply(409, { error: 'Another client already has the name', code: 'name_taken' });
  await assert.rejects(w.restoreClientOnServer('Ann Lee', {}), /already has the name/);
});

test('a backup of this database sends each client\'s id', async () => {
  const w = loadApp(); resetStorage(w);
  const { calls } = setup(w, () => reply(200, { id: 25 }));
  let done = false;
  w.showConfirm = (m, ok) => { if (/confirmed saved/.test(m)) done = true; if (typeof ok === 'function' && /already here/.test(m)) ok(); };
  await importFile(w, { _apiBase: w.API_BASE, clients: { 'Ann Lee': { clientName: 'Ann Lee', _dbId: 25 } } }, () => done);
  assert.ok(done);
  assert.strictEqual(calls[0].client.id, 25);
});

test('a backup of another database, or an older one, sends no ids', async () => {
  for (const marker of [{ _apiBase: 'https://other.example/api' }, {}]) {
    const w = loadApp(); resetStorage(w);
    const { calls } = setup(w, () => reply(200, { id: 25 }));
    let done = false;
    w.showConfirm = (m) => { if (/confirmed saved/.test(m)) done = true; };
    await importFile(w, Object.assign({ clients: { 'Ann Lee': { clientName: 'Ann Lee', _dbId: 25 } } }, marker), () => done);
    assert.ok(done && !('id' in calls[0].client), JSON.stringify(marker));
  }
});

test('the owner decides each same-name client: "Same person" restores into that client by id', async () => {
  const w = loadApp(); resetStorage(w);
  const { calls } = setup(w, (b) => b.target_id ? reply(200, { id: b.target_id }) :
    reply(409, { code: 'same_name', candidates: [{ id: 9, client_name: 'Ann Lee', dob: '1950-01-01', medicaid_id: 'M9', city: 'Flint' }] }));
  const shown = []; let done = false;
  w.showConfirm = (m, ok, o) => { shown.push(String(m)); if (/confirmed saved/.test(m)) { done = true; return; }
    if (o && o.title && /same person/.test(o.title)) ok(); };
  await importFile(w, { clients: { 'Ann Lee': { clientName: 'Ann Lee', dob: '02/02/1960', medicaidId: 'M1' } } }, () => done);
  assert.ok(done, shown.join(' | '));
  assert.deepStrictEqual(calls.map((c) => c.target_id || null), [null, 9]);
  const q = shown.find((m) => /can.t show they are the same person/.test(m));
  assert.match(q, /In the backup: Date of birth 02\/02\/1960 · Medicaid M1/);
  assert.match(q, /Here now: Date of birth 01\/01\/1950 · Medicaid M9 · Flint/);
});

test('"Not the same" skips the client, writes nothing more, and the summary names it', async () => {
  const w = loadApp(); resetStorage(w);
  const { calls } = setup(w, () => reply(409, { code: 'same_name', candidates: [{ id: 9, client_name: 'Ann Lee' }] }));
  const shown = []; let done = false;
  w.showConfirm = (m, ok, o) => { shown.push(String(m)); if (o && o.title && /Import/.test(o.title)) { done = true; return; }
    if (o && /same person/.test(o.title || '')) o.onCancel(); };
  await importFile(w, { clients: { 'Ann Lee': { clientName: 'Ann Lee' } } }, () => done);
  assert.strictEqual(calls.length, 1);
  const sum = shown[shown.length - 1];
  assert.match(sum, /not the same person as the client here with that name: Ann Lee/);
  assert.match(sum, /^Imported 0 of 1 client\./);
  assert.match(sum, /Nothing was written to the database\./);
});

test('a masked SSN is filled only from the same client by id, never from a namesake', async () => {
  const w = loadApp(); resetStorage(w);
  w.saveProfilesLS({ 'Ann Lee': { clientName: 'Ann Lee', _dbId: 9, ssn: '111-22-3333' } });
  const { calls } = setup(w, () => reply(200, { id: 9 }));
  let done = false;
  w.showConfirm = (m, ok) => { if (/confirmed saved/.test(m)) done = true; if (typeof ok === 'function' && /already here/.test(m)) ok(); };
  await importFile(w, { clients: { 'Ann Lee': { clientName: 'Ann Lee', _dbId: 25, ssn: '***-**-3333' } } }, () => done);
  assert.ok(done && !('ssn' in calls[0].client), 'an older backup, so no id, so no SSN from the namesake');
});
