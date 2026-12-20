'use strict';
// Release 2 (ChatGPT code review): late loads, storage, backup, deleted records, restore, conflicts.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const tick = () => new Promise((r) => setTimeout(r, 0));
const settle = async () => { for (let i = 0; i < 8; i++) await tick(); };
const ok = (body, status) => Promise.resolve({ ok: true, status: status || 200, json: () => Promise.resolve(body), text: () => Promise.resolve('') });
const fail = (status) => Promise.resolve({ ok: false, status, json: () => Promise.resolve({}), text: () => Promise.resolve('') });

function app() {
  const w = loadApp();
  resetStorage(w);
  w.eval('_savesInFlight = 0; _invConflictAsked = {};');
  w._showSaveStatus = () => {};
  w.showConfirm = () => {};
  return w;
}
// One client row as /homecare-clients-with-invoices returns it.
const serverClient = (name, note) => ({ id: 5, client_name: name, client_notes: note || '', client_status: 'active', invoices: [] });

// Profiles load that answers only when released.
function heldProfilesLoad(w, rows) {
  let release;
  const gate = new Promise((r) => { release = r; });
  w.fetch = (url) => {
    if (/homecare-clients-with-invoices/.test(String(url))) return gate.then(() => ok(rows));
    return ok([]);
  };
  return () => release();
}

test('a load that answers after sign-out writes nothing back', async () => {
  const w = app();
  w.eval('spToken = "tok";');
  const release = heldProfilesLoad(w, [serverClient('Jane Doe')]);
  const p = w.loadProfilesAPI();
  w.clearPHIFromStorage();
  release();
  await p; await settle();
  assert.strictEqual(w.localStorage.getItem('lhca_profiles'), null, 'client data came back after sign-out');
  assert.strictEqual(w.localStorage.getItem('lhca_last_synced'), null);
});

test('a load that overlapped a save that started AND finished is dropped', async () => {
  const w = app();
  w.eval('spToken = "tok";');
  w.saveProfilesLS({ 'Jane Doe': { clientName: 'Jane Doe', clientNotes: 'new', invoices: [] } });
  const release = heldProfilesLoad(w, [serverClient('Jane Doe', 'old')]);
  const p = w.loadProfilesAPI();
  // A whole save happens while the load is out: counter goes up and back down.
  w._trackRosterSave(Promise.resolve());
  await settle();
  assert.strictEqual(w.eval('_savesInFlight'), 0);
  release();
  await p; await settle();
  assert.strictEqual(w.getProfiles()['Jane Doe'].clientNotes, 'new', 'the pre-save answer reverted the saved note');
});

test('a load with nothing in between still applies', async () => {
  const w = app();
  w.eval('spToken = "tok";');
  const release = heldProfilesLoad(w, [serverClient('Jane Doe', 'from server')]);
  const p = w.loadProfilesAPI();
  release();
  await p; await settle();
  assert.strictEqual(w.getProfiles()['Jane Doe'].clientNotes, 'from server');
  assert.ok(w.localStorage.getItem('lhca_last_synced'));
});

test('a full browser store does not count as synced', async () => {
  const w = app();
  w.eval('spToken = "tok";');
  w.fetch = (url) => (/homecare-clients-with-invoices/.test(String(url)) ? ok([serverClient('Jane Doe')]) : ok([]));
  const real = w.Storage.prototype.setItem;
  w.Storage.prototype.setItem = function (k, v) {
    if (k === 'lhca_profiles') { const e = new Error('quota'); e.name = 'QuotaExceededError'; throw e; }
    return real.call(this, k, v);
  };
  try {
    assert.strictEqual(w.saveProfilesLS({ A: {} }), false);
    await w.loadProfilesAPI(); await settle();
  } finally { w.Storage.prototype.setItem = real; }
  assert.strictEqual(w.localStorage.getItem('lhca_last_synced'), null, '"Last synced" was stamped on data the browser threw away');
  assert.strictEqual(w.saveProfilesLS({ A: {} }), true);
});

test('the invoice baseline is a short hash, and old full-text baselines still match', () => {
  const w = app();
  const inv = { billingPeriod: '2026-11', status: 'draft', invoiceNote: '', data: { tasks: { a: 1 }, big: 'x'.repeat(4000) } };
  const sig = w._invoiceSig(inv);
  assert.ok(sig.length < 20, 'baseline is ' + sig.length + ' chars');
  inv._synced = sig; assert.strictEqual(w._invoiceSynced(inv), true);
  inv._synced = w._invoiceSigRaw(inv); assert.strictEqual(w._invoiceSynced(inv), true, 'an existing cache would resend every invoice');
  inv.status = 'submitted'; assert.strictEqual(w._invoiceSynced(inv), false);
  inv._synced = w._invoiceSig(inv); inv.data.big = 'y'; assert.strictEqual(w._invoiceSynced(inv), false);
});

test('restore sends each backup client to the server, which decides what is missing', async () => {
  const w = app();
  w.saveProfilesLS({ 'Jane Doe': { clientName: 'Jane Doe', phone: '555-NEW', county: '', invoices: [] } });
  const realFetch = w.fetch, realLoad = w.loadProfilesAPI, realConfirm = w.showConfirm;
  const sent = []; let reloaded = 0, confirmText = '';
  try {
    w.loadProfilesAPI = () => { reloaded++; };
    w.fetch = (url, opt) => {
      if (/homecare-clients\/restore$/.test(url)) {
        sent.push(JSON.parse(opt.body));
        const body = { id: 5, created: false, filled: ['county'], invoicesAdded: [], invoicesSkipped: [] };
        return Promise.resolve({ ok: true, status: 200, text: () => Promise.resolve(JSON.stringify(body)) });
      }
      return ok([]);
    };
    w.showConfirm = (msg, onOk) => { confirmText += msg + '\n'; if (onOk) onOk(); };
    const file = JSON.stringify({ clients: { 'Jane Doe': { clientName: 'Jane Doe', phone: '555-OLD', county: 'Wayne', invoices: [] } } });
    w.importProfiles({ target: { files: [new w.Blob([file])], value: 'x' } });
    for (let i = 0; i < 60 && !/confirmed saved/.test(confirmText); i++) await tick();
    assert.strictEqual(sent.length, 1);
    assert.strictEqual(sent[0].client.client_name, 'Jane Doe');
    assert.strictEqual(sent[0].client.county, 'Wayne');
    assert.strictEqual(w.getProfiles()['Jane Doe'].phone, '555-NEW', 'the browser must not merge the backup into its own copy');
    assert.strictEqual(reloaded, 1, 'after a restore the app reloads what the server now has');
    assert.match(confirmText, /kept/);
    assert.match(confirmText, /confirmed saved/);
  } finally { w.fetch = realFetch; w.loadProfilesAPI = realLoad; w.showConfirm = realConfirm; }
});

// A client whose row was deleted on the server: the update 404s.
function deletedClient(w) {
  w.saveProfilesLS({ 'Jane Doe': { clientName: 'Jane Doe', _dbId: 11, invoices: [] } });
  w.localStorage.setItem('lhca_id_map', JSON.stringify({ 'Jane Doe': 11 }));
  const s = { creates: 0 };
  w.fetch = (url, opt) => {
    const m = (opt && opt.method) || 'GET';
    if (m === 'POST') {
      const b = JSON.parse(opt.body || '{}');
      if (b.id) return fail(404);
      s.creates++; return ok({ id: 88, row_version: 'AA' });
    }
    return ok([]);
  };
  return s;
}

test('an ordinary save never silently re-creates a client someone deleted', async () => {
  const w = app();
  const s = deletedClient(w);
  let asked = 0;
  w.showConfirm = (msg, onOk, opts) => { asked++; opts.onExtra(); };   // "Leave deleted"
  const err = await Promise.resolve(w.saveProfileSP('Jane Doe', w.getProfiles()['Jane Doe'], true)).catch((e) => e);
  await settle();
  assert.strictEqual(asked, 1, 'the user was not asked');
  assert.strictEqual(s.creates, 0, 'the deleted client was brought back');
  assert.ok(err && err.isDeleted);
  assert.strictEqual(w.getProfiles()['Jane Doe'], undefined, 'the deleted client should leave this browser too');
});

test('choosing "Restore client" re-creates it', async () => {
  const w = app();
  const s = deletedClient(w);
  w.showConfirm = (msg, onOk) => onOk();
  await Promise.resolve(w.saveProfileSP('Jane Doe', w.getProfiles()['Jane Doe'], true)).catch(() => {});
  await settle();
  assert.strictEqual(s.creates, 1);
  assert.strictEqual(JSON.parse(w.localStorage.getItem('lhca_id_map'))['Jane Doe'], 88);
});

test('closing the deleted-client question any other way still ends the save', async () => {
  const w = app();
  deletedClient(w);
  const modal = w.document.getElementById('confirmModal') ||
    w.document.body.appendChild(Object.assign(w.document.createElement('div'), { id: 'confirmModal' }));
  w.showConfirm = () => { modal.classList.add('open'); };
  const p = Promise.resolve(w.saveProfileSP('Jane Doe', w.getProfiles()['Jane Doe'], true)).catch((e) => e);
  await settle();
  modal.classList.remove('open');   // Escape / backdrop
  const res = await Promise.race([p, new Promise((r) => setTimeout(() => r('HUNG'), 200))]);
  assert.notStrictEqual(res, 'HUNG', 'the save never finished, which blocks every later reload');
  await settle();
  assert.strictEqual(w.eval('_savesInFlight'), 0);
});

test('invoice sync falls back to the client record id, and never reports a skipped write as saved', async () => {
  const w = app();
  const posts = [];
  w.fetch = (url, opt) => { if ((opt && opt.method) === 'POST') { posts.push(JSON.parse(opt.body)); return ok({ id: 3, row_version: 'BB' }); } return ok([]); };
  const data = { _dbId: 42, invoices: [{ billingPeriod: '2026-11', status: 'draft', data: {} }] };
  await w.syncNewInvoices('Jane Doe', data);
  assert.strictEqual(posts.length, 1, 'the invoice was skipped because the id map had no entry');
  assert.strictEqual(String(posts[0].homecare_client_id), '42');

  const orphan = { invoices: [{ billingPeriod: '2026-12', status: 'draft', data: {} }] };
  await assert.rejects(w.syncNewInvoices('Nobody', orphan), /no database record/);
  await w.syncNewInvoices('Nobody', { invoices: [] });   // nothing pending: fine
});

test('the backup carries tasks and says when a dataset could not be refreshed', async () => {
  const w = app();
  w.saveTodos([{ id: 'td_1', text: 'Call caseworker' }]);
  const pl = w._buildBackupPayload(false);
  assert.strictEqual(pl.tasks.length, 1);
  assert.match(w._backupCounts(pl), /1 tasks/);

  w.eval('spToken = "tok";');
  w.fetch = (url) => (/\/tasks/.test(String(url)) ? fail(500) : ok([]));
  const realErr = w.showDbError; w.showDbError = () => {};
  const stale = await w._refreshForBackup();
  w.showDbError = realErr;
  assert.ok(stale.includes('tasks'), 'a failed task load went unnoticed: ' + JSON.stringify(stale));
  assert.ok(!stale.includes('caregivers'));
});

test('a backup over 4 MB goes up in pieces instead of failing', async () => {
  const w = app();
  w.TextEncoder = TextEncoder;   // jsdom's window lacks it; browsers have it
  w.eval('spToken = "tok";');
  const calls = [];
  w.fetch = (url, opt) => {
    calls.push(((opt && opt.method) || 'GET') + ' ' + String(url));
    if (/createUploadSession/.test(url)) return ok({ uploadUrl: 'https://upload.example/abc' });
    return ok({ id: 'f' }, 202);
  };
  const big = 'x'.repeat(5 * 1024 * 1024);
  const r = await w._oneDrivePut('Liberty Home Care Backups/b.json', big, big.length);
  assert.ok(r.ok);
  assert.ok(calls.some((c) => /createUploadSession/.test(c)));
  assert.strictEqual(calls.filter((c) => /upload\.example/.test(c)).length, 2);
});

test('a task edit sends the version it was read at; a 409 is shown without a Retry', async () => {
  const w = app();
  let body = null, retry = 'unset';
  w._showSaveStatus = (state, label, onRetry) => { if (state === 'failed') retry = onRetry; };
  const realLoad = w.loadTasksAPI; w.loadTasksAPI = () => {};
  w.fetch = (url, opt) => { if ((opt && opt.method) === 'POST') { body = JSON.parse(opt.body); return fail(409); } return ok([]); };
  const todo = { id: 'td_1', dbId: 7, text: 'x', rowVersion: '00000000000007D1' };
  w.saveTodos([todo]);
  const err = await w.saveTaskAPI(todo).catch((e) => e);
  assert.strictEqual(body.expected_version, '00000000000007D1');
  assert.ok(err && err.isConflict);
  await settle(); w.loadTasksAPI = realLoad;
  assert.strictEqual(retry, null, 'Retry would just resend the stale edit');
});

test('a saved task keeps the version the server returns', async () => {
  const w = app();
  w.fetch = (url, opt) => ((opt && opt.method) === 'POST' ? ok({ id: 7, row_version: '00000000000007D2' }) : ok([]));
  const todo = { id: 'td_1', dbId: 7, text: 'x', rowVersion: '00000000000007D1' };
  w.saveTodos([todo]);
  await w.saveTaskAPI(todo);
  assert.strictEqual(w.getTodos()[0].rowVersion, '00000000000007D2');
});

test('an invoice conflict asks which copy wins, once', async () => {
  const w = app();
  w.saveProfilesLS({ 'Jane Doe': { clientName: 'Jane Doe', _dbId: 5, invoices: [
    { billingPeriod: '2026-11', status: 'draft', dbId: 9, _conflict: true, _conflictVersion: 'CC', data: {} }] } });
  w.fetch = () => ok([{ id: 9, billing_period: '2026-11', status: 'submitted' }]);
  const asked = [];
  w.showConfirm = (msg, onOk, opts) => { asked.push({ msg, opts }); };
  w._offerInvoiceConflict('Jane Doe', ['2026-11'], 5);
  w._offerInvoiceConflict('Jane Doe', ['2026-11'], 5);
  await settle();
  assert.strictEqual(asked.length, 1);
  assert.match(asked[0].msg, /Submitted/);
  let picked = null;
  const realResolve = w.resolveInvoiceConflict;
  w.resolveInvoiceConflict = (n, p, keep) => { picked = keep; };
  asked[0].opts.onExtra();
  w.resolveInvoiceConflict = realResolve;
  assert.strictEqual(picked, 'mine');
});

test('two quick edits of one task go out in order, the second with the first one\'s new version', async () => {
  const w = app();
  const sent = [];
  let n = 0;
  w.fetch = (url, opt) => {
    if ((opt && opt.method) !== 'POST') return ok([]);
    const b = JSON.parse(opt.body); sent.push(b.expected_version);
    n++; const v = '000000000000000' + n;
    return new Promise((res) => setTimeout(() => res({ ok: true, status: 200, json: () => Promise.resolve({ id: 7, row_version: v }) }), 5));
  };
  const todo = { id: 'td_9', dbId: 7, text: 'x', rowVersion: '0000000000000000' };
  w.saveTodos([todo]);
  await Promise.all([w.saveTaskAPI(Object.assign({}, todo, { done: true })), w.saveTaskAPI(Object.assign({}, todo, { done: false }))]);
  assert.deepStrictEqual(sent, ['0000000000000000', '0000000000000001'], 'both edits carried the same version: ' + JSON.stringify(sent));
});
