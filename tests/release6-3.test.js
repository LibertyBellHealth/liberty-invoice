'use strict';
// Release 6.3 (front end): owner-only "Needs attention" rows; weekly backup and restore results recorded
// on the server so they show from any computer.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const wait = (ms) => new Promise((r) => setTimeout(r, ms || 10));
const res = (status, body) => Promise.resolve({ ok: status < 400, status, json: () => Promise.resolve(body) });

function dashApp(email, items) {
  const w = loadApp(); resetStorage(w);
  w.isInvoiceAdmin = () => email === 'tommy@mybellcare.com';
  const calls = [];
  w.fetch = (url, opt) => { calls.push(String(url)); return /\/attention$/.test(url) ? res(200, { items }) : res(200, {}); };
  let box = w.document.getElementById('dashOwnerAtt');
  if (!box) { box = w.document.createElement('div'); box.id = 'dashOwnerAtt'; w.document.body.appendChild(box); }
  box.innerHTML = '';
  return { w, calls, box };
}

test('the owner sees each problem with what to do about it', async () => {
  const { w, box } = dashApp('tommy@mybellcare.com', [
    { kind: 'invoice', title: 'Invoice email not confirmed', detail: 'Ann Lee · 2026-11' },
    { kind: 'backup', title: 'Weekly backup failed', detail: 'token expired' },
    { kind: 'restore', title: 'Restore incomplete', detail: '1 client(s)' },
    { kind: 'birthday', title: 'Birthday email failed', detail: '<b>x</b>', personKind: 'caregiver', id: 'cg1' }]);
  await w.loadOwnerAttention(); await wait();
  const t = box.textContent;
  for (const s of ['Invoice email not confirmed', 'Open Billing', 'Weekly backup failed', 'Back up now', 'Restore incomplete', 'Dismiss', 'Open'])
    assert.ok(t.includes(s), s);
  assert.ok(!box.innerHTML.includes('<b>x</b>'), 'details must be escaped');
});

test('staff never ask for, or see, the owner rows', async () => {
  const { w, calls, box } = dashApp('staff@mybellcare.com', [{ kind: 'backup', title: 'Weekly backup failed', detail: '' }]);
  box.innerHTML = 'left over';
  await w.loadOwnerAttention(); w.renderOwnerAttention(); await wait();
  assert.ok(!calls.some((u) => /\/attention/.test(u)));
  assert.strictEqual(box.textContent, '');
});

test('a failed check says so instead of showing an empty, all-clear box', async () => {
  const { w, box } = dashApp('tommy@mybellcare.com', []);
  w.fetch = () => res(500, {});
  await w.loadOwnerAttention(); await wait();
  assert.match(box.textContent, /Couldn’t check/);
});

test('dismissing an incomplete restore clears it on the server', async () => {
  const w = loadApp(); resetStorage(w);
  const pushed = [];
  w._pushSettings = (o) => { pushed.push(o); return Promise.resolve(); };
  w.loadOwnerAttention = () => Promise.resolve();
  w.ownerAttDismissRestore(); await wait();
  assert.deepStrictEqual(JSON.parse(JSON.stringify(pushed)), [{ restore_last: null }]);
});

test('the weekly backup records success and failure on the server', async () => {
  const w = loadApp(); resetStorage(w);
  const pushed = [];
  w._pushSettings = (o) => { pushed.push(JSON.parse(JSON.stringify(o))); return Promise.resolve(); };
  w.eval("spToken='x'");
  w.saveProfilesLS({ 'Ann Lee': { clientName: 'Ann Lee' } });
  w.pruneOldOneDriveBackups = async () => {}; w.renderOneDriveBackupBanner = () => {};
  w.doBackupToOneDrive = async () => {};
  w.localStorage.removeItem('lhca_last_onedrive_backup');
  await w.maybeAutoBackupOneDrive();
  assert.ok(pushed[0].backup_last_ok && pushed[0].backup_last_ok.at);
  w.doBackupToOneDrive = async () => { throw new Error('OneDrive said no'); };
  w.localStorage.removeItem('lhca_last_onedrive_backup');
  await w.maybeAutoBackupOneDrive();
  assert.strictEqual(pushed[1].backup_last_fail.error, 'OneDrive said no');
});

test('a restore records its result on the server, naming what failed', async () => {
  const w = loadApp(); resetStorage(w);
  const shown = [], pushed = [];
  w._pushSettings = (o) => { pushed.push(JSON.parse(JSON.stringify(o))); return Promise.resolve(); };
  w.showConfirm = (msg, ok) => { shown.push(String(msg)); if (typeof ok === 'function' && /already here/.test(msg)) ok(); };
  w.showAlert = (m) => shown.push(String(m));
  w.showToast = () => {}; w.loadProfilesAPI = () => {}; w.logActivity = () => {};
  w.restoreClientOnServer = (name) => name === 'Bad One' ? Promise.reject(new Error('refused')) : Promise.resolve({});
  w.importProfiles({ target: { files: [new w.File([JSON.stringify({ clients: { 'Ann Lee': { clientName: 'Ann Lee' }, 'Bad One': { clientName: 'Bad One' } } })], 'b.json')], value: '' } });
  for (let i = 0; i < 80 && !pushed.length; i++) await wait(5);
  assert.strictEqual(pushed.length, 1, shown.join(' | '));
  assert.strictEqual(pushed[0].restore_last.total, 2);
  assert.deepStrictEqual(pushed[0].restore_last.failed, ['client Bad One (refused)']);
});
