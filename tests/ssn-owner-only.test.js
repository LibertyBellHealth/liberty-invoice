'use strict';
// Backups with full SSNs are the account owner's alone, and a number the server won't show says so.
const { test, after } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
after(() => loadApp().close());
const tick = () => new Promise((r) => setTimeout(r, 5));
const PW = 'correct horse battery';
const real = {};
function app(owner, reply) {
  const w = loadApp(); Object.keys(real).forEach((n) => { w[n] = real[n]; }); resetStorage(w);
  const s = { alerts: [], confirms: [], toasts: [], fetched: [], secrets: 0 };
  const stub = (n, f) => { if (!(n in real)) real[n] = w[n]; w[n] = f; };
  stub('isInvoiceAdmin', () => owner);
  stub('showAlert', (m) => s.alerts.push(m)); stub('showToast', (m) => s.toasts.push(m));
  stub('showConfirm', (m, ok, o) => s.confirms.push({ m, o }));
  stub('_backupSecrets', async () => { s.secrets++; throw new Error('stop here'); });
  stub('_refreshForBackup', async () => []); stub('logActivity', () => {});
  stub('fetch', async (u) => { s.fetched.push(String(u)); if (reply === 'down') throw new Error('offline'); return { ok: reply[0] < 400, status: reply[0], json: async () => reply[1] }; });
  w.eval("_apiToken='t';spToken='x'");
  w.saveProfilesLS({ 'Ann Lee': { clientName: 'Ann Lee', _dbId: 7, ssnLast4: '6789' } }); w._profilesCache = null;
  w.saveCaregiversLS({ cg1: { name: 'Casey', ssnLast4: '4321' } });
  return { w, s };
}

test('staff are offered the masked backup only; the owner is offered both', () => {
  for (const owner of [false, true]) {
    const { w, s } = app(owner); w.exportProfiles(); w.backupToOneDrive();
    assert.strictEqual(s.confirms.length, 2);
    for (const c of s.confirms) {
      assert.strictEqual(c.o.extraText, owner ? 'Include Full SSN' : ''); assert.match(c.o.okText, /Masked/);
      assert.strictEqual(/Only the account owner can include full SSNs/.test(c.m), !owner);
    }
  }
});

test('every way to make a full backup refuses staff before any SSN is read', async () => {
  const { w, s } = app(false);
  await w.doExportProfiles(true, PW); await w._doExportProfiles(true, { clientSsns: {}, missing: [] }, PW);
  assert.strictEqual(await w.doBackupToOneDrive(true, false, PW), null);
  assert.deepStrictEqual([s.secrets, s.fetched.length, s.alerts.length], [0, 0, 3]);
  s.alerts.forEach((m) => assert.match(m, /Only the account owner/));
  assert.strictEqual(await w.doBackupToOneDrive(true, true, PW), null); assert.strictEqual(s.alerts.length, 3, 'a silent one stays silent');
});

test('the owner still needs a password, and with one the full backup goes ahead', async () => {
  const { w, s } = app(true);
  await w.doExportProfiles(true, ''); assert.match(s.alerts.pop(), /locked with a password/); assert.strictEqual(s.secrets, 0);
  await assert.rejects(w.doExportProfiles(true, PW), /stop here/); assert.strictEqual(s.secrets, 1);
});

const FIELDS = [['client SSN', (w, i) => w._revealClientSsnField(i, 'Ann Lee'), { ssn: '123-45-6789' }],
  ['caregiver SSN', (w, i) => w._revealCgSsnField(i, 'cg1'), { ssn: '123-45-6789' }],
  ['MI Login password', (w, i) => w._revealMiloginField(i, 'cg1'), { milogin_password: '123-45-6789' }],
  ['MI Login Show button', (w, i) => w.revealMilogin(i.id, null, 'cg1'), { milogin_password: '123-45-6789' }]];
for (const [name, open, body] of FIELDS) {
  test(name + ': a refusal is said out loud, and a value still shows', async () => {
    for (const reply of [[503, { error: 'no log' }], 'down', [200, body]]) {
      const { w, s } = app(true, reply); w.eval('activeCgId="cg1"'); w._miloginStillCurrent = () => true;
      const i = w.document.createElement('input'); i.type = 'password'; i.id = 'secretBox'; w.document.body.appendChild(i);
      open(w, i); await tick();
      const good = reply[0] === 200;
      assert.strictEqual(i.value, good ? '123-45-6789' : ''); assert.strictEqual(s.toasts.length, good ? 0 : 1);
      if (!good) assert.match(s.toasts[0], /isn\u2019t shown/);
      if (/button/.test(name)) assert.strictEqual(i.type, good ? 'text' : 'password');
      i.remove();
    }
  });
}

test('nothing is said to someone who has signed out meanwhile', async () => {
  const { w, s } = app(true, [503, {}]); const i = w.document.createElement('input'); w.document.body.appendChild(i);
  w._revealCgSsnField(i, 'cg1'); w.eval('_authGen++'); await tick(); assert.strictEqual(s.toasts.length, 0); i.remove();
});
