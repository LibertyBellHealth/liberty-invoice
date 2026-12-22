// Full backups (real SSNs + MI Login passwords) are written only password-encrypted.
const test = require('node:test');
const assert = require('node:assert');
const { webcrypto } = require('node:crypto');
const { loadApp } = require('./harness');

function app() {
  const w = loadApp();
  // jsdom lacks WebCrypto/TextEncoder; browsers have both.
  Object.defineProperty(w, 'crypto', { value: webcrypto, configurable: true });
  w.TextEncoder = TextEncoder; w.TextDecoder = TextDecoder;
  w.btoa = (s) => Buffer.from(s, 'binary').toString('base64');
  w.atob = (s) => Buffer.from(s, 'base64').toString('binary');
  w.eval('_BACKUP_KDF_ITER = 1000;');   // keep the test fast; production uses 600k
  return w;
}
const SECRET = JSON.stringify({ clients: { 'Pat Demo': { ssn: '123-45-6789' } } });

test('encrypted backup round-trips with the right password', async () => {
  const w = app();
  const text = await w._encryptBackup(SECRET, 'correct horse battery');
  assert.ok(!text.includes('123-45-6789'), 'SSN visible in the encrypted file');
  assert.ok(!text.includes('Pat Demo'), 'client name visible in the encrypted file');
  const env = JSON.parse(text);
  assert.ok(w._isEncryptedBackup(env));
  assert.strictEqual(await w._decryptBackup(env, 'correct horse battery'), SECRET);
});

test('the wrong password is rejected, not decoded into garbage', async () => {
  const w = app();
  const env = JSON.parse(await w._encryptBackup(SECRET, 'correct horse battery'));
  await assert.rejects(w._decryptBackup(env, 'wrong password!!'), (e) => e.wrongPassword === true);
});

test('each backup uses a fresh salt and IV', async () => {
  const w = app();
  const a = JSON.parse(await w._encryptBackup(SECRET, 'same password 1'));
  const b = JSON.parse(await w._encryptBackup(SECRET, 'same password 1'));
  assert.notStrictEqual(a.salt, b.salt); assert.notStrictEqual(a.iv, b.iv); assert.notStrictEqual(a.ct, b.ct);
});

test('a plain masked backup is not mistaken for an encrypted one', () => {
  const w = app();
  assert.strictEqual(w._isEncryptedBackup({ clients: {} }), false);
  assert.strictEqual(w._isEncryptedBackup(null), false);
});

test('a full OneDrive backup refuses to run without a password', async () => {
  const w = app();
  let uploaded = false;
  w._oneDrivePut = () => { uploaded = true; return Promise.resolve({ ok: true, json: () => ({}) }); };
  const realAlert = w.showAlert; w.showAlert = () => {};
  const r = await w.doBackupToOneDrive(true, true, undefined);
  w.showAlert = realAlert;
  assert.strictEqual(r, null); assert.strictEqual(uploaded, false);
});

test('a full OneDrive backup uploads ciphertext, never the plain SSN', async () => {
  const w = app();
  w.eval('spToken = "tok";');
  w._refreshForBackup = async () => [];
  w._store.setItem('lhca_clients', JSON.stringify({ c1: { _name: 'Pat Demo', clientName: 'Pat Demo', invoices: [] } })); w._profilesCache = null;
  w._fetchMiloginForBackup = async () => ({ creds: { 7: { username: 'agency', password: 'S3cret!' } }, failed: [] });
  w._fetchSsnForBackup = async () => ({ ssns: { 7: '987-65-4321' }, failed: [] });
  w._fetchClientSsnsForBackup = async () => ({ ssns: { c1: '123-45-6789' }, failed: [] });
  let body = null, path = null;
  w._oneDrivePut = (p, content) => { path = p; body = content; return Promise.resolve({ ok: true, json: () => ({ id: 'f', size: Buffer.byteLength(content) }) }); };
  await w.doBackupToOneDrive(true, true, 'correct horse battery');
  assert.ok(body, 'nothing uploaded');
  assert.ok(/_FULL\.json$/.test(path));
  for (const s of ['123-45-6789', '987-65-4321', 'S3cret!', 'Pat Demo']) assert.ok(!body.includes(s), s + ' leaked into the uploaded file');
  const plain = await w._decryptBackup(JSON.parse(body), 'correct horse battery');
  assert.ok(plain.includes('123-45-6789'), 'the locked file does not actually hold the SSN for restore');
});

test('restoring a locked file asks for the password, then imports the decrypted backup', async () => {
  const w = app();
  const text = await w._encryptBackup(JSON.stringify({ clients: { 'Rae Demo': { name: 'Rae Demo', invoices: [] } } }), 'correct horse battery');
  const asked = []; let imported = null; const imports = [];
  w._askBackupPassword = (opts, cb) => { asked.push(opts.message); cb(asked.length === 1 ? 'wrong password!!' : 'correct horse battery'); };
  w._importProfilesRaw = (raw) => { imports.push(raw); imported = raw; };
  w.FileReader = function () { this.readAsText = () => this.onload({ target: { result: text } }); };
  w.importProfiles({ target: { files: [{}], value: 'x' } });
  for (let i = 0; i < 50 && !imported; i++) await new Promise((r) => setTimeout(r, 10));
  assert.strictEqual(asked.length, 2, 'a wrong password should re-ask');
  assert.ok(/didn.t unlock/.test(asked[1]));
  assert.strictEqual(imports.length, 1, 'a wrong password must import nothing');
  assert.ok(imported && imported.includes('Rae Demo'));
});

test('a downloaded full export is the locked file, never plain JSON', async () => {
  const w = app();
  w._store.setItem('lhca_clients', JSON.stringify({ c1: { _name: 'Pat Demo', clientName: 'Pat Demo', invoices: [] } })); w._profilesCache = null;
  let written = null;
  w.Blob = function (parts) { written = parts.join(''); };
  w.URL.createObjectURL = () => 'blob:x'; w.URL.revokeObjectURL = () => {};
  const realConfirm = w.showConfirm; w.showConfirm = () => {};
  await w._doExportProfiles(true, { clientSsns: { c1: '123-45-6789' }, missing: [] }, 'correct horse battery');
  w.showConfirm = realConfirm;
  assert.ok(written, 'nothing downloaded');
  assert.ok(!written.includes('123-45-6789') && !written.includes('Pat Demo'), 'plain PHI in the downloaded file');
  assert.ok((await w._decryptBackup(JSON.parse(written), 'correct horse battery')).includes('123-45-6789'));
});
