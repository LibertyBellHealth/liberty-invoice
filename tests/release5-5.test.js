'use strict';
// Release 5.5: secrets are sent only when typed, dropped from memory once saved, and never written by a
// reply that arrives after sign-out. Task deletes carry the version they read.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const wait = (ms) => new Promise((r) => setTimeout(r, ms || 10));
const res = (status, body) => Promise.resolve({ ok: status < 400, status, json: () => Promise.resolve(body), text: () => Promise.resolve(JSON.stringify(body)) });

test('a revealed secret is not "typed"; an edited one is', () => {
  const w = loadApp();
  const el = w.document.createElement('input');
  w._showFetched(el, '123-45-6789');
  assert.strictEqual(w._typedSecret(el), '', 'opening and saving must not re-send the SSN');
  el.value = '987-65-4321';
  assert.strictEqual(w._typedSecret(el), '987-65-4321');
  const fresh = w.document.createElement('input'); fresh.value = ' 111-22-3333 ';
  assert.strictEqual(w._typedSecret(fresh), '111-22-3333');
  assert.strictEqual(w._typedSecret(null), '');
});

test('a reply that arrives after sign-out never fills the field', async () => {
  const w = loadApp(); resetStorage(w);
  w.saveProfilesLS({ 'Ann Lee': { clientName: 'Ann Lee', _dbId: 7, ssnLast4: '6789' } });
  let release; w.fetch = () => new Promise((r) => { release = () => r({ ok: true, json: () => Promise.resolve({ ssn: '123-45-6789' }) }); });
  const inp = w.document.createElement('input'); w.document.body.appendChild(inp);
  w._revealClientSsnField(inp, 'Ann Lee');
  w.eval('_authGen++');               // what sign-out / idle timeout does
  release(); await wait();
  assert.strictEqual(inp.value, '');
});

test('the same holds for a caregiver SSN and MI Login password', async () => {
  const w = loadApp(); resetStorage(w);
  const releases = [];
  w.fetch = (url) => new Promise((r) => releases.push(() => r({ ok: true, json: () => Promise.resolve({ ssn: '123-45-6789', milogin_password: 'pw' }) })));
  w.stillOn = () => true;
  const a = w.document.createElement('input'), b = w.document.createElement('input');
  w._revealCgSsnField(a, 'cg1'); w._revealMiloginField(b, 'cg1');
  w.eval('_authGen++');
  releases.forEach((f) => f()); await wait();
  assert.deepStrictEqual([a.value, b.value], ['', '']);
});

test('after a client save confirms an SSN, it is dropped from memory and not sent again', async () => {
  const w = loadApp(); resetStorage(w);
  const prof = { clientName: 'Ann Lee', _dbId: 7, _rowVersion: '00000000000000AA', invoices: [] };
  prof._base = w._clientBase('Ann Lee', prof);
  w.saveProfilesLS({ 'Ann Lee': prof });
  w._store.setItem('lhca_id_map', JSON.stringify({ 'Ann Lee': 7 }));
  const posts = [];
  w.fetch = (url, opt) => { if (opt && opt.method === 'POST') { posts.push(JSON.parse(opt.body)); return res(200, { id: 7, row_version: '00000000000000AB' }); } return res(200, []); };
  const all = w.getProfiles(); all['Ann Lee'].ssn = '123-45-6789'; w.saveProfilesLS(all);
  await w.saveProfileSP('Ann Lee', w.getProfiles()['Ann Lee'], true);
  assert.strictEqual(posts[0].ssn, '123-45-6789');
  assert.ok(!w.getProfiles()['Ann Lee'].ssn, 'still held in memory after the server confirmed it');
  const all2 = w.getProfiles(); all2['Ann Lee'].phone = '555'; w.saveProfilesLS(all2);
  await w.saveProfileSP('Ann Lee', w.getProfiles()['Ann Lee'], true);
  assert.ok(!('ssn' in posts[1]), 'the SSN went out again with an unrelated edit');
});

test('a task delete sends the version it read; a 409 brings the task back instead of retrying', async () => {
  const w = loadApp(); resetStorage(w);
  const urls = []; let reloads = 0, toast = '';
  w.loadTasksAPI = () => { reloads++; };
  w.showToast = (m) => { toast = m; };
  w.fetch = (url, opt) => { urls.push(String(url)); return res(409, { error: 'changed' }); };
  w.deleteTaskAPI(12, '00000000000000AA');
  await wait();
  assert.match(urls[0], /\/tasks\/12\?expected_version=00000000000000AA$/);
  assert.strictEqual(reloads, 1);
  assert.match(toast, /changed by someone else/);
});
