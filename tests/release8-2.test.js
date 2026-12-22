'use strict';
// Release 8.2: Save buttons say "Saved" only once the server has the change, and a repeat data load joins
// the one already on its way instead of fetching again.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
const tick = (ms) => new Promise((r) => setTimeout(r, ms || 0));

function deferred() { let res, rej; const p = new Promise((a, b) => { res = a; rej = b; }); return { p, res, rej }; }

test('a Save button waits for the server: Saving…, then Saved ✓', async () => {
  const w = loadApp(); resetStorage(w);
  const b = w.document.createElement('button'); b.textContent = 'Save Changes';
  const d = deferred();
  w._savedWhenDone(b, d.p, 'Save Changes');
  await tick();
  assert.strictEqual(b.textContent, 'Saving\u2026', 'it claimed success before the server answered');
  d.res({}); await tick();
  assert.strictEqual(b.textContent, 'Saved \u2713');
});

test('a failed save never shows Saved', async () => {
  const w = loadApp(); resetStorage(w);
  const b = w.document.createElement('button'); b.textContent = 'Save Invoice';
  const d = deferred();
  w._savedWhenDone(b, d.p, 'Save Invoice');
  d.rej(new Error('HTTP 500')); await tick();
  assert.strictEqual(b.textContent, 'Save Invoice');
});

test('agency settings: "Saved" waits for the server, and a refusal never shows it', async () => {
  const w = loadApp(); resetStorage(w);
  w.document.body.insertAdjacentHTML('beforeend', '<span id="agencyStatus"></span>');
  w.ffCheck = () => true; w.showAlert = () => {};
  let d = deferred(); w._pushSettings = () => d.p;
  w.saveAgencyFromSettings();
  const s = w.document.getElementById('agencyStatus');
  await tick();
  assert.strictEqual(s.textContent, 'Saving\u2026');
  d.res({}); await tick(); assert.strictEqual(s.textContent, 'Saved \u2713');
  d = deferred(); w._pushSettings = () => d.p;
  w.saveAgencyFromSettings(); d.rej(new Error('HTTP 403')); await tick(5);
  assert.notStrictEqual(s.textContent, 'Saved \u2713');
});

function countingFetch(w) {
  const calls = []; const pend = [];
  w.fetch = (url, opt) => { calls.push(String(url).replace(w.API_BASE, '')); const d = deferred(); pend.push(d);
    return d.p; };
  const settle = () => pend.splice(0).forEach((d) => d.res({ ok: true, status: 200, json: () => Promise.resolve([]) }));
  return { calls, settle };
}

test('a repeat load joins the one in flight; a save in between starts a fresh one', async () => {
  const w = loadApp(); resetStorage(w);
  const f = countingFetch(w);
  const n = () => f.calls.filter((u) => u.startsWith('/caseworkers')).length;
  const a = w.loadCaseworkersAPI(), b = w.loadCaseworkersAPI();
  assert.strictEqual(a, b); assert.strictEqual(n(), 1);
  w._saveGen++;                                    // someone saved: the load in flight may be stale
  w.loadCaseworkersAPI(); assert.strictEqual(n(), 2);
  f.settle(); await tick(5);
  w.loadCaseworkersAPI(); assert.strictEqual(n(), 3, 'once finished, the next load fetches again');
  f.settle(); await tick(5);
});

test('sign-in style "load everything, then caseworkers" fetches the caseworker list once', async () => {
  const w = loadApp(); resetStorage(w);
  w.spToken = 'x';
  const f = countingFetch(w);
  w.loadProfilesAPI(); w.loadCaseworkersAPI(); w.loadProfilesAPI();
  const count = (p) => f.calls.filter((u) => u.split('?')[0] === p).length;
  assert.strictEqual(count('/caseworkers'), 1);
  assert.strictEqual(count('/homecare-clients-with-invoices'), 1);
  f.settle(); await tick(10);
});
