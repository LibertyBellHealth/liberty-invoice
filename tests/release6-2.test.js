'use strict';
// Release 6.2 (front end): renewal tasks found by client id; resends can't double-send; the signing
// page reads the code after '#'; a retried upload reuses its upload id.
const { test } = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const path = require('path');
const { JSDOM } = require('jsdom');
const { loadApp, resetStorage } = require('./harness');
loadApp().REASSESS_ON = true;   // off in the app for now; kept working for when it returns

const wait = (ms) => new Promise((r) => setTimeout(r, ms || 10));
const res = (status, body) => Promise.resolve({ ok: status < 400, status, json: () => Promise.resolve(body) });

function withClient(w, name, extra) {
  const all = w.getProfiles(); all[name] = Object.assign({ clientName: name, _dbId: 42, clientStatus: 'active' }, extra); w.saveProfilesLS(all);
}

test('a carrier renewal task is keyed by client id and found again after a rename', () => {
  const w = loadApp(); resetStorage(w);
  w.saveTaskAPI = () => {};
  withClient(w, 'Ann Lee', { program: 'carrier' });
  w._syncCarrierAuthEndTask('Ann Lee', 'DAAA', '2027-03-31');
  let t = w.getTodos();
  assert.strictEqual(t.length, 1);
  assert.strictEqual(t[0].sourceKey, 'renew-carrier:42');
  assert.strictEqual(t[0].recordId, '42');
  // Renamed: same id, new name. The end date moves; the same task is updated, not a second one made.
  const all = w.getProfiles(); all['Ann Lee-Smith'] = all['Ann Lee']; delete all['Ann Lee']; w.saveProfilesLS(all);
  w._syncCarrierAuthEndTask('Ann Lee-Smith', 'DAAA', '2027-06-30');
  t = w.getTodos();
  assert.strictEqual(t.length, 1, 'a renamed client got a second renewal task');
  assert.match(t[0].text, /06\/30\/2027/);
});

test('an older renewal task with no key is adopted once, not duplicated', () => {
  const w = loadApp(); resetStorage(w);
  const saved = []; w.saveTaskAPI = (x) => saved.push(Object.assign({}, x));
  withClient(w, 'Ann Lee', {});
  w.saveTodos([{ id: 'td_old', text: 'DHS-1210 reassessment due (03/01/2027)', client: 'Ann Lee', due: '2027-03-01', done: false }]);
  w._syncReassessTask('Ann Lee', '03/01/2027');
  const t = w.getTodos();
  assert.strictEqual(t.length, 1);
  assert.strictEqual(t[0].sourceKey, 'renew-dhs:42');
  assert.strictEqual(saved.length, 1, 'the new key must reach the server');
  assert.ok(!('_keyed' in t[0]));
});

test('a completed reassessment stays done; a new date gets a new task', () => {
  const w = loadApp(); resetStorage(w);
  w.saveTaskAPI = () => {};
  withClient(w, 'Ann Lee', {});
  w.saveTodos([{ id: 'td_old', text: 'DHS-1210 reassessment due (03/01/2027)', client: 'Ann Lee', due: '2027-03-01', done: true, sourceKey: 'renew-dhs:42' }]);
  w._syncReassessTask('Ann Lee', '03/01/2027');
  assert.strictEqual(w.getTodos().length, 1);
  w._syncReassessTask('Ann Lee', '03/01/2028');
  const open = w.getTodos().filter((x) => !x.done);
  assert.strictEqual(open.length, 1);
  assert.match(open[0].text, /03\/01\/2028/);
});

test('escalation finds the renewal task by key even after a rename', () => {
  const w = loadApp();
  const todos = [{ id: 't1', text: 'Carrier authorization ends 01/01/2026 — get it renewed', client: 'Old Name', done: false, priority: 'normal', sourceKey: 'renew-carrier:42' }];
  const profiles = { 'New Name': { clientName: 'New Name', _dbId: 42, clientStatus: 'active', program: 'carrier', carrierAuth: { startDate: '2025-01-01', endDate: '2026-01-01' }, caregiverId: 'c', caseworkerId: 'w' } };
  const plan = w.autoTaskPlan(profiles, { c: {} }, [{ id: 'w' }], todos, '2026-06-01');
  assert.strictEqual(plan.escalate.length, 1);
  assert.strictEqual(plan.escalate[0].task.id, 't1');
});

test('a double-clicked resend sends one request; an already-signed reply is explained', async () => {
  const w = loadApp(); resetStorage(w);
  let calls = 0, alert = '', reloads = 0;
  w.eval("spToken='x'");
  w.showAlert = (m) => { alert = m; };
  w.loadCgSigningRequests = () => { reloads++; };
  w.fetch = () => { calls++; return res(409, { alreadySigned: true, error: 'This document has already been signed, so it was not resent.' }); };
  await Promise.all([w.resendSigningRequest(7), w.resendSigningRequest(7)]);
  assert.strictEqual(calls, 1);
  assert.match(alert, /already been signed/);
  assert.doesNotMatch(alert, /Resend failed/);
  assert.strictEqual(reloads, 1, 'the list must refresh to show the signed copy');
  await w.resendSigningRequest(7);
  assert.strictEqual(calls, 2, 'the guard must clear afterwards');
});

test('a failed upload, sent again, reuses its upload id; a confirmed one does not', async () => {
  const w = loadApp(); resetStorage(w);
  const ids = []; let fail = true;
  w.fetch = (url, opt) => { ids.push(opt.body.get('uploadId')); return fail ? Promise.reject(new Error('net')) : res(201, { uploaded: [] }); };
  const f = new w.File(['x'], 'a.pdf', { type: 'application/pdf', lastModified: 1 });
  await w._uploadDocsOneByOne({ clientType: 'homecare', clientId: '42', category: 'Other' }, [f]);
  fail = false;
  await w._uploadDocsOneByOne({ clientType: 'homecare', clientId: '42', category: 'Other' }, [f]);
  assert.ok(ids[0] && ids[0] === ids[1], 'a retry must reuse the id');
  await w._uploadDocsOneByOne({ clientType: 'homecare', clientId: '42', category: 'Other' }, [f]);
  assert.notStrictEqual(ids[2], ids[1], 'a deliberate new upload gets a new id');
});

test('the signing page reads the code after #, and still reads an older ?t= link', () => {
  const html = fs.readFileSync(path.join(__dirname, '..', 'sign.html'), 'utf8').replace(/<script[^>]+src=[^>]*><\/script>/g, '');
  for (const [url, want] of [['https://app.example/sign.html#t=abc123', 'abc123'], ['https://app.example/sign.html?t=old456', 'old456']]) {
    const dom = new JSDOM(html, { url, runScripts: 'dangerously', beforeParse(win) { win.fetch = () => new Promise(() => {}); } });
    assert.strictEqual(dom.window.token, want);
    assert.strictEqual(dom.window.location.hash + dom.window.location.search, '', 'the code must leave the address bar');
    dom.window.close();
  }
});
