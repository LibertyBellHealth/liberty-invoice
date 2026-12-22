'use strict';
// Release 9.7: tasks, history lines, signatures, transfers, telemetry and email subjects.
const { test, after } = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { loadApp, resetStorage } = require('./harness');

const tick = (ms) => new Promise((r) => setTimeout(r, ms || 5));
const plain = (o) => JSON.parse(JSON.stringify(o));
const reply = (status, body) => ({ ok: status < 400, status, json: async () => body, text: async () => JSON.stringify(body) });
after(() => loadApp().close());   // a click arms the 45-minute lock, which would hold the process open
const real = {};
function stub(w, n, f) { if (!(n in real)) real[n] = w[n]; w[n] = f; }
function app(server) {
  const w = loadApp(); Object.keys(real).forEach((n) => { w[n] = real[n]; }); resetStorage(w);
  w.eval("_apiToken='t'; spToken='x'; activeProfileName=null; _activeKey=null; _savesInFlight=0;");
  const s = { calls: [], alerts: [], confirms: [] };
  stub(w, 'fetch', async (url, o) => {
    const p = String(url).replace(/^.*\/api/, ''), body = o && typeof o.body === 'string' && o.body[0] === '{' ? JSON.parse(o.body) : null;
    s.calls.push({ path: p, body, opt: o || {}, method: (o && o.method) || 'GET' });
    const r = server && (await server(p, body, s, o)); if (r === 'down') throw new Error('offline'); return reply(...(r || [200, {}]));
  });
  stub(w, 'showAlert', (m) => s.alerts.push(String(m)));
  stub(w, 'showConfirm', (m, ok, o) => { s.confirms.push(String(m)); s.ok = ok; s.opt = o; });
  ['showToast', 'loadTasksAPI', 'renderTodos', 'updateStats', 'renderSidebarClients', 'aiTrack'].forEach((n) => { if (typeof w[n] === 'function') stub(w, n, () => {}); });
  return { w, s };
}
const posts = (s, re) => s.calls.filter((c) => c.method === 'POST' && re.test(c.path)).map((c) => c.body);
const todo = (id, x) => Object.assign({ id, text: 'Call ' + id, done: false, priority: 'normal' }, x);
function gate() { let open; const p = new Promise((r) => { open = r; }); return { p, open }; }

// ── tasks (47, 48) ──────────────────────────────────────────────
test('two quick edits of a new task make one task: the second waits and updates it with the latest text', async () => {
  const g = gate();
  const { w, s } = app(async (p, b, st) => { if (p === '/tasks' && posts(st, /tasks$/).length === 1) await g.p; return [200, { id: 41, row_version: 'v1' }]; });
  w.saveTodos([todo('td_1')]);
  const a = w.saveTaskAPI(w.getTodos()[0]);
  const td = w.getTodos(); td[0].text = 'Later text'; w.saveTodos(td);
  const b = w.saveTaskAPI(w.getTodos()[0]);
  await tick(); assert.strictEqual(posts(s, /tasks$/).length, 1);
  g.open(); await Promise.all([a, b]);
  const [first, second] = posts(s, /tasks$/);
  assert.strictEqual(first.create_key, 'td_1'); assert.strictEqual(first.id, undefined);
  assert.deepStrictEqual([second.id, second.text, second.expected_version, second.create_key], [41, 'Later text', 'v1', undefined]);
});

test('a retried create sends the same key, and an answer from the first try is updated with what is here now', async () => {
  let n = 0;
  const { w, s } = app(() => (++n === 1 ? 'down' : [200, { id: 42, existing: n === 2, row_version: 'v' + n }]));
  w.saveTodos([todo('td_2')]);
  await assert.rejects(w.saveTaskAPI(w.getTodos()[0]));
  const now = w.getTodos(), old = Object.assign({}, now[0]); now[0].text = 'Newer'; w.saveTodos(now);
  await w.saveTaskAPI(old);   // Retry hands over the copy from the failed try
  assert.strictEqual(posts(s, /tasks$/)[1].text, 'Newer');
  const sent = posts(s, /tasks$/);
  assert.deepStrictEqual(sent.map((x) => [x.id, x.create_key]), [[undefined, 'td_2'], [undefined, 'td_2'], [42, undefined]]);
  assert.strictEqual(w.getTodos()[0].dbId, 42);
});

test('a task removed while it was being created is deleted once the server names it; one never sent is not created', async () => {
  const g = gate();
  const { w, s } = app(async (p, b) => { if (b && b.create_key === 'td_3') await g.p; return [200, { id: 43, row_version: 'v1' }]; });
  w.saveTodos([todo('td_3')]);
  const t = w.getTodos()[0], a = w.saveTaskAPI(t), b = w.saveTaskAPI(t);   // the second is still queued
  w.saveTodos([]); w._deleteTasks([t]);
  await tick(); assert.ok(!s.calls.some((c) => c.method === 'DELETE'));
  g.open(); await Promise.all([a, b]); await tick();
  assert.strictEqual(posts(s, /tasks$/).length, 1, 'the queued save must not bring it back');
  assert.deepStrictEqual(s.calls.filter((c) => c.method === 'DELETE').map((c) => c.path.replace(/\?.*/, '')), ['/tasks/43']);
});

test('a follow-up step waits for the first step and carries its id; without it, it fails instead of losing the link', async () => {
  let ok = false;
  const { w, s } = app((p, b) => (b && b.create_key === 'td_p' ? (ok ? [200, { id: 50, row_version: 'a' }] : 'down') : [200, { id: 51, row_version: 'b' }]));
  w.saveTodos([todo('td_p'), todo('td_c', { parentId: 'td_p' })]);
  w.saveTaskAPI(w.getTodos()[0]).catch(() => {});
  await assert.rejects(w.saveTaskAPI(w.getTodos()[1]), /first step is not saved/);
  assert.ok(!posts(s, /tasks$/).some((b) => b.create_key === 'td_c'));
  ok = true;
  await w.saveTaskAPI(w.getTodos()[1]);
  assert.strictEqual(posts(s, /tasks$/).pop().parent_id, 50);
});

// ── id lookup (66) ──────────────────────────────────────────────
test('looking clients up by id does not re-read the store, and follows a change to it', () => {
  const { w } = app();
  const c = {}; for (let i = 1; i <= 50; i++) c['c' + i] = { _name: 'P' + i, _dbId: i, invoices: [] };
  w.saveClients(c); w._clientKeyById(1);
  let reads = 0; stub(w, '_readClientStore', (...a) => { reads++; return real._readClientStore(...a); });
  for (let i = 1; i <= 50; i++) assert.strictEqual(w._clientKeyById(String(i)), 'c' + i);
  assert.strictEqual(reads, 0);
  const n = w.getClients(); delete n.c7; w.saveClients(n);
  assert.strictEqual(w._clientKeyById(7), null); assert.strictEqual(w._clientKeyById(8), 'c8');
});

// ── history after the save (58) ─────────────────────────────────
const ann = (x) => Object.assign({ _name: 'Ann Lee', clientName: 'Ann Lee', _dbId: 7, invoices: [] }, x);
test('a history line goes with the save, survives a failure, and is written by the page only when the server did not', async () => {
  let mode = 'down';
  const { w, s } = app((p) => (p === '/homecare-clients' ? (mode === 'down' ? 'down' : [200, Object.assign({ id: 7, row_version: 'v2' }, mode === 'new' ? { audited: true } : {})]) : [200, {}]));
  w.saveClients({ c7: ann({ city: 'Flint' }) });
  const go = () => { const r = w._recOf('c7'); return w.saveProfileSP('Ann Lee', r, true); };
  w._auditWithSave('c:c7', 'Profile information updated');
  await assert.rejects(go());
  assert.strictEqual(posts(s, /\/audit$/).length, 0, 'nothing is recorded for a change that failed');
  mode = 'old'; await go();
  assert.deepStrictEqual(posts(s, /homecare-clients$/).pop().audit, ['Profile information updated']);
  assert.deepStrictEqual(posts(s, /\/audit$/).map((b) => [b.action, b.client_id]), [['Profile information updated', 7]]);
  const r = w.getClients(); r.c7.city = 'Troy'; w.saveClients(r);
  w._auditWithSave('c:c7', 'Applied card details'); mode = 'new'; await go();
  assert.strictEqual(posts(s, /\/audit$/).length, 1, 'the server wrote this one');
  assert.strictEqual(w._auditLines('c:c7').length, 0);
});

test('a save that changed nothing records nothing, now or with the next save', async () => {
  const { w, s } = app(() => [200, { id: 7, row_version: 'v2' }]);
  w.saveClients({ c7: ann() }); await w.saveProfileSP('Ann Lee', w._recOf('c7'), true); s.calls.length = 0;
  w._auditWithSave('c:c7', 'Profile information updated');
  await w.saveProfileSP('Ann Lee', w._recOf('c7'), true);
  assert.strictEqual(s.calls.length, 0); assert.strictEqual(w._auditLines('c:c7').length, 0);
});

test('an invoice line goes with its own invoice; a client who cannot be billed gets the reason, not "someone else"', async () => {
  let ok = false;
  const { w, s } = app((p) => (p === '/invoices' ? (ok ? [200, { id: 70, row_version: 'i1' }] : [409, { notBillable: true, error: 'This client is not Active.' }]) : [200, { id: 7, row_version: 'v2' }]));
  w.saveClients({ c7: ann({ invoices: [{ billingPeriod: '08/2026', status: 'draft', savedAt: 's', data: { svcHH: '1' } }] }) });
  w._auditWithSave('i:c7|08/2026', 'Invoice 08/2026 created');
  await assert.rejects(w.saveProfileSP('Ann Lee', w._recOf('c7'), true), (e) => /This client is not Active/.test(e.message) && !e.isConflict);
  ok = true; await w.saveProfileSP('Ann Lee', w._recOf('c7'), true);
  assert.deepStrictEqual(posts(s, /\/invoices$/).pop().audit, ['Invoice 08/2026 created']);
  assert.deepStrictEqual(posts(s, /\/audit$/).map((b) => b.action), ['Invoice 08/2026 created']);
});

test("a caregiver's line carries the caregiver's id", async () => {
  const { w, s } = app(() => [200, { id: 'cg1', row_version: 'v2' }]);
  w.saveCaregiversLS({ cg1: { name: 'Pat Care' } }); w._auditWithSave('caregiver:cg1', 'Caregiver profile updated');
  await w.saveCaregiverAPI('cg1', w.getCaregivers().cg1, true);
  assert.deepStrictEqual(posts(s, /\/caregivers$/)[0].audit, ['Caregiver profile updated']);
  assert.deepStrictEqual(posts(s, /\/audit$/).map((b) => [b.record_type, b.record_id, b.client_id]), [['caregiver', 'cg1', undefined]]);
});

// ── staff history (59) ──────────────────────────────────────────
test('staff history is asked for by id, says what was left out, and never shows an error or a late reply as empty', async () => {
  let answer = [200, { rows: [{ action: 'Caregiver <b>updated</b>', who: 'k@x.com' }], unclear: 2 }];
  const { w, s } = app(() => answer);
  const pane = w.document.createElement('div'); let on = true; stub(w, 'stillOn', () => on);
  await w._renderStaffAudit('caregiver', 'cg1', 'Pat Care', pane);
  assert.deepStrictEqual([s.calls[0].body.record_type, s.calls[0].body.record_id], ['caregiver', 'cg1']);
  assert.match(pane.textContent, /Caregiver <b>updated<\/b>/); assert.match(pane.textContent, /2 older entries under this name are not shown/);
  answer = [200, [{ action: 'Old server', who: 'k' }]]; await w._renderStaffAudit('caregiver', 'cg1', 'Pat Care', pane);
  assert.match(pane.textContent, /Old server/);
  answer = [500, {}]; await w._renderStaffAudit('caregiver', 'cg1', 'Pat Care', pane);
  assert.match(pane.textContent, /could not be loaded/); assert.ok(!/No audit entries/.test(pane.textContent));
  on = false; answer = [200, { rows: [{ action: 'Other person', who: 'k' }] }]; await w._renderStaffAudit('caregiver', 'cg1', 'Pat Care', pane);
  assert.ok(!/Other person/.test(pane.textContent));
});

// ── day pattern (42), billing (49, 68) ──────────────────────────
test('a client with no saved pattern opens a clean grid, not the last client\'s', () => {
  const { w } = app();
  w.document.getElementById('svcBody').innerHTML = '<tr><td class="mc on"></td><td class="mc"></td></tr>';
  w.eval('lastLoadedStates={svc:[[true]],cplx:[]}');
  try { w.loadProfileIntoForm({ clientName: 'New Person' }); } catch (e) { /* form fields are not on this page */ }
  if (w.document.querySelectorAll('#svcBody td.mc.on').length) {
    ['clientName', 'medicaidId', 'billTo', 'worker', 'hourlyRate', 'clientName2', 'worker2', 'showComplex', 'complexSection', 'billingPeriodPicker'].forEach((id) => {
      if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend', '<input id="' + id + '">'); });
    w.loadProfileIntoForm({ clientName: 'New Person' });
  }
  assert.strictEqual(w.document.querySelectorAll('#svcBody td.mc.on').length, 0);
  assert.strictEqual(w.eval('lastLoadedStates'), null);
});

test('only an Active MDHHS client can be invoiced', () => {
  const { w } = app();
  assert.strictEqual(w._notBillable({ clientStatus: 'active' }), '');
  assert.match(w._notBillable({ clientStatus: 'inactive' }), /In Progress/);
  assert.match(w._notBillable({ clientStatus: 'terminated' }), /terminated/);
  assert.match(w._notBillable({ clientStatus: 'active', program: 'carrier' }), /managed-care/);
  assert.match(w.claimRefusalText({ conflict: true, rows: [{ id: 1, not_billable: true }] }, { 1: 'Ann Lee' }), /Ann Lee: this client is not an Active MDHHS client/);
});

test('a first partial month is offered for review, never as one-click Generate', () => {
  const { w } = app();
  w.saveClients({ c7: ann({ clientStatus: 'active' }), c8: ann({ _name: 'Bo Ray', clientName: 'Bo Ray', _dbId: 8, clientStatus: 'active' }) });
  stub(w, 'findClientsEligibleForAutoGen', () => [{ key: 'c7', name: 'Ann Lee', partialMonth: true }, { key: 'c8', name: 'Bo Ray' }]);
  stub(w, 'clientWasActiveInPeriod', () => true);
  const rows = w._billingRows('08/2026'), by = (k) => rows.find((r) => r.key === k);
  assert.deepStrictEqual([by('c7').canGen, by('c7').firstMonth], [false, true]);
  assert.deepStrictEqual([by('c8').canGen, by('c8').firstMonth], [true, false]);
});

// ── signature (21) ──────────────────────────────────────────────
test('with two signatures the owner picks one, once; nothing is chosen for them', async () => {
  const { w } = app();
  assert.strictEqual(await w._pickSignature(1), '');
  w.saveSigsLS([{ id: 's1', label: 'Tommy', data: 'data:,1' }]); assert.strictEqual(await w._pickSignature(1), 's1');
  w.saveSigsLS([{ id: 's1', label: 'Tommy', data: 'data:,1' }, { id: 's2', label: 'Paul', data: 'data:,2' }]);
  const click = (i) => w.document.querySelector('#pickSigModal button[data-i="' + i + '"]').click();
  let p = w._pickSignature(3); click(''); assert.strictEqual(await p, null);
  p = w._pickSignature(3); click('1'); assert.strictEqual(await p, 's2');
  assert.strictEqual(await w._pickSignature(3), 's2'); assert.ok(!w.document.getElementById('pickSigModal'));
});

test('the chosen signature is saved on the invoice before its PDF is made; an invoice it cannot be saved on is not sent', async () => {
  let fail = false;
  const { w, s } = app((p) => (p === '/invoices' ? (fail ? 'down' : [200, { id: 70, row_version: 'i2' }]) : [200, { id: 7, row_version: 'v2' }]));
  stub(w, '_billingRecheck', () => ''); stub(w, '_refreshBillingData', async () => true);
  if (!w.document.getElementById('page-invoice')) w.document.body.insertAdjacentHTML('beforeend', '<div id="page-invoice" class="page"></div>');
  let seen = null; stub(w, '_captureInvoiceFor', async (ref, inv) => { seen = { sig: inv.data.sigId, saved: posts(s, /\/invoices$/).length }; throw new Error('stop here'); });
  w.saveSigsLS([{ id: 's1', label: 'Tommy', data: 'data:,1' }]);
  const seed = () => w.saveClients({ c7: ann({ clientStatus: 'active', invoices: [{ billingPeriod: '08/2026', status: 'draft', dbId: 70, rowVersion: 'i1', data: { svcHH: '1' } }] }) });
  const send = () => w._doMonthlyEmailSendInner('cw@agency.example', 'Sam', '08/2026', [{ key: 'c7', name: 'Ann Lee' }], 0, [], []);
  seed(); await send();
  assert.deepStrictEqual(seen, { sig: 's1', saved: 1 }); assert.strictEqual(JSON.parse(posts(s, /\/invoices$/)[0].invoice_data).sigId, 's1');
  seen = null; fail = true; seed(); const r = await send();
  assert.strictEqual(r.err, 'not_signed'); assert.strictEqual(seen, null); assert.match(s.alerts.pop(), /NOT sent and are still Draft/);
  assert.ok(!w._recOf('c7').invoices[0].data.sigId);
});

// ── transfers (45) ──────────────────────────────────────────────
test('base64 sizes are exact', () => {
  const { w } = app();
  for (const n of [0, 1, 2, 3, 4, 5, 100]) assert.strictEqual(w._b64Bytes(Buffer.alloc(n).toString('base64')), n);
});

test('an upload in parts follows the server, and is done only when the server says so', async () => {
  const ranges = [];
  const run = async (answers) => { const { w } = app((p, b, st, o) => { ranges.push(o.headers['Content-Range']); return answers.shift(); }); ranges.length = 0; return w._putRanges('https://up.example/x', new Uint8Array(10), 5); };
  let r = await run([[202, { nextExpectedRanges: ['5-'] }], [201, { id: 'f' }]]); assert.ok(r.ok && r.status === 201);
  r = await run([[202, { nextExpectedRanges: ['3-9'] }], [202, { nextExpectedRanges: ['8-'] }], [201, {}]]); assert.ok(r.ok);
  assert.deepStrictEqual(plain(ranges), ['bytes 0-4/10', 'bytes 3-7/10', 'bytes 8-9/10']);
  r = await run([[202, { nextExpectedRanges: ['5-'] }], [202, {}]]); assert.strictEqual(r.ok, false, 'accepted, but never finished');
  r = await run(Array.from({ length: 9 }, () => [202, { nextExpectedRanges: ['0-'] }])); assert.strictEqual(r.ok, false); assert.ok(ranges.length < 9, 'a server that never moves on is given up on');
});

test('a draft whose attachment did not finish is not sent, and an error never repeats the reply', async () => {
  const { w, s } = app((p, b) => {
    if (/createUploadSession$/.test(p)) return [200, { uploadUrl: 'https://up.example/x' }];
    if (/up\.example/.test(p)) return [202, {}];
    if (/me\/messages$/.test(p)) return [201, { id: 'd1' }];
    return [403, { error: { code: 'ErrorAccessDenied', message: 'ann.lee@x.com' } }];
  });
  const r = await w._sendMailUploadSession('a@b.c', 'INVOICE', 'x', [{ name: 'a.pdf', base64: 'AAAA' }], null, []);
  assert.strictEqual(r.ok, false); assert.ok(!s.calls.some((c) => /\/send$/.test(c.path)));
  const d = await w._sendMailDirect('a@b.c', 'INVOICE', 'x', []);
  assert.strictEqual(d.err, 'ErrorAccessDenied');
});

test('a backup is reported done only when OneDrive confirms its size', async () => {
  const { w } = app(); w.saveClients({ c7: ann() });
  stub(w, '_refreshForBackup', async () => []);
  stub(w, '_oneDrivePut', async (p, c) => ({ ok: true, status: 201, json: async () => ({ id: 'f', size: Buffer.byteLength(c) - 1 }) }));
  await assert.rejects(w.doBackupToOneDrive(false, true), /did not confirm the whole file/);
});

// ── MSA-4676 and subjects (51, 52) ──────────────────────────────
test('the onboarding checklist tells the two MSA-4676 steps apart, and an unknown is not a no', async () => {
  let rows = [{ action: 'Emailed “MSA-4676” to pat@x.com — MSA-4676 sent to the caregiver to sign' }, { action: 'Emailed “signed 4676” to someone' }];
  const { w, s } = app(() => [200, rows]);
  w.saveClients({ c7: ann({ clientStatus: 'active', program: 'champs' }) });
  let o = await w._asstOnboardingStatus({ client_name: 'Ann Lee' });
  assert.deepStrictEqual([o.msa_4676_sent_to_caregiver_to_sign, o.msa_4676_signed_copy_sent_to_caseworker], ['yes', 'unknown (no record)']);
  assert.strictEqual(posts(s, /audit\/search/)[0].client_id, 7);
  rows = [{ action: 'x — signed MSA-4676 sent to the caseworker' }];
  o = await w._asstOnboardingStatus({ client_name: 'Ann Lee' });
  assert.deepStrictEqual([o.msa_4676_sent_to_caregiver_to_sign, o.msa_4676_signed_copy_sent_to_caseworker], ['unknown (no record)', 'yes']);
});

test('a subject may not show the client, the caregiver, the Medicaid ID or the birth date', () => {
  const { w } = app();
  w.saveClients({ c7: ann({ firstName: 'Ann', lastName: 'Lee', medicaidId: '1234567890', dob: '1950-02-03', caregiverId: 'cg1' }) }); w.saveCaregiversLS({ cg1: { name: 'Pat Care' } });
  for (const x of ['Form for ann lee', 'Lee: form', 'For Pat Care', 'ID 1234567890', 'Born 02/03/1950', 'Born 1950-02-03']) assert.ok(w._subjectProblem(x, 'c7'), x);
  for (const x of ['Message from Liberty Home Care', 'Please sleep on it', 'Annual form']) assert.strictEqual(w._subjectProblem(x, 'c7'), '', x);
});

test('a signing invitation names the agency in the subject and the document only in the message', () => {
  const { w } = app();
  for (const isReminder of [false, true]) {
    const m = w.buildSigningEmail({ docName: 'I-9 for Pat Care', recipientName: 'Pat', link: 'https://x', isReminder });
    assert.ok(!/I-9|Pat/.test(m.subject), m.subject); assert.match(m.subject, /Liberty/); assert.match(m.html || m.body || JSON.stringify(m), /I-9 for Pat Care/);
  }
});

test('the assistant never opens a blank MSA-4676 to the caseworker, and writes the subject itself', async () => {
  const { w } = app();
  w.saveClients({ c7: ann({ clientStatus: 'active', program: 'champs', caregiverId: 'cg1', caseworkerId: 'cw1' }) });
  w.saveCaregiversLS({ cg1: { name: 'Pat Care', email: 'pat@x.example' } }); w.saveCaseworkersLS([{ id: 'cw1', name: 'Sam', email: 'Sam@agency.example' }]);
  for (const recipient of ['caseworker', 'sam@agency.example']) {
    const r = await w._asstOpenEmail({ client_name: 'Ann Lee', recipient, attach_form: 'MSA-4676' });
    assert.match(r.error || '', /SIGNED MSA-4676/);
  }
  let subject = null; stub(w, '_openDocEmailModal', (d, to, subj) => { subject = subj; });
  await w._asstOpenEmail({ client_name: 'Ann Lee', recipient: 'caregiver', subject: 'About Ann Lee', body: 'Hi' });
  assert.strictEqual(subject, 'Message from Liberty Home Care');
});

test('the email box refuses a subject that names the client', async () => {
  const { w, s } = app(); w.saveClients({ c7: ann({ firstName: 'Ann', lastName: 'Lee' }) });
  w._openDocEmailModal(null, 'a@b.example', 'Form for Ann Lee', 'Hi', { auditClient: 'c7' });
  w.document.getElementById('dem-send').click(); await tick();
  assert.match(w.document.getElementById('dem-status').textContent, /subject shows a name/);
  assert.strictEqual(s.calls.length, 0); w.document.getElementById('dem-cancel').click();
});

test('choosing no signature stops Send All: the next caseworkers are not asked about or emailed', async () => {
  const { w, s } = app();
  const inv = () => [{ billingPeriod: '08/2026', status: 'draft', dbId: 1, data: {} }];
  w.saveClients({ c7: ann({ clientStatus: 'active', caseworkerId: 'a', invoices: inv() }), c8: ann({ _name: 'Bo Ray', clientName: 'Bo Ray', _dbId: 8, clientStatus: 'active', caseworkerId: 'b', invoices: inv() }) });
  w.saveCaseworkersLS([{ id: 'a', name: 'Sam', email: 's@x.example' }, { id: 'b', name: 'Tia', email: 't@x.example' }]);
  stub(w, 'clientWasActiveInPeriod', () => true); stub(w, 'validateInvoiceForSend', () => []); stub(w, 'previewMonthlyInvoices', () => {});
  let sends = 0; stub(w, '_doMonthlyEmailSend', async () => { sends++; return { ok: false, err: 'cancelled' }; });
  await w.sendAllCaseworkerEmails('08/2026'); await s.ok();
  assert.strictEqual(sends, 1); assert.match(s.alerts.pop(), /no signature was chosen[\s\S]*Sam[\s\S]*Tia/);
});

test('a first invoice from the authorization needs an Active MDHHS client', () => {
  const { w, s } = app();
  w.saveClients({ c7: ann({ clientStatus: 'terminated', authorization: { hours: 10, minutes: 0, effectiveDate: '08/01/2026', tasks: [] } }) });
  w.eval("activeProfileName='Ann Lee'; _activeKey='c7'"); let made = 0; stub(w, '_createFirstInvoice', () => { made++; });
  w.createFirstInvoiceFromAuth();
  assert.strictEqual(made, 0); assert.match(s.alerts.join(), /not invoiced/);
});

test('an invoice with no signature on record is left unsigned when there is more than one to pick from', async () => {
  const { w } = app();
  for (const id of ['clientName', 'medicaidId', 'billTo', 'worker', 'worker2', 'clientName2', 'billingPeriod', 'billingPeriod2', 'hourlyRate', 'dateSubmitted', 'sigDate1', 'sigDate2', 'svcHH', 'svcMM', 'cplxHH', 'cplxMM', 'p1HH', 'p1MM', 'grandHH', 'grandMM', 'showComplex', 'complexSection', 'billingPeriodPicker'])
    if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend', '<input id="' + id + '">');
  stub(w, 'rebuild', () => {}); stub(w, 'resetSigArea', () => {});
  const put = []; stub(w, 'stampSignatureData', (t, d, id) => put.push(id));
  const inv = { billingPeriod: '08/2026', data: { svcHH: '1' } };
  w.saveClients({ c7: ann({ invoices: [inv] }) });
  w.saveSigsLS([{ id: 's1', label: 'T', data: 'data:,1' }, { id: 's2', label: 'P', data: 'data:,2' }]);
  await w.loadInvoiceForCapture('c7', inv, '08/2026'); assert.deepStrictEqual(put, []);
  inv.data.sigId = 's2'; await w.loadInvoiceForCapture('c7', inv, '08/2026'); assert.deepStrictEqual(put, ['s2']);
  // Signed with the owner's: a staff member's copy says so and prints without it, never with their own.
  inv.data.sigId = 'owner'; put.length = 0; const said = []; stub(w, 'showToast', (m) => said.push(m)); stub(w, 'isInvoiceAdmin', () => false);
  await w.loadInvoiceForCapture('c7', inv, '08/2026');
  assert.deepStrictEqual(put, []); assert.match(said.join(), /no signature on it/); assert.strictEqual(inv.data.sigId, 'owner');
  w.isInvoiceAdmin = () => true; await assert.rejects(w.loadInvoiceForCapture('c7', inv, '08/2026'), /since been deleted/);
});

// ── who may sign in (72) ────────────────────────────────────────
test('the page lets any agency account ask; the server decides', () => {
  const { w } = app(); const ok = (u) => !!w._accountAllowed({ username: u });
  for (const u of ['one@mybellcare.com', 'Two@MyBellCare.com', 'three@mybellcare.com', 'four@mybellcare.com']) assert.ok(ok(u), u);
  for (const u of ['x@gmail.com', 'x@mybellcare.com.evil.com', '@mybellcare.com', 'x@notmybellcare.com', '']) assert.ok(!ok(u), u);
});

// ── telemetry (60) ──────────────────────────────────────────────
test('telemetry sends only listed, well-shaped values; never names, files or record paths', () => {
  const html = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
  const code = html.slice(html.indexOf('var _AI_ID='), html.indexOf('function aiTrack('));
  const c = { DOC_CATS: [['dhs1210', 'DHS-1210']] }; vm.createContext(c); vm.runInContext(code, c);
  assert.deepStrictEqual(plain(c._aiScrub({ clientId: 7, category: 'dhs1210', count: 2, billingPeriod: '08/2026', files: 'ann_lee.pdf', client: 'Ann Lee', clientId2: 1, tab: 'Ann Lee', reason: 'Ann Lee left' })),
    { clientId: 7, category: 'dhs1210', count: 2, billingPeriod: '08/2026' });
  assert.strictEqual(plain(c._aiScrub({ category: 'Ann Lee letters' })).category, 'custom');
  assert.strictEqual(c._aiUrl('https://store.blob.core.windows.net/docs/7/ann_lee.pdf?sig=1'), 'https://store.blob.core.windows.net/');
  assert.strictEqual(c._aiUrl('GET https://api.example/api/homecare-clients/7/ssn'), 'GET https://api.example/api/homecare-clients');
  assert.strictEqual(c._aiUrl('https://app.example/app.js?v=3#/client/7'), 'https://app.example/app.js');
});
