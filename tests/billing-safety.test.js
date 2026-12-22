'use strict';
// Release 1 of the 2026-12 code review: billing safety. Each test is a reproduction that failed
// before the fix.
const { test, afterEach } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const restore = [];
function stub(w, name, fn) { restore.push([w, name, w[name]]); w[name] = fn; }
afterEach(() => { while (restore.length) { const [w, n, f] = restore.pop(); w[n] = f; } });

const json = (body, status) => ({ ok: (status || 200) < 400, status: status || 200,
  json: () => Promise.resolve(body), text: () => Promise.resolve(JSON.stringify(body)) });
const tick = () => new Promise(r => setTimeout(r, 20));

// The invoice editor with Alice open and two clients on file.
function invoiceApp(opts) {
  opts = opts || {};
  const w = loadApp(); resetStorage(w);
  ['clientName', 'billingPeriod', 'activeAgentEmail', 'worker'].forEach((id) => {
    if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend', '<input id="' + id + '">');
  });
  if (!w.document.getElementById('sendEmailInvBtn')) w.document.body.insertAdjacentHTML('beforeend', '<button id="sendEmailInvBtn"></button>');
  const s = { alerts: [], mailed: 0, pdfs: 0, posts: [] };
  stub(w, 'showAlert', (m) => s.alerts.push(String(m)));
  stub(w, 'showToast', () => {});
  stub(w, 'renderOverviewPane', () => {});
  stub(w, 'validateInvoiceForSend', () => []);
  stub(w, 'captureFullInvoice', () => ({ svcHH: '20' }));
  stub(w, 'captureInvoicePDF', async () => { s.pdfs++; return 'BASE64'; });
  stub(w, 'logEmailSend', () => {});
  w.spToken = 'token';
  stub(w, 'fetch', (url, o) => {
    url = String(url);
    if (/graph\.microsoft/.test(url)) { s.mailed++; return Promise.resolve(json({}, 202)); }
    const body = o && o.body ? JSON.parse(o.body) : null;
    if (body) s.posts.push({ url, body });
    // Release 4 send tracking: the claim reserves, the result marks Submitted on the server.
    if (/\/send-claim$/.test(url)) { s.claimed = body.invoice_ids; return Promise.resolve(json({ claimed: body.invoice_ids })); }
    if (/\/send-result$/.test(url)) {
      if (opts.resultStatus) return Promise.resolve(json({ error: 'down' }, opts.resultStatus));
      return Promise.resolve(json({ updated: (s.claimed || []).map(id => ({ id, status: body.outcome === 'sent' ? 'submitted' : 'draft',
        send_state: body.outcome, row_version: '00000000000000BB' })) }));
    }
    if (/\/invoices$/.test(url) && opts.invoiceStatus) {
      const st = opts.invoiceStatus(body);
      if (st !== 200) return Promise.resolve(json({ error: 'changed by someone else', current_version: 'AB' }, st));
    }
    return Promise.resolve(json({ id: body && body.id || 70, row_version: '00000000000000AA' }));
  });
  w.saveProfilesLS({
    Alice: { clientName: 'Alice', clientStatus: opts.aliceStatus || 'active', _dbId: 1, _rowVersion: '0000000000000001',
      invoices: [{ billingPeriod: '08/2026', status: 'draft', dbId: 11, rowVersion: '0000000000000002', data: {} }] },
    Bob: { clientName: 'Bob', clientStatus: 'active', _dbId: 2,
      invoices: [{ billingPeriod: '08/2026', status: 'draft', dbId: 12, rowVersion: '0000000000000003', data: {} }] },
  });
  localStorage_set(w, 'lhca_id_map', { Alice: 1, Bob: 2 });
  w.saveCaseworkersLS([{ id: 'cw1', name: 'Casey', email: 'casey@example.com' }]);
  w.document.getElementById('clientName').value = 'Alice';
  w.document.getElementById('billingPeriod').value = '08/2026';
  w.document.getElementById('activeAgentEmail').value = 'casey@example.com';
  w.document.getElementById('worker').value = 'Casey';
  w.activeProfileName = 'Alice';
  return { w, s };
}
function localStorage_set(w, k, v) { w.localStorage.setItem(k, JSON.stringify(v)); }
const statusOf = (w, n) => (w.getProfiles()[n].invoices.find(i => i.billingPeriod === '08/2026') || {}).status;

// ── C1: the open record, not the typed name ────────────────────────────────────────────────────
test('C1: a typed name matching another client marks the OPEN client Submitted, not the other one', async () => {
  const { w, s } = invoiceApp();
  w.document.getElementById('clientName').value = 'Bob';
  await w.sendEmail();
  assert.strictEqual(s.mailed, 1);
  assert.strictEqual(statusOf(w, 'Alice'), 'submitted');
  assert.strictEqual(statusOf(w, 'Bob'), 'draft', "Bob's invoice was never sent");
});

test('C1: a typed name matching nobody still records the send (no silent Draft, no second send)', async () => {
  const { w, s } = invoiceApp();
  w.document.getElementById('clientName').value = 'Alice M. Adams';
  await w.sendEmail();
  assert.strictEqual(s.mailed, 1);
  assert.strictEqual(statusOf(w, 'Alice'), 'submitted');
});

test('C1: a terminated client cannot be emailed by typing a different name', async () => {
  const { w, s } = invoiceApp({ aliceStatus: 'terminated' });
  w.document.getElementById('clientName').value = 'Alice M. Adams';
  await w.sendEmail();
  assert.strictEqual(s.mailed, 0);
  assert.strictEqual(s.pdfs, 0);
});

// ── C3: nothing is emailed until the save is confirmed ─────────────────────────────────────────
test('C3: a rejected invoice save sends nothing', async () => {
  const { w, s } = invoiceApp({ invoiceStatus: () => 409 });
  await w.sendEmail();
  assert.strictEqual(s.mailed, 0, 'the caseworker would get a copy the server never accepted');
  assert.strictEqual(s.pdfs, 0);
  assert.strictEqual(statusOf(w, 'Alice'), 'draft');
  assert.match(s.alerts.join(' '), /Nothing was sent/);
});

test('C3: emailed but the Submitted status not saved -> a clear do-not-resend warning', async () => {
  const { w, s } = invoiceApp({ resultStatus: 500 });
  w.SEND_RECORD_RETRY_MS = 0;
  await w.sendEmail();
  await tick();
  assert.strictEqual(s.mailed, 1);
  assert.match(s.alerts.join(' '), /NOT recorded as Submitted/);
});

// ── H9: owner-only billing on screen ───────────────────────────────────────────────────────────
test('H9: staff cannot email an invoice, change its status, or delete it', async () => {
  const { w, s } = invoiceApp();
  stub(w, 'isInvoiceAdmin', () => false);
  await w.sendEmail();
  assert.strictEqual(s.mailed, 0);
  const sel = { value: 'paid' };
  w.setInvoiceStatus('Alice', '08/2026', 'paid', sel);
  assert.strictEqual(statusOf(w, 'Alice'), 'draft');
  assert.strictEqual(sel.value, 'draft', 'the dropdown goes back');
  let confirmed = false;
  stub(w, 'showConfirm', () => { confirmed = true; });
  w.deleteInv(0);
  assert.strictEqual(confirmed, false);
  assert.strictEqual(w.getProfiles().Alice.invoices.length, 1);
});

// ── C2: a rename onto a name in use asks first, and never touches the other client ─────────────────
// (7.15: two clients may share a name; before that this was refused.)
test('C2: renaming onto an existing name asks first; either way both clients survive', () => {
  const w = loadApp(); resetStorage(w);
  const alerts = []; let ask = null;
  stub(w, 'showAlert', (m) => alerts.push(String(m)));
  stub(w, 'showConfirm', (m, ok) => { ask = { m: String(m), ok }; });
  stub(w, 'fetch', () => Promise.resolve(json({})));
  const ids = ['ei-first', 'ei-middle', 'ei-last', 'ei-nickname', 'ei-medicaid', 'ei-rate', 'ei-phone', 'ei-cemail',
    'ei-street', 'ei-city', 'ei-state', 'ei-zip', 'ei-county', 'ei-status'];
  ids.forEach((id) => { if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend', '<input id="' + id + '">'); });
  w.saveProfilesLS({ 'Test Alpha': { clientName: 'Test Alpha', _dbId: 1, clientStatus: 'inactive', invoices: [] },
                     'Test Beta': { clientName: 'Test Beta', _dbId: 2, clientStatus: 'inactive',
                                    invoices: [{ billingPeriod: '01/2026', status: 'draft' }] } });
  w.document.getElementById('ei-first').value = 'test';
  w.document.getElementById('ei-last').value = 'BETA';
  w.document.getElementById('ei-status').value = 'inactive';
  if (!w.document.getElementById('detailName')) w.document.body.insertAdjacentHTML('beforeend', '<div id="detailName"></div><div id="detailMeta"></div><button id="saveInfoBtn"></button><div id="infoGrid"></div>');
  stub(w, 'saveProfileSP', () => Promise.resolve());
  w.activeProfileName = 'Test Alpha';
  w.saveClientInfo();
  assert.match(ask.m, /Already in the CRM with the name “test BETA”/);
  let p = w.getProfiles();
  assert.deepStrictEqual(Object.keys(p).sort(), ['Test Alpha', 'Test Beta'], 'nothing saved before the answer');
  ask.ok();
  const c = w.getClients();
  assert.deepStrictEqual(Object.keys(c).sort().map((k) => w.clientNameOf(k) + ':' + c[k]._dbId), ['test BETA:1', 'Test Beta:2']);
  assert.strictEqual(c.c2.invoices.length, 1);
});

test('C2: creating a client with a name in use asks first, and creates only on yes', () => {
  const w = loadApp(); resetStorage(w);
  const alerts = []; let ask = null;
  stub(w, 'showAlert', (m) => alerts.push(String(m)));
  stub(w, 'showConfirm', (m, ok) => { ask = { m: String(m), ok }; });
  let created = 0;
  stub(w, '_doCreateClient', () => { created++; });
  stub(w, 'ffCheck', () => true);
  ['nc-first', 'nc-middle', 'nc-last', 'nc-nickname', 'nc-program', 'nc-status'].forEach((id) => {
    if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend', '<input id="' + id + '">');
  });
  w.saveProfilesLS({ 'Jane Smith': { clientName: 'Jane Smith', _dbId: 5, invoices: [] } });
  w.document.getElementById('nc-first').value = 'Jane';
  w.document.getElementById('nc-last').value = 'smith';
  w.document.getElementById('nc-program').value = 'champs';
  w.document.getElementById('nc-status').value = 'inactive';
  w.saveProfilesLS({ 'Jane Smith': { clientName: 'Jane Smith', _dbId: 5, medicaidId: '777', invoices: [] } });
  w.createClient();
  assert.strictEqual(created, 0);
  assert.match(ask.m, /Jane Smith — Medicaid 777/);
  ask.ok();
  assert.strictEqual(created, 1);
});

// ── H12: one client, one create ────────────────────────────────────────────────────────────────
test('H12: a second save while the create is pending waits, then updates the new row', async () => {
  const w = loadApp(); resetStorage(w);
  const posts = []; let releaseFirst;
  stub(w, 'fetch', (url, o) => {
    if (/homecare-clients$/.test(String(url)) && o && o.method === 'POST') {
      const b = JSON.parse(o.body); posts.push(b);
      if (posts.length === 1) return new Promise((r) => { releaseFirst = () => r(json({ id: 31, row_version: '00000000000000AA' })); });
      return Promise.resolve(json({ id: b.id || 32, row_version: '00000000000000BB' }));
    }
    return Promise.resolve(json({}));
  });
  w.saveProfilesLS({ 'Demo Gamma': { clientName: 'Demo Gamma', clientStatus: 'inactive', invoices: [] } });
  const first = w.saveProfileSP('Demo Gamma', w.getProfiles()['Demo Gamma'], true);
  const withAuth = w.getProfiles()['Demo Gamma'];
  withAuth.authorization = { hours: '12', minutes: '0' };
  const second = w.saveProfileSP('Demo Gamma', withAuth, true);
  await tick();
  assert.strictEqual(posts.length, 1, 'the second save must not race in as another create');
  releaseFirst();
  await Promise.all([first, second]);
  assert.strictEqual(posts.length, 2);
  assert.strictEqual(posts[1].id, 31, 'the authorization lands on the row the first save created');
  assert.ok(posts[1].dhs_authorization, 'and it carries the authorization');
  assert.strictEqual(w.getIdMap()['Demo Gamma'], 31);
});

// ── H8 / P3: monthly send re-checks, and reports every client it leaves out ─────────────────────
function monthlyApp() {
  const w = loadApp(); resetStorage(w);
  if (!w.document.getElementById('page-invoice')) w.document.body.insertAdjacentHTML('beforeend', '<div id="page-invoice" class="page"></div>');
  const s = { alerts: [], sentTo: null, marked: [] };
  stub(w, 'showAlert', (m) => s.alerts.push(String(m)));
  stub(w, 'showToast', () => {}); stub(w, 'closeMonthlyInvModal', () => {}); stub(w, 'updateStats', () => {});
  stub(w, 'logEmailSend', () => {});
  stub(w, 'validateInvoiceForSend', () => []);
  stub(w, 'loadInvoiceForCapture', async () => {});
  stub(w, 'captureInvoicePDF', async () => 'PDF');
  stub(w, 'claimInvoiceSend', async (ids) => { s.claimedIds = ids; return { ok: true, attemptId: 'a1' }; });
  stub(w, 'recordInvoiceSend', async (a, outcome) => (s.claimedIds || []).map(id => ({ id, status: outcome === 'sent' ? 'submitted' : 'draft', send_state: outcome })));
  stub(w, 'sendMailWithPDF', async (to, subj, body, atts) => { s.sentTo = to; s.atts = atts.map(a => a.clientName); return { ok: true }; });
  const inv = (id) => [{ billingPeriod: '08/2026', status: 'draft', dbId: id, data: {} }];
  w.saveProfilesLS({
    Ann: { clientName: 'Ann', clientStatus: 'active', startDate: '2026-01-01', caseworkerId: 'cw1', invoices: inv(1) },
    Ben: { clientName: 'Ben', clientStatus: 'active', startDate: '2026-01-01', caseworkerId: 'cw1', invoices: inv(2) },
  });
  w.saveCaseworkersLS([{ id: 'cw1', name: 'Casey', email: 'old@example.com' }]);
  return { w, s };
}

test('H8: a caseworker email changed after the preview -> nothing goes to the old address', async () => {
  const { w, s } = monthlyApp();
  stub(w, '_refreshBillingData', async () => {
    w.saveCaseworkersLS([{ id: 'cw1', name: 'Casey', email: 'new@example.com' }]);   // the server's copy
    return true;
  });
  const res = await w._doMonthlyEmailSendInner('old@example.com', 'Casey', '08/2026', [{ name: 'Ann' }, { name: 'Ben' }], 0, [], []);
  assert.strictEqual(s.sentTo, null);
  assert.strictEqual(res.ok, false);
  assert.match(s.alerts.join(' '), /caseworker or caseworker email changed/);
});

test('H8: if the latest data cannot be loaded, nothing is sent', async () => {
  const { w, s } = monthlyApp();
  stub(w, '_refreshBillingData', async () => false);
  const res = await w._doMonthlyEmailSendInner('old@example.com', 'Casey', '08/2026', [{ name: 'Ann' }], 0, [], []);
  assert.strictEqual(s.sentTo, null);
  assert.strictEqual(res.err, 'stale');
});

test('H8: the refresh reports failure when the server load fails', async () => {
  const w = loadApp(); resetStorage(w);
  stub(w, 'showDbError', () => {});
  stub(w, 'fetch', () => Promise.resolve(json({ error: 'down' }, 503)));
  // The harness replaces _refreshBillingData, so check the markers it reads.
  const p0 = w._profilesLoadOk, c0 = w._cwLoadOk;
  await Promise.all([w.loadProfilesAPI(), w.loadCaseworkersAPI()]);
  assert.strictEqual(w._profilesLoadOk, p0);
  assert.strictEqual(w._cwLoadOk, c0);
});

test('H8: a client already sent since the preview is left out', async () => {
  const { w, s } = monthlyApp();
  const p = w.getProfiles(); p.Ben.invoices[0].status = 'submitted'; w.saveProfilesLS(p);
  await w._doMonthlyEmailSendInner('old@example.com', 'Casey', '08/2026', [{ name: 'Ann' }, { name: 'Ben' }], 0, [], []);
  assert.strictEqual(JSON.stringify(s.atts), '["Ann"]');
  assert.match(s.alerts.join(' '), /Ben \(already sent\)/);
});

test('P3: a PDF that fails is named, left out, and not marked Submitted', async () => {
  const { w, s } = monthlyApp();
  stub(w, 'loadInvoiceForCapture', async (n) => { if (w._nameNow(n) === 'Ben') throw new Error('the signature it was signed with has been deleted'); });
  await w._doMonthlyEmailSendInner('old@example.com', 'Casey', '08/2026', [{ name: 'Ann' }, { name: 'Ben' }], 0, [], []);
  assert.strictEqual(JSON.stringify(s.atts), '["Ann"]');
  assert.strictEqual(JSON.stringify(s.claimedIds), '[1]', 'only Ann is reserved and marked Submitted');
  assert.strictEqual(w.getProfiles().Ben.invoices[0].status, 'draft');
  assert.match(s.alerts.join(' '), /Ben \(.*deleted/);
});

// ── H7: never a substitute signature ───────────────────────────────────────────────────────────
test('H7: an invoice signed with a deleted signature is not given another one', async () => {
  const w = loadApp(); resetStorage(w);
  w.saveSigsLS([{ id: 'other', data: 'data:image/png;base64,AAAA' }]);
  w.saveProfilesLS({ Ann: { clientName: 'Ann', invoices: [] } });
  ['clientName', 'clientName2', 'billingPeriod', 'billingPeriod2', 'medicaidId', 'hourlyRate', 'billTo', 'worker',
   'worker2', 'dateSubmitted', 'sigDate1', 'sigDate2', 'svcHH', 'svcMM', 'cplxHH', 'cplxMM', 'p1HH', 'p1MM', 'grandHH',
   'grandMM', 'showComplex'].forEach((id) => {
    if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend', '<input id="' + id + '">');
  });
  if (!w.document.getElementById('complexSection')) w.document.body.insertAdjacentHTML('beforeend', '<div id="complexSection"></div>');
  stub(w, 'rebuild', () => {}); stub(w, 'resetSigArea', () => {});
  let stamped = null;
  stub(w, 'stampSignatureData', (slot, data, id) => { stamped = id; });
  await assert.rejects(
    w.loadInvoiceForCapture('Ann', { data: { sigId: 'gone' } }, '08/2026'),
    /signature that has since been deleted/);
  assert.strictEqual(stamped, null);
  // A legacy invoice with no recorded signature still gets the primary one.
  await w.loadInvoiceForCapture('Ann', { data: {} }, '08/2026');
  assert.strictEqual(stamped, 'other');
});

// ── H11: the email log shows a count as text ───────────────────────────────────────────────────
test('H11: markup in attachmentCount is not rendered as HTML', () => {
  const w = loadApp(); resetStorage(w);
  if (!w.document.getElementById('emailAuditTableWrap')) w.document.body.insertAdjacentHTML('beforeend', '<div id="emailAuditTableWrap"></div>');
  w._renderEmailAuditTableFromArray([{ timestamp: Date.now(), success: true, recipient: 'a@b.c',
    attachmentCount: '<b id="injected">Sample</b>', clientNames: 'not a list' }]);
  assert.strictEqual(w.document.getElementById('injected'), null);
});

test('C2: the intake name step no longer stops on a name in use (7.15)', () => {
  const w = loadApp(); resetStorage(w);
  ['nc-first', 'nc-last'].forEach((id) => {
    if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend', '<input id="' + id + '">');
  });
  w.saveProfilesLS({ 'Jane Smith': { clientName: 'Jane Smith', invoices: [] } });
  w.document.getElementById('nc-first').value = 'jane';
  w.document.getElementById('nc-last').value = 'Smith';
  assert.strictEqual(w._icStepError(1), '');
  w.document.getElementById('nc-last').value = 'Smith Jr.';
  assert.strictEqual(w._icStepError(1), '');
});
