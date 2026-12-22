'use strict';
// Release 9.3, website half: say which version a change is about, pass on the server's reason, and
// never promise more than is known.
const { test, afterEach, after } = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const path = require('path');
const { loadApp, resetStorage, serverSaved } = require('./harness');

const restore = [];
function stub(w, name, fn) { restore.push([w, name, w[name]]); w[name] = fn; }
afterEach(() => { while (restore.length) { const [w, n, f] = restore.pop(); w[n] = f; } });
after(() => loadApp().close());
const $ = (w, id) => w.document.getElementById(id);
const plain = (v) => JSON.parse(JSON.stringify(v));
const tick = (ms) => new Promise((r) => setTimeout(r, ms || 15));
const resp = (body, status) => ({ ok: (status || 200) < 400, status: status || 200, json: async () => body, text: async () => JSON.stringify(body), headers: { get: () => null } });
const PAGE = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8').replace(/^[\s\S]*<body[^>]*>/, '').replace(/<script[\s\S]*?<\/script>/g, '');
const NOV = '11/2026';
const inv = (extra) => Object.assign({ billingPeriod: NOV, status: 'draft', savedAt: '12/1/2026, 9:00:00 AM', data: { hourlyRate: '27.00' } }, extra || {});

function app(invoices, reply) {
  const w = loadApp(); resetStorage(w); w.document.body.innerHTML = PAGE;
  const s = { alerts: [], ask: null, calls: [], audits: [] };
  ['renderOverviewPane', 'updateStats', 'renderSidebarClients', 'renderClientTable', 'revalidate', 'addAuditEntry', 'renderUndoBanner', 'logActivity',
    'previewMonthlyInvoices', 'loadProfilesAPI', 'showToast', 'logEmailSend', 'closeMonthlyInvModal'].forEach((f) => stub(w, f, () => {}));
  stub(w, '_auditClientRef', (r, m) => s.audits.push(m));
  stub(w, 'isInvoiceAdmin', () => true);
  stub(w, 'showAlert', (m) => s.alerts.push(String(m)));
  stub(w, 'showConfirm', (m, ok) => { s.ask = { m: String(m), ok }; });
  stub(w, 'fetch', async (url, o) => { const c = { url: String(url), method: (o && o.method) || 'GET', body: o && typeof o.body === 'string' ? JSON.parse(o.body) : null }; s.calls.push(c); return (reply && reply(c)) || resp({}); });
  w._store.setItem('lhca_clients', JSON.stringify({ c1: { _name: 'Pat Doe', clientName: 'Pat Doe', _dbId: 1, clientStatus: 'active', startDate: '2025-01-01', medicaidId: '1111', caseworkerId: 'cw1', invoices: invoices || [] } }));
  w._clientCacheOk = null; w._profilesCache = null;
  w.saveCaseworkersLS([{ id: 'cw1', name: 'Casey', email: 'casey@example.com' }]);
  serverSaved(w);
  w.eval("activeProfileName=null;_activeKey=null;_histCards=null;unsavedChanges=false;_setActiveClient('c1')");
  s.rec = () => w.getClients().c1;
  return { w, s };
}

test('a claim carries the versions behind the PDF, and the ids an older server reads', async () => {
  const { w, s } = app([inv({ dbId: 7 })]);
  const p = w.getClients(); p.c1.invoices[0].rowVersion = 'V7'; p.c1._rowVersion = 'C1'; w.saveClients(p);
  await w.claimInvoiceSend([w._sendPin(s.rec().invoices[0], s.rec())], 'casey@example.com', false);
  const b = s.calls[0].body;
  assert.deepStrictEqual([b.invoices, b.invoice_ids], [[{ id: 7, version: 'V7', client_version: 'C1' }], [7]]);
  assert.strictEqual(s.rec().invoices[0].sendRecipient, 'casey@example.com');
});

test('the monthly send pins the version before the PDF is made', async () => {
  const { w, s } = app([inv({ dbId: 7 })], (c) => (/send-claim/.test(c.url) ? resp({ error: 'x', invoices: [{ id: 7, status: 'draft', send_state: '' }] }, 409) : null));
  const p = w.getClients(); p.c1.invoices[0].rowVersion = 'V1'; w.saveClients(p); 
  let mails = 0;
  stub(w, '_refreshBillingData', async () => true); stub(w, '_billingRecheck', () => ''); stub(w, 'validateInvoiceForSend', () => []);
  stub(w, 'loadInvoiceForCapture', async () => {});
  stub(w, 'captureInvoicePDF', async () => { const q = w.getClients(); q.c1.invoices[0].rowVersion = 'V2'; w.saveClients(q); return 'PDF'; });
  stub(w, 'sendMailWithPDF', async () => { mails++; return { ok: true }; });
  await w._doMonthlyEmailSendInner('casey@example.com', 'Casey', NOV, [{ key: 'c1', name: 'Pat Doe' }], 0, [], []);
  assert.strictEqual(s.calls.find((c) => /send-claim/.test(c.url)).body.invoices[0].version, 'V1');
  assert.strictEqual(mails, 0);
  assert.match(s.alerts.join(), /changed after the PDF was made/);
});

test('only a draft can be deleted; the reason is said', () => {
  for (const status of ['submitted', 'paid']) {
    const { w, s } = app([inv({ dbId: 7, status })]);
    w.renderInvHistory(); w.deleteInv(0);
    assert.strictEqual(s.ask, null); assert.match(s.alerts[0], /change it back to Draft first/);
  }
});

test('a delete names the version seen; the server’s refusal is explained and nothing is removed or logged', async () => {
  const { w, s } = app([inv({ dbId: 7 })], (c) => (c.method === 'DELETE' ? resp({ error: 'This invoice changed after your page loaded.', changed: true }, 409) : null));
  const seen = s.rec().invoices[0].rowVersion;
  w.renderInvHistory(); w.deleteInv(0);
  const p = w.getClients(); p.c1.invoices[0].rowVersion = 'later'; w.saveClients(p);
  s.ask.ok(); await tick();
  assert.match(s.calls[0].url, new RegExp('/invoices/7\\?expected_version=' + seen + '$'));
  assert.match(s.alerts[0], /was not deleted. This invoice changed after your page loaded/);
  assert.deepStrictEqual([s.rec().invoices.length, s.audits.length], [1, 0]);
});

test('a delete is logged once: by the server, or here for an older server', async () => {
  for (const [body, n] of [[{ deleted: 1, audited: true }, 0], [{}, 1]]) {
    const { w, s } = app([inv({ dbId: 7 })], () => resp(body));
    w.renderInvHistory(); w.deleteInv(0); s.ask.ok(); await tick();
    assert.deepStrictEqual([s.rec().invoices.length, s.audits.length], [0, n]);
  }
});

test('undo keeps an invoice someone added a note to, and names what the server refused', async () => {
  const { w, s } = app([inv({ dbId: 7, id: 'g1', autoGenerated: true })], (c) => (c.method === 'DELETE' ? resp({ error: 'changed', changed: true }, 409) : null));
  const batch = { id: 'b1', period: NOV, timestamp: Date.now(), invoices: [{ clientId: 1, clientName: 'Pat Doe', invoiceId: 'g1', dataHash: w._quickInvoiceHash(s.rec().invoices[0].data) }] };
  stub(w, '_getAutoGenUndoStack', () => [batch]); stub(w, '_saveAutoGenUndoStack', () => {});
  w.undoAutoGenBatch('b1'); s.ask.ok(); await tick(40);
  assert.match(s.calls.find((c) => c.method === 'DELETE').url, /expected_version=.+/);
  assert.match(s.alerts.join(), /Kept, because they changed[^]*Pat Doe/);
  assert.strictEqual(s.rec().invoices.length, 1);
  const p = w.getClients(); p.c1.invoices[0].invoiceNote = 'call first'; w.saveClients(p);
  assert.deepStrictEqual([w._autoGenBatchStatus(batch).ok, w._autoGenBatchStatus(batch).edited], [0, 1]);
});

test('settling a send names the attempt the question was about', async () => {
  const { w, s } = app([inv({ dbId: 7, sendState: 'uncertain', sendRecipient: 'casey@example.com' })]);
  const seen = s.rec().invoices[0].rowVersion;
  w.billingResolveSend('c1', NOV, 'not_sent');
  const p = w.getClients(); p.c1.invoices[0].rowVersion = 'later'; w.saveClients(p);
  s.ask.ok(); await tick();
  assert.strictEqual(s.calls.find((c) => /send-resolve/.test(c.url)).body.expected_version, seen);
});

test('an emailed or unconfirmed invoice counts as billing history', () => {
  const w = loadApp();
  for (const x of [{ status: 'paid' }, { sendState: 'uncertain' }, { sendState: 'sending' }, { sendState: 'sent' }]) assert.ok(w.clientHasInvoiceHistory({ invoices: [inv(x)] }));
  assert.ok(!w.clientHasInvoiceHistory({ invoices: [inv({ sendState: 'failed' }), inv()] }));
});

test('the new rate is used only after the server accepts it, and only the owner can set it', async () => {
  let reply = resp({ error: 'Only the account owner can change the billing rate.' }, 403);
  const { w, s } = app([], (c) => (/settings$/.test(c.url) ? reply : null));
  w.eval("_apiToken='t'"); w.localStorage.setItem('lhca_state_rate', '27.00');
  const save = async () => { $(w, 'stateRateInput').value = '28'; w.saveStateRate(); await tick(); return $(w, 'stateRateStatus').textContent; };
  assert.match(await save(), /Not saved.*Only the account owner.*still use \$27\.00/);
  assert.strictEqual(w.stateRate(), '27.00');
  reply = resp({}); assert.match(await save(), /Saved — \$28\.00/); assert.strictEqual(w.stateRate(), '28.00');
  w.localStorage.setItem('lhca_state_rate', '27.00'); s.calls.length = 0;
  stub(w, 'isInvoiceAdmin', () => false); await save();
  assert.deepStrictEqual([s.calls.length, w.stateRate()], [0, '27.00']);
  w.localStorage.removeItem('lhca_state_rate');
});

test('approved hours show as numbers or not at all', () => {
  const w = loadApp();
  assert.strictEqual(w._authHM({ hours: '5', minutes: 7 }), '5:07');
  for (const a of [{ hours: '<img src=x>' }, { hours: 5, minutes: '<b>' }, { hours: null }, { hours: '' }, null]) assert.strictEqual(w._authHM(a), '');
});

test('a partial SSN filled in by a card is caught like a typed one', () => {
  const w = loadApp(); 
  const host = w.document.createElement('div'); host.innerHTML = '<input id="zz-ssn" data-ff="ssn">'; w.document.body.appendChild(host);
  const el = host.firstChild; stub(w, '_ffType', (e) => (e === el ? 'ssn' : ''));
  el.value = '123-45-678'; assert.strictEqual(w.ffCheck('zz-', host), false);
  el.value = '123-45-6789'; assert.strictEqual(w.ffCheck('zz-', host), true);
  host.remove();
});

test('a restore carries an unconfirmed send and reports an incomplete SSN', async () => {
  const { w, s } = app([], () => resp({ id: 5, invoicesSkipped: [] }));
  let r = await w.restoreClientOnServer('Ann Lee', { ssn: '123-45', invoices: [inv({ sendState: 'uncertain', sendRecipient: 'casey@example.com', sendClaimedAt: 'T' })] });
  const b = s.calls[0].body;
  assert.deepStrictEqual([b.invoices[0].send_state, b.invoices[0].send_recipient, b.invoices[0].send_claimed_at, 'ssn' in b.client, r.ssnIncomplete], ['uncertain', 'casey@example.com', 'T', false, true]);
  r = await w.restoreClientOnServer('Ann Lee', { ssn: '***-**-6789' }); assert.ok(!r.ssnIncomplete);
});

test('a paid or in-flight invoice refused by the server is not called someone else’s edit', async () => {
  const { w, s } = app([inv({ dbId: 7 })], (c) => (/\/invoices$/.test(c.url) && c.method === 'POST' ? resp({ error: 'This invoice is being emailed.', sendUnresolved: true, id: 7 }, 409) : null));
  const p = w.getClients(); p.c1.invoices[0].data.hourlyRate = '26.00'; w.saveClients(p);
  let err = null; try { await w.syncNewInvoices('Pat Doe', s.rec()); } catch (e) { err = e; }
  assert.ok(s.calls.some((c) => /\/invoices$/.test(c.url)), 'it was sent');
  assert.match(String(err && err.message), /being emailed/);
  assert.ok(!/someone else/.test(err.message));
  await tick(); assert.match(s.ask.m, /being emailed[^]*Discard them/); assert.ok(!/Someone else/.test(s.ask.m));
  stub(w, 'saveProfileSP', async () => ({}));
  s.ask.ok(); assert.strictEqual(s.rec().invoices.length, 0, 'the local copy goes; the reload brings the server’s');
});

test('Send All keeps not sent, not confirmed and not recorded apart', async () => {
  const { w, s } = app([inv({ dbId: 7 })]);
  w.spToken = 't'; w.eval("spToken='t'");
  const run = async (res) => { s.alerts.length = 0; stub(w, 'validateInvoiceForSend', () => []); stub(w, '_doMonthlyEmailSend', async () => { if (res instanceof Error) throw res; return res; });
    await w.sendAllCaseworkerEmails(NOV); await s.ask.ok(); return s.alerts.join(); };
  assert.strictEqual(await run({ ok: true, recorded: true }), '');
  assert.match(await run({ ok: false }), /^NOT sent/);
  for (const r of [{ ok: false, uncertain: true }, new Error('x')]) { const m = await run(r); assert.match(m, /^NOT CONFIRMED/); assert.ok(!/run Send All again/.test(m)); }
  assert.match(await run({ ok: true, recorded: false }), /not recorded as Submitted. Do not send again/);
});

test('the signing page only promises an email that went out', () => {
  const page = fs.readFileSync(path.join(__dirname, '..', 'sign.html'), 'utf8');
  const expr = page.match(/\$\('successMail'\)\.textContent = ([\s\S]*?);\n/)[1];
  const say = (data) => new Function('data', 'return ' + expr)(data);
  assert.strictEqual(say({ emailed: 'sent', recipientEmail: 'a@example.com' }), 'A copy has been emailed to a@example.com.');
  for (const emailed of ['failed', 'uncertain', undefined]) assert.match(say({ emailed }), /download your copy now/);
});
