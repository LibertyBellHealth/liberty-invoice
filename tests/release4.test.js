'use strict';
// Release 4 (billing and privacy): sends are claimed and recorded on the server, an unconfirmed send is
// never retried on its own, clients with billing history are archived, and data is escaped where it lands.
const { test, afterEach } = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const path = require('path');
const { loadApp, resetStorage, serverSaved } = require('./harness');

const restore = [];
function stub(w, name, fn) { restore.push([w, name, w[name]]); w[name] = fn; }
afterEach(() => { while (restore.length) { const [w, n, f] = restore.pop(); w[n] = f; } });
const resp = (body, status) => ({ ok: (status || 200) < 400, status: status || 200,
  json: () => Promise.resolve(body), text: () => Promise.resolve(JSON.stringify(body)) });
const tick = (ms) => new Promise(r => setTimeout(r, ms || 20));

// ── the monthly send: claim → send → record ──
function monthly(opts) {
  opts = opts || {};
  const w = loadApp(); resetStorage(w);
  if (!w.document.getElementById('page-invoice')) w.document.body.insertAdjacentHTML('beforeend', '<div id="page-invoice" class="page"></div>');
  const s = { alerts: [], mails: 0, calls: [] };
  stub(w, 'showAlert', (m) => s.alerts.push(String(m)));
  stub(w, 'showToast', () => {}); stub(w, 'closeMonthlyInvModal', () => {}); stub(w, 'updateStats', () => {});
  stub(w, 'logEmailSend', () => {}); stub(w, 'validateInvoiceForSend', () => []);
  stub(w, 'loadInvoiceForCapture', async () => {}); stub(w, 'captureInvoicePDF', async () => 'PDF');
  stub(w, 'sendMailWithPDF', async () => { s.mails++; return opts.mail || { ok: true }; });
  w.SEND_RECORD_RETRY_MS = 0;
  stub(w, 'fetch', (url, o) => {
    url = String(url); const body = o && o.body ? JSON.parse(o.body) : null;
    s.calls.push({ url, body });
    if (/send-claim$/.test(url)) return Promise.resolve(opts.claim ? opts.claim(body) : resp({ claimed: body.invoice_ids }));
    if (/send-result$/.test(url)) return Promise.resolve(resp({ updated: [{ id: 7, status: body.outcome === 'sent' ? 'submitted' : 'draft', send_state: body.outcome, row_version: '00000000000000CC' }] }));
    return Promise.resolve(resp({}));
  });
  w.saveProfilesLS({ Ann: { clientName: 'Ann', clientStatus: 'active', startDate: '2026-01-01', caseworkerId: 'cw1',
    invoices: [{ billingPeriod: '08/2026', status: 'draft', dbId: 7, data: {} }] } });
  w.saveCaseworkersLS([{ id: 'cw1', name: 'Casey', email: 'casey@example.com' }]);
  serverSaved(w);
  const run = () => w._doMonthlyEmailSendInner('casey@example.com', 'Casey', '08/2026', [{ name: 'Ann' }], 0, [], []);
  return { w, s, run };
}
const inv = (w) => w.getProfiles().Ann.invoices[0];
const outcomes = (s) => s.calls.filter(c => /send-result$/.test(c.url)).map(c => c.body.outcome);

test('the invoices are claimed on the server before Outlook is asked to send', async () => {
  const { w, s, run } = monthly();
  const res = await run();
  const order = s.calls.map(c => c.url.split('/').pop());
  assert.ok(res.ok);
  assert.deepStrictEqual(order, ['send-claim', 'send-result']);
  assert.strictEqual(s.calls[0].body.invoice_ids[0], 7);
  assert.deepStrictEqual(outcomes(s), ['sent']);
  assert.strictEqual(inv(w).status, 'submitted', 'the server’s answer marks it Submitted');
  assert.strictEqual(inv(w).rowVersion, '00000000000000CC');
});

test('a refused claim sends nothing and says why', async () => {
  const { s, run } = monthly({ claim: () => resp({ error: 'x', invoices: [{ id: 7, status: 'draft', send_state: 'uncertain', stale: 0 }] }, 409) });
  const res = await run();
  assert.strictEqual(res.ok, false);
  assert.strictEqual(s.mails, 0, 'an unconfirmed earlier send must never be repeated');
  assert.match(s.alerts.join(' '), /Ann: the last send was never confirmed/);
});

test('a lost claim answer is asked again with the same attempt id', async () => {
  let n = 0;
  const { s, run } = monthly({ claim: (b) => { n++; if (n === 1) return Promise.reject(new TypeError('network')); return resp({ claimed: b.invoice_ids }); } });
  await run();
  const claims = s.calls.filter(c => /send-claim$/.test(c.url));
  assert.strictEqual(claims.length, 2);
  assert.strictEqual(claims[0].body.attempt_id, claims[1].body.attempt_id);
  assert.strictEqual(s.mails, 1);
});

test('an uncertain send is recorded as uncertain, stays Draft, and is not retried', async () => {
  const { w, s, run } = monthly({ mail: { ok: false, err: 'network', uncertain: true } });
  const res = await run();
  assert.strictEqual(res.ok, false); assert.ok(res.uncertain);
  assert.deepStrictEqual(outcomes(s), ['uncertain']);
  assert.strictEqual(s.mails, 1);
  assert.strictEqual(inv(w).status, 'draft');
  assert.strictEqual(inv(w).sendState, 'uncertain');
  assert.match(s.alerts.join(' '), /Do NOT send/);
});

test('a refused send is recorded as failed so it can be sent again', async () => {
  const { w, s, run } = monthly({ mail: { ok: false, status: 403, err: 'forbidden' } });
  await run();
  assert.deepStrictEqual(outcomes(s), ['failed']);
  assert.strictEqual(inv(w).status, 'draft');
});

test('an invoice the server never saved is not sent', async () => {
  const { w, s, run } = monthly();
  const p = w.getProfiles(); delete p.Ann.invoices[0].dbId; w.saveProfilesLS(p);
  await run();
  assert.strictEqual(s.mails, 0);
  assert.ok(!s.calls.some(c => /send-claim$/.test(c.url)));
});

test('an invoice whose last send is unconfirmed is left out of the next batch', async () => {
  const { w, s, run } = monthly();
  const p = w.getProfiles(); p.Ann.invoices[0].sendState = 'uncertain'; w.saveProfilesLS(p);
  await run();
  assert.strictEqual(s.mails, 0);
  assert.match(s.alerts.join(' '), /unconfirmed/);
});

// ── what Outlook's answer means ──
test('Outlook answers: refused = failed, no answer or a server error = uncertain', async () => {
  const w = loadApp(); resetStorage(w);
  w.spToken = 'tok';
  const att = [{ name: 'a.pdf', base64: 'QUJD' }];
  stub(w, 'fetch', () => Promise.resolve({ ok: false, status: 400, text: () => Promise.resolve('bad') }));
  assert.strictEqual(w.mailOutcome(await w.sendMailWithPDF('x@example.com', 'INVOICE', '', att)), 'failed');
  stub(w, 'fetch', () => Promise.resolve({ ok: false, status: 503, text: () => Promise.resolve('down') }));
  assert.strictEqual(w.mailOutcome(await w.sendMailWithPDF('x@example.com', 'INVOICE', '', att)), 'uncertain');
  stub(w, 'fetch', () => Promise.reject(new TypeError('Failed to fetch')));
  assert.strictEqual(w.mailOutcome(await w.sendMailWithPDF('x@example.com', 'INVOICE', '', att)), 'uncertain');
  stub(w, 'fetch', () => Promise.resolve({ ok: true, status: 202 }));
  assert.strictEqual(w.mailOutcome(await w.sendMailWithPDF('x@example.com', 'INVOICE', '', att)), 'sent');
});

// ── settling an unconfirmed send ──
test('an unconfirmed send appears on the Billing page and is settled by the owner', async () => {
  const w = loadApp(); resetStorage(w);
  w.saveProfilesLS({ Ann: { clientName: 'Ann', clientStatus: 'active', invoices: [
    { billingPeriod: '08/2026', status: 'draft', dbId: 7, sendState: 'uncertain', sendRecipient: 'casey@example.com', data: {} }] } });
  assert.match(w._billSendChecksHtml(), /not confirmed[\s\S]*Ann[\s\S]*It was sent/);
  const calls = [];
  stub(w, 'showConfirm', (m, ok) => ok());
  stub(w, 'showToast', () => {});
  stub(w, 'fetch', (url, o) => { calls.push({ url: String(url), body: JSON.parse(o.body) });
    return Promise.resolve(resp({ id: 7, status: 'submitted', send_state: 'sent', row_version: '00000000000000DD' })); });
  w.billingResolveSend('Ann', '08/2026', 'sent');
  await tick();
  assert.match(calls[0].url, /\/invoices\/7\/send-resolve$/);
  assert.strictEqual(calls[0].body.resolution, 'sent');
  assert.strictEqual(w.getProfiles().Ann.invoices[0].status, 'submitted');
  assert.strictEqual(w._billSendChecksHtml(), '');
});

test('a claim that never reported back counts as unconfirmed after 15 minutes', () => {
  const w = loadApp();
  const old = new Date(Date.now() - 16 * 60000).toISOString(), fresh = new Date().toISOString();
  assert.strictEqual(w.invoiceSendNeedsCheck({ sendState: 'sending', sendClaimedAt: old }), true);
  assert.strictEqual(w.invoiceSendNeedsCheck({ sendState: 'sending', sendClaimedAt: fresh }), false);
  assert.strictEqual(w.invoiceSendNeedsCheck({ sendState: 'failed' }), false);
});

// ── archive, never delete billing history ──
function clientApp(invStatus) {
  const w = loadApp(); resetStorage(w);
  const s = { confirms: [], deletes: 0, alerts: [] };
  stub(w, 'showConfirm', (m, ok, o) => { s.confirms.push({ m: String(m), title: o && o.title }); s.ok = ok; });
  stub(w, 'showAlert', (m) => s.alerts.push(String(m)));
  stub(w, 'navHome', () => {}); stub(w, 'addAuditEntry', () => {}); stub(w, 'logActivity', () => {});
  w.saveProfilesLS({ Ann: { clientName: 'Ann', clientStatus: 'active', invoices: [{ billingPeriod: '08/2026', status: invStatus, dbId: 7, data: {} }] } });
  w._store.setItem('lhca_id_map', JSON.stringify({ Ann: 5 }));
  w.activeProfileName = 'Ann';
  return { w, s };
}

test('a client with a sent invoice is offered Archive, never deleted', async () => {
  const { w, s } = clientApp('submitted');
  stub(w, 'fetch', () => { s.deletes++; return Promise.resolve(resp({})); });
  w.deleteClient();
  assert.strictEqual(s.confirms[0].title, 'Archive instead of delete');
  assert.strictEqual(s.deletes, 0);
  assert.ok(w.getProfiles().Ann);
});

test('archiving sets the status and saves it', async () => {
  const { w, s } = clientApp('paid');
  let saved = null;
  stub(w, 'saveProfileSP', (n, d) => { saved = d.clientStatus; return Promise.resolve(); });
  stub(w, 'showToast', () => {});
  w.deleteClient(); s.ok(); await tick();
  assert.strictEqual(saved, 'archived');
  assert.strictEqual(w.getProfiles().Ann.clientStatus, 'archived');
});

test('a delete the server refuses leaves the client in place', async () => {
  const { w, s } = clientApp('draft');
  stub(w, 'fetch', () => Promise.resolve(resp({ error: 'down' }, 500)));
  w.deleteClient(); await s.ok(); await tick();
  assert.ok(w.getProfiles().Ann, 'the client vanished locally while it still exists on the server');
  assert.match(s.alerts.join(' '), /was not deleted/);
});

test('a server answer of "has invoice history" turns a delete into the archive offer', async () => {
  const { w, s } = clientApp('draft');
  stub(w, 'fetch', () => Promise.resolve(resp({ error: 'x', hasInvoiceHistory: true }, 409)));
  w.deleteClient(); await s.ok(); await tick();
  assert.ok(w.getProfiles().Ann);
  assert.strictEqual(s.confirms[1].title, 'Archive instead of delete');
});

test('archived clients are hidden from "All Statuses" and shown when Archived is chosen', () => {
  const w = loadApp(); resetStorage(w);
  w.saveProfilesLS({ Ann: { clientName: 'Ann', clientStatus: 'archived' }, Ben: { clientName: 'Ben', clientStatus: 'active' } });
  const body = w.document.getElementById('clientTableBody');
  w.renderClientTable('all');
  assert.ok(!/Ann/.test(body.innerHTML) && /Ben/.test(body.innerHTML));
  w.renderClientTable('archived');
  assert.ok(/Ann/.test(body.innerHTML) && !/Ben/.test(body.innerHTML));
});

// ── confirmed writes only ──
test('a refused invoice status change goes back to what it was', async () => {
  const w = loadApp(); resetStorage(w);
  const alerts = [];
  stub(w, 'showAlert', (m) => alerts.push(String(m))); stub(w, 'showConfirm', (m, ok) => ok());
  stub(w, 'saveProfileSP', () => Promise.reject(new Error('This invoice is marked Paid and is locked.')));
  stub(w, 'renderOverviewPane', () => {}); stub(w, 'updateStats', () => {});
  w.saveProfilesLS({ Ann: { clientName: 'Ann', invoices: [{ billingPeriod: '08/2026', status: 'submitted', dbId: 7, data: {} }] } });
  const sel = { value: 'paid', className: '' };
  w.setInvoiceStatus('Ann', '08/2026', 'paid', sel);
  await tick();
  assert.strictEqual(w.getProfiles().Ann.invoices[0].status, 'submitted');
  assert.strictEqual(sel.value, 'submitted');
  assert.match(alerts.join(' '), /still submitted/);
});

// ── the shared request ──
test('apiRequest drops an answer that arrives after sign-out', async () => {
  const w = loadApp();
  let release;
  stub(w, 'fetch', () => new Promise(r => { release = () => r(resp({ ssn: 'secret' })); }));
  const p = w.apiRequest('GET', '/x');
  w.eval('_authGen++');
  release();
  const r = await p;
  assert.strictEqual(r.ok, false); assert.ok(r.stale); assert.strictEqual(r.data, undefined);
});

test('apiRequest gives up after its timeout and says so', async () => {
  const w = loadApp();
  stub(w, 'fetch', (u, o) => new Promise((res, rej) => { o.signal.addEventListener('abort', () => { const e = new Error('aborted'); e.name = 'AbortError'; rej(e); }); }));
  const r = await w.apiRequest('GET', '/x', undefined, { timeout: 10 });
  assert.strictEqual(r.ok, false); assert.ok(r.timedOut); assert.match(r.error, /did not answer in time/);
});

// ── escaping ──
test('statuses and pay rates are escaped where they land', () => {
  const w = loadApp();
  assert.strictEqual(w.cssToken('active" onmouseover="x'), 'activeonmouseoverx');
  assert.strictEqual(w.safeImgSrc('data:image/png;base64,QUJD'), 'data:image/png;base64,QUJD');
  assert.strictEqual(w.safeImgSrc('x" onerror="alert(1)'), '');
  assert.strictEqual(w.safeImgSrc('javascript:alert(1)'), '');
  assert.strictEqual(w.safeUrl('https://store.example.com/a.pdf?sig=1'), 'https://store.example.com/a.pdf?sig=1');
  assert.strictEqual(w.safeUrl('javascript:alert(1)'), '#');
  assert.strictEqual(w.safeUrl('//evil.example.com'), '#');
});

test('guard-html: data never goes raw into a status class, label or image source', () => {
  const src = fs.readFileSync(path.join(__dirname, '..', 'app.js'), 'utf8');
  const bad = [
    /(cs|st)-'\+st\+'/, /status-dot '\+st\+'/, />'\+clientStatusLabel\(/, />'\+stLabel\+'/,
    /'\+cg\.payRate\+'/, /src="'\+s\.data\+'/, /href="'\+esc\(d\.(url|downloadUrl)/,
  ].filter(re => re.test(src)).map(String);
  assert.deepStrictEqual(bad, [], 'use esc(), cssToken(), safeImgSrc() or safeUrl() (ENGINEERING-RULES.md #16)');
});

// The site serves every file in the repo root. Project notes must not be public.
test('every notes file at the site root is blocked from the live site', () => {
  const root = path.join(__dirname, '..');
  const cfg = JSON.parse(fs.readFileSync(path.join(root, 'staticwebapp.config.json'), 'utf8'));
  const blocked = new Set(cfg.routes.filter(r => r.statusCode === 404).map(r => r.route));
  const open = fs.readdirSync(root).filter(f => /\.md$/i.test(f)).filter(f => !blocked.has('/' + f));
  assert.deepStrictEqual(open, [], 'add a 404 route to staticwebapp.config.json');
  assert.ok(blocked.has('/.github/*') && blocked.has('/tests/*'));
});

// ChatGPT round 2, #1: a client edited on this device but not saved kept its local caseworker through the
// server refresh, so the invoice could go to a caseworker the server never had.
test('a client with unsaved changes on this device is left out of a batch', async () => {
  const { w, s, run } = monthly();
  const p = w.getProfiles(); p.Ann._unsaved = true; w.saveProfilesLS(p);
  await run();
  assert.strictEqual(s.mails, 0);
  assert.match(s.alerts.join(' '), /Ann \(has changes on this device that are not saved/);
});

test('a caseworker with unsaved changes is not emailed', async () => {
  const { w, s, run } = monthly();
  w.saveCaseworkersLS([{ id: 'cw1', name: 'Casey', email: 'casey@example.com', _unsaved: true }]);
  await run();
  assert.strictEqual(s.mails, 0);
});
