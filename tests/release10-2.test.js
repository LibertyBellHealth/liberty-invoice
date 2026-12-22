'use strict';
// Release 10.2: what was sent stays on record, unknown sends read as unknown, a failed Retry keeps its notice,
// and an open authorization form does not overwrite a newer one.
const { test, after } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const tick = (ms) => new Promise((r) => setTimeout(r, ms || 5));
const plain = (o) => JSON.parse(JSON.stringify(o));
after(() => loadApp().close());
const real = {};
function stub(w, n, f) { if (!(n in real)) real[n] = w[n]; w[n] = f; }
const CW = { id: 'cw1', name: 'Casey', email: 'casey@example.com', agency: 'MDHHS - Test', org: 'MDHHS' };
const auth = (hours, effectiveDate, x) => Object.assign({ hours, minutes: 0, effectiveDate, tasks: [{ task: 'Bathing', freq: '7 days per week' }] }, x);
const time = (hh, x) => Object.assign({ svcHH: hh, svcMM: '00', hasComplex: false, medicaidId: '1', sigId: '1' }, x);
const client = (a, x) => Object.assign({ clientName: 'Ann', medicaidId: '1', clientStatus: 'active', caseworkerId: 'cw1', worker: 'Casey', startDate: '2026-12-01', authorization: a, invoices: [] }, x);
function app(prof) {
  const w = loadApp(); Object.keys(real).forEach((n) => { w[n] = real[n]; }); resetStorage(w);
  w.eval("_apiToken='t'; spToken='x'; activeProfileName=null; _activeKey=null; _savesInFlight=0;");
  const s = { alerts: [], confirms: [], saves: [] };
  stub(w, 'fetch', async () => { throw new Error('offline'); });
  stub(w, 'showAlert', (m) => s.alerts.push(String(m)));
  stub(w, 'showConfirm', (m, ok, o) => { s.confirms.push(String(m)); s.ok = ok; s.opt = o; });
  stub(w, 'saveProfileSP', async (n, p) => { s.saves.push(plain(p)); });
  ['showToast', 'updateStats', 'renderSidebarClients', 'aiTrack', 'switchTab', 'logActivity', 'batchSaveWithSummary', 'renderOverviewPane', 'previewMonthlyInvoices'].forEach((n) => { if (typeof w[n] === 'function') stub(w, n, () => Promise.resolve({})); });
  w.saveSigsLS([{ id: '1', data: 'x' }]); w.saveCaseworkersLS([CW]);
  if (prof) { w.saveProfilesLS({ Ann: prof }); w._setActiveClient(w._clientRef('Ann')); }
  s.ann = () => w.getProfiles().Ann;
  w.document.querySelectorAll('#saveStatusToast').forEach((e) => e.remove());   // an earlier test's notice
  if (!w.document.getElementById('dupWarning')) w.document.body.insertAdjacentHTML('beforeend', '<div id="dupWarning"></div>');
  return { w, s };
}

const T1 = '2027-01-02T15:00:00.000Z', T2 = '2027-01-03T15:00:00.000Z';
const inv = (data, x) => Object.assign({ dbId: 7, rowVersion: 'A'.repeat(16), billingPeriod: '12/2026', status: 'submitted', savedAt: 'x', sendState: 'sent', sendClaimedAt: T1, sendRecipient: 'casey@example.com', data }, x);
const billed = (w, i) => w._billHM(w._billHours(i));
const the = (s) => s.ann().invoices[0];
// The invoice screen holding `form`; `answer` is what Outlook says.
function screen(i, form, answer) {
  const { w, s } = app(client(auth(31, '12/01/2026'), { invoices: [i] }));
  ['clientName', 'billingPeriod', 'worker'].forEach((id) => { if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend', `<input id="${id}">`); });
  w.document.getElementById('clientName').value = 'Ann'; w.document.getElementById('billingPeriod').value = '12/2026';
  s.form = form; s.audit = [];
  stub(w, 'captureFullInvoice', () => plain(s.form)); stub(w, 'captureInvoicePDF', async () => 'UERG');
  stub(w, '_confirmInvoiceTo', async () => true); stub(w, '_sendPin', () => ({ id: 7 }));
  stub(w, 'claimInvoiceSend', async () => ({ ok: true, attemptId: 'attempt-1' }));
  stub(w, 'sendMailWithPDF', async () => answer);
  stub(w, 'recordInvoiceSend', async (a, o) => [{ id: 7, status: the(s).status === 'submitted' || o === 'sent' ? 'submitted' : 'draft', send_state: o }]);
  stub(w, 'logEmailSend', (e) => s.audit.push(plain(e)));
  s.send = async () => { const p = w.sendEmail(); await tick(); if (s.confirms.length) { s.ok(); s.confirms.length = 0; } await p; };
  return { w, s };
}
const REFUSED = { ok: false, status: 500, err: 'refused' }, LOST = { ok: false, uncertain: true, err: 'dropped' };

// ── what was sent ───────────────────────────────────────────────
test('30 hours sent, changed to 25, resend refused: 30 hours is still what was submitted', async () => {
  const { w, s } = screen(inv(time('30')), time('25'), REFUSED); await s.send();
  assert.deepStrictEqual([the(s).status, the(s).data.svcHH, the(s).data.lastSent.data.svcHH], ['submitted', '25', '30']);
  assert.strictEqual(billed(w, the(s)), '30:00'); assert.strictEqual(w._billAmount(the(s)), '$810.00');
  assert.match(w._sentNote(the(s)), /has 30:00 \(\$810\.00\); the change to 25:00 \(\$675\.00\) has not been emailed/);
  assert.match(s.alerts.join(), /saved but was not emailed/);
  assert.strictEqual(s.saves[0].invoices[0].data.lastSent.data.svcHH, '30', 'on the server before Outlook is asked');
  s.form = time('24'); await s.send();
  assert.strictEqual(the(s).data.lastSent.data.svcHH, '30', 'a second try does not replace it with the first correction');
  assert.strictEqual(the(s).data.lastSent.data.lastSent, undefined);
});
test('the corrected invoice accepted: 25 hours is what was submitted, now and after a reload', async () => {
  const { w, s } = screen(inv(time('30')), time('25'), { ok: true }); await s.send();
  assert.strictEqual(w._pendingSent(the(s)), null); assert.strictEqual(billed(w, the(s)), '25:00'); assert.strictEqual(w._sentNote(the(s)), '');
  const again = (x) => w._pendingSent(Object.assign(plain(the(s)), x));
  assert.strictEqual(again({ sendClaimedAt: T2 }), null); assert.ok(again({ sendClaimedAt: T1 }), 'the first send is not the second');
  assert.ok(again({ sendState: 'failed', sendClaimedAt: T2 })); assert.ok(again({ sendState: '', sendClaimedAt: T2 }));
  s.form = time('20'); w._doSaveInvoiceToClient('12/2026', w._curRef());
  assert.strictEqual(the(s).data.lastSent.data.svcHH, '25', 'the newer sent version replaces the old one');
  assert.strictEqual(the(s).data.lastSent.data.lastSent, undefined, 'and does not carry it inside');
});
test('overwriting a Submitted invoice without sending keeps the sent version, and undoing the change drops it', () => {
  const { w, s } = screen(inv(time('30')), time('25'));
  w.saveInvoiceToClient(); assert.match(s.confirms[0], /version you sent stays on record/); s.ok();
  assert.strictEqual(billed(w, the(s)), '30:00');
  s.form = time('30', { cplxHH: '' }); w._doSaveInvoiceToClient('12/2026', w._curRef());
  assert.strictEqual(the(s).data.lastSent, undefined); assert.strictEqual(w._sentNote(the(s)), '');
});
test('sent and corrected without a reload in between: the next accepted send settles it', async () => {
  const { w, s } = screen(inv(time('30'), { status: 'draft', sendState: '', sendClaimedAt: '' }), time('30'), { ok: true }); await s.send();
  assert.strictEqual(the(s).status, 'submitted'); await tick(15);
  s.form = time('25'); w._doSaveInvoiceToClient('12/2026', w._curRef());
  assert.strictEqual(billed(w, the(s)), '30:00'); await tick(15);
  await s.send(); assert.strictEqual(billed(w, the(s)), '25:00');
});
test('a Draft keeps no sent copy; one marked Submitted by hand is settled by its first accepted email', () => {
  const { w, s } = screen(inv(time('30'), { status: 'draft', sendState: '' }), time('25')); w._doSaveInvoiceToClient('12/2026', w._curRef());
  assert.strictEqual(the(s).data.lastSent, undefined);
  const b = screen(inv(time('30'), { sendState: '', sendClaimedAt: '' }), time('25')); b.w._doSaveInvoiceToClient('12/2026', b.w._curRef());
  assert.strictEqual(billed(b.w, the(b.s)), '30:00');
  assert.strictEqual(b.w._pendingSent(Object.assign(plain(the(b.s)), { sendState: 'sent', sendClaimedAt: '2020-01-01T00:00:00Z' })), null, 'even when this computer\'s clock is ahead');
});
test('the approval check on a resend compares with what was sent, not with the refused change', async () => {
  const { w, s } = screen(inv(time('30')), time('25'), REFUSED); await s.send();
  const c = s.ann(); c.authorization = auth(20, '12/01/2026'); w.saveProfilesLS({ Ann: c }); w._setActiveClient(w._clientRef('Ann'));
  s.alerts.length = 0; await s.send(); assert.match(s.alerts.join(), /25:00\) exceeds the authorized 20:00/);
});
test('Payments shows the sent amount, says what changed, and View opens the sent version', async () => {
  const { w, s } = screen(inv(time('30')), time('25')); w._doSaveInvoiceToClient('12/2026', w._curRef());
  if (!w.document.getElementById('billingBody')) w.document.body.insertAdjacentHTML('beforeend', '<div id="billingBody"></div>');
  stub(w, 'isInvoiceAdmin', () => true); w.eval("_billTab='payments';_billPeriod='12/2026'"); w.renderBillingPage();
  const html = w.document.getElementById('billingBody').innerHTML;
  assert.match(html, /\$810\.00<\/td>/); assert.match(html, /has not been emailed/); assert.match(html, /,\s*true\)["&]/);
  if (!w.document.getElementById('page-invoice')) w.document.body.insertAdjacentHTML('beforeend', '<div id="page-invoice" class="page"></div>');
  const shown = []; stub(w, '_captureInvoiceFor', async (r, i) => { shown.push(i.data.svcHH); throw new Error('stop'); }); stub(w.console, 'error', () => {});
  await w.previewClientInvoice('Ann', '12/2026', true); await w.previewClientInvoice('Ann', '12/2026');
  assert.deepStrictEqual(shown, ['30', '25']);
});

// ── the email history ───────────────────────────────────────────
test('a lost answer is logged as uncertain with its attempt, a refusal as failed', async () => {
  for (const [ans, want] of [[LOST, 'uncertain'], [REFUSED, 'failed'], [{ ok: true }, 'sent']]) {
    const { s } = screen(inv(time('30'), { status: 'draft', sendState: '' }), time('30'), ans); await s.send();
    assert.deepStrictEqual([s.audit[0].outcome, s.audit[0].attemptId, s.audit[0].success], [want, 'attempt-1', want === 'sent']);
  }
});
test('the history and its CSV say Unconfirmed, and older entries still read Sent or Failed', async () => {
  const { w } = app(); w.document.body.insertAdjacentHTML('beforeend', '<div id="emailAuditTableWrap"></div>');
  const rows = [{ outcome: 'uncertain', success: false, attemptId: 'attempt-1' }, { success: true }, { success: false, errorMsg: 'boom' }, { outcome: 'checked_sent', success: true }, { outcome: 'checked_not_sent', success: false }];
  w._renderEmailAuditTableFromArray(rows);
  const last = [...w.document.querySelectorAll('#emailAuditTableWrap tbody tr')].map((r) => r.lastElementChild.textContent).reverse();
  assert.match(last[0], /^Unconfirmed/); assert.strictEqual(last[1], 'Sent'); assert.strictEqual(last[2], 'Failed: boom'); assert.match(last[3], /it was sent/); assert.match(last[4], /it was not sent/);
  let csv = ''; const B = w.Blob; w.Blob = function (p) { csv = p.join(''); }; w.URL.createObjectURL = () => 'blob:x'; w.URL.revokeObjectURL = () => {};
  try { w._doEmailAuditCSVDownload(rows); } finally { w.Blob = B; }
  assert.deepStrictEqual(csv.split('\n').slice(1).map((l) => l.split(',')[8]), ['UNCONFIRMED', 'YES', 'NO', 'YES (CHECKED)', 'NO (CHECKED)']);
  assert.match(csv.split('\n')[1], /attempt-1$/);
});
test('the saved summary says not confirmed, and the owner\'s check in Outlook is logged', async () => {
  const { w, s } = app(client(null, { invoices: [inv(time('30'), { status: 'draft', sendState: 'uncertain' })] })); const sent = [];
  stub(w, 'fetch', async (u, o) => { sent.push(JSON.parse(o.body)); return { ok: true, status: 200, json: async () => ({}) }; });
  w.logEmailSend({ recipient: 'a', clientNames: ['Ann'], success: false, outcome: 'uncertain' }); assert.match(sent[0].summary, /not confirmed$/);
  stub(w, 'apiRequest', async () => ({ ok: true, data: { id: 7, status: 'submitted', send_state: 'sent' } }));
  w.billingResolveSend(w._clientRef('Ann'), '12/2026', 'sent'); await s.ok();
  assert.match(sent[1].summary, /checked in Outlook, it was sent$/); assert.strictEqual(JSON.parse(sent[1].metadata).type, 'check');
});

// ── Retry ───────────────────────────────────────────────────────
test('the notice stays through failed retries and goes only when one works', async () => {
  const { w } = app(); let fail = true, n = 0;
  w._showSaveStatus('failed', 'Send result', () => { n++; return fail ? Promise.reject(new Error('down')) : Promise.resolve(); });
  const el = () => w.document.getElementById('saveStatusToast'), btn = () => w.document.getElementById('_sstRetryBtn');
  for (let i = 1; i <= 2; i++) { btn().click(); assert.strictEqual(btn().disabled, true); assert.strictEqual(w._hasUnsavedWork(), true); btn().click(); await tick(); assert.strictEqual(n, i); assert.match(el().textContent, /Send result/); assert.strictEqual(btn().disabled, false); }
  fail = false; btn().click(); await tick(); assert.strictEqual(el().style.display, 'none'); assert.strictEqual(w.eval('Object.keys(_saveFails).length'), 0);
});
test('a retry that throws, and one that posts its own new notice, are both kept', async () => {
  const { w } = app(); const btn = () => w.document.getElementById('_sstRetryBtn');
  w._showSaveStatus('failed', 'A', () => { throw new Error('x'); }); btn().click(); await tick(); assert.strictEqual(btn().disabled, false);
  w.eval('_saveFails={}'); w._showSaveStatus('failed', 'B', async () => { w._showSaveStatus('failed', 'B', async () => {}); }); btn().click(); await tick();
  assert.strictEqual(w.eval('Object.keys(_saveFails).length'), 1); btn().click(); await tick(); assert.strictEqual(w.eval('Object.keys(_saveFails).length'), 0);
});
test('a send result that cannot be recorded keeps its notice until it is, or was settled elsewhere', async () => {
  const { w } = app(client(null, { invoices: [inv(time('30'), { status: 'draft', sendState: 'sending' })] })); let status = 0;
  w.eval('SEND_RECORD_RETRY_MS=0'); stub(w, '_refreshBillingData', async () => true);
  stub(w, 'apiRequest', async () => (status === 200 ? { ok: true, status, data: { updated: [{ id: 7, status: 'submitted', send_state: 'sent' }] } } : { ok: false, status }));
  const left = () => w.eval('Object.keys(_saveFails).length'), retry = async () => { w.document.getElementById('_sstRetryBtn').click(); await tick(40); };
  await w.recordSendOutcome('attempt-1', 'sent', { ok: true }, ['Ann'], '12/2026', 'a'); assert.strictEqual(left(), 1);
  await retry(); await retry(); assert.strictEqual(left(), 1); status = 200; await retry(); assert.strictEqual(left(), 0);
  status = 0; await w.recordSendOutcome('attempt-1', 'sent', { ok: true }, ['Ann'], '12/2026', 'a'); status = 409; await retry(); assert.strictEqual(left(), 0);
});

// ── the authorization form ──────────────────────────────────────
const pane = (w) => { if (!w.document.getElementById('authContent')) w.document.body.insertAdjacentHTML('beforeend', '<div id="authContent"></div>'); w.renderAuthPane(true); };
const theirs = (w, x) => { const p = w.getProfiles(); Object.assign(p.Ann, x); w.saveProfilesLS(p); };   // a refresh brings another person's save
test('hours someone else changed while the form was open are not overwritten without asking', async () => {
  const { w, s } = app(client(auth(20, '12/01/2026'))); stub(w, '_whenSaved', () => {}); pane(w);
  theirs(w, { authorization: auth(31, '12/01/2026') });
  w.document.getElementById('ei-auth-rate').value = '28'; w.saveAuthPane();
  assert.match(s.confirms[0], /On file now: 31:00 a month, effective 12\/01\/2026/); assert.strictEqual(s.saves.length, 0); assert.strictEqual(s.ann().authorization.hours, 31);
  s.ok(); assert.strictEqual(s.confirms.length, 1); assert.deepStrictEqual([s.ann().authorization.hours, s.ann().authorization.rate], [20, '28']);
});
test('nothing changed, or only how it was stored: the form saves without a question', () => {
  const { w, s } = app(client(auth(20, '12/01/2026'))); stub(w, '_whenSaved', () => {}); pane(w);
  theirs(w, { authorization: { tasks: [{ freq: '7 days per week', task: 'Bathing', perDay: '' }], effectiveDate: '12/01/2026', minutes: '0', hours: '20', rate: null } });
  w.saveAuthPane(); assert.deepStrictEqual([s.confirms.length, s.saves.length], [0, 1]);
});
test('a change that arrives while the renewal question is open is not overwritten either', () => {
  const { w, s } = app(client(auth(20, '12/01/2026'))); stub(w, '_whenSaved', () => {}); pane(w);
  w.document.getElementById('ei-auth-eff').value = '01/01/2027'; w.saveAuthPane(); assert.match(s.confirms[0], /new approval/);
  theirs(w, { authorization: auth(31, '12/01/2026') }); s.ok();
  assert.strictEqual(s.saves.length, 0); assert.match(s.confirms[1], /Someone else changed/);
});
test('the carrier schedule form is guarded the same way; posted units are not part of it', () => {
  const ca = { week: [8, 0, 0, 0, 0, 0, 0], startDate: '2026-12-01', unitMinutes: 15, rate: '7.46' };
  const { w, s } = app(client(null, { program: 'carrier', carrier: 'DAAA', carrierAuth: ca })); stub(w, '_whenSaved', () => {}); stub(w, '_caQueueSave', () => { s.saves.push(1); });
  pane(w); theirs(w, { carrierAuth: Object.assign({}, ca, { posted: { '2026-12': 4 } }) }); w.saveCarrierAuthPane();
  assert.deepStrictEqual([s.alerts, s.confirms.length, s.saves.length], [[], 0, 1]);
  pane(w); theirs(w, { carrierAuth: Object.assign({}, ca, { week: [4, 0, 0, 0, 0, 0, 0] }) }); w.saveCarrierAuthPane();
  assert.match(s.confirms[0], /Someone else changed/); assert.strictEqual(s.saves.length, 1);
});
