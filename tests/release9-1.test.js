'use strict';
// Release 9.1: an edit is never saved onto another client, an invoice never goes to another client's
// caseworker, and nothing reports success that did not happen.
const { test, afterEach, after } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
const tick = (ms) => new Promise((r) => setTimeout(r, ms || 0));

const restore = [];
function stub(w, name, fn) { restore.push([w, name, w[name]]); w[name] = fn; }
afterEach(() => { while (restore.length) { const [w, n, f] = restore.pop(); w[n] = f; } });
after(() => loadApp().close());   // typing starts the 45-minute sign-out timer
const $ = (w, id) => w.document.getElementById(id);
const add = (w, html) => w.document.body.insertAdjacentHTML('beforeend', html);
const el = (w, id, tag) => { if (!$(w, id)) add(w, `<${tag || 'div'} id="${id}"></${tag || 'div'}>`); return $(w, id); };

const TABS = ['overview', 'info', 'auth', 'history', 'notes', 'docs', 'audit'];
// The client page with two people who share nothing but the screen.
function app() {
  const w = loadApp(); resetStorage(w);
  const s = { saves: [], alerts: [], ask: null, toasts: [], audit: [] };
  if (!$(w, 'page-detail')) add(w, '<div id="page-detail" class="page"></div>');
  if (!$(w, 'page-dashboard')) add(w, '<div id="page-dashboard" class="page"></div>');
  if (!$(w, 'page-invoice')) add(w, '<div id="page-invoice" class="page"></div>');
  ['detailAvatar', 'detailName', 'detailMeta', 'infoGrid'].forEach((i) => el(w, i));
  el(w, 'saveInfoBtn', 'button');
  TABS.forEach((t) => { el(w, 'dtab-' + t, 'button'); el(w, 'dpane-' + t); });
  ['renderOverviewPane', 'renderAuthPane', 'renderInvHistory', 'renderNotesPane', 'renderDocsPane', 'renderAuditPane',
    'renderSidebarClients', 'renderClientTable', 'updateStats', 'revalidate', 'renderDashboard', 'logActivity']
    .forEach((f) => stub(w, f, () => {}));
  stub(w, '_auditClientRef', () => {});
  stub(w, 'addAuditEntry', (n, t) => { s.audit.push(String(t)); });
  stub(w, 'showAlert', (m) => { s.alerts.push(String(m)); });
  stub(w, 'showToast', (m) => { s.toasts.push(String(m)); });
  stub(w, 'showConfirm', (m, ok, o) => { s.ask = { m: String(m), ok, cancel: (o && o.onCancel) || (() => {}) }; });
  s.result = () => Promise.resolve({});
  stub(w, 'saveProfileSP', (name, rec) => { s.saves.push({ name, id: rec._dbId, phone: rec.phone, ssn: rec.ssn }); return s.result(); });
  w.saveCaseworkersLS([{ id: 'cwA', name: 'Ann Able', email: 'ann@example.com', phone: '313-555-0100' },
    { id: 'cwB', name: 'Bob Baker', email: 'bob@example.com', phone: '313-555-0100' }]);
  w.saveProfilesLS({
    'Client A': { clientName: 'Client A', firstName: 'Client', lastName: 'A', phone: '3135550001', _dbId: 1, caseworkerId: 'cwA', worker: 'Ann Able', clientStatus: 'active', startDate: '2026-01-01', invoices: [] },
    'Client B': { clientName: 'Client B', firstName: 'Client', lastName: 'B', phone: '3135550002', _dbId: 2, caseworkerId: 'cwB', worker: 'Bob Baker', clientStatus: 'active', startDate: '2026-01-01', invoices: [] },
  });
  w.eval('unsavedChanges=false;_paneRef=null;activeProfileName=null;_activeKey=null;');
  s.key = (n) => w.getProfiles()[n]._key;
  // jsdom does not run the page's inline oninput, so typing does here what those attributes do.
  s.type = (id, v) => {
    const e = $(w, id); e.value = v; e.dispatchEvent(new w.Event('input', { bubbles: true }));
    if (/ssn/.test(id)) w.formatSSN(e);
    if (/^ei-/.test(id)) w.eval('unsavedChanges=true');
  };
  return { w, s };
}

// ── Finding 01 ─────────────────────────────────────────────────────────────────────────────────
test('opening B over an unsaved edit of A asks first; staying keeps A open and saves onto A', () => {
  const { w, s } = app();
  w.openClient(s.key('Client A'), 'info');
  s.type('ei-phone', '3135559999');
  w.openClient(s.key('Client B'));
  assert.match(s.ask.m, /Client A/, 'the question names whose edit it is');
  s.ask.cancel();
  assert.strictEqual($(w, 'detailName').textContent, 'Client A', 'the heading moved to B under A\'s fields');
  assert.strictEqual(w.activeProfileName, 'Client A');
  w.saveClientInfo();
  assert.strictEqual(s.saves.length, 1);
  assert.strictEqual(s.saves[0].id, 1);
  assert.match(w.getProfiles()['Client B'].phone, /0002/, "B took A's phone");
});

test('discarding goes to B, with B\'s own fields', () => {
  const { w, s } = app();
  w.openClient(s.key('Client A'), 'info');
  s.type('ei-phone', '3135559999');
  w.openClient(s.key('Client B'), 'info');
  s.ask.ok();
  assert.strictEqual(w.activeProfileName, 'Client B');
  assert.match($(w, 'ei-phone').value.replace(/\D/g, ''), /0002$/);
  assert.strictEqual(w.unsavedChanges, false);
});

test('Home and the client list ask before dropping an edit', () => {
  for (const go of ['navHome', 'navDashboard']) {
    const { w, s } = app();
    w.openClient(s.key('Client A'), 'info');
    s.type('ei-phone', '3135559999');
    w[go]();
    assert.ok(s.ask, go + ' dropped the edit silently');
    assert.strictEqual(w.unsavedChanges, true);
    s.ask.ok();
    assert.strictEqual(w.unsavedChanges, false);
  }
});

test('a client opened from Billing cannot be saved with another client\'s form', () => {
  const { w, s } = app();
  w.openClient(s.key('Client A'), 'info');
  s.type('ei-phone', '3135559999');
  w._setActiveClient(s.key('Client B'));       // what Billing does: no page change through navDetail
  w.saveClientInfo();
  assert.strictEqual(s.saves.length, 0);
  assert.match(s.alerts.join(' '), /different client/);
  w.navDetail(s.key('Client B'), 'info');
  assert.match(s.ask.m, /Client A/);
});

test('no question when nothing was edited, or when the client is the same or gone', () => {
  const { w, s } = app();
  w.openClient(s.key('Client A'), 'info');
  w.openClient(s.key('Client B'), 'info');
  assert.strictEqual(s.ask, null);
  s.type('ei-phone', '3135559999');
  w.openClient(s.key('Client B'), 'info');
  assert.strictEqual(s.ask, null);
  const p = w.getClients(), k = s.key('Client B'); delete p[k]; w.saveClients(p);
  w.eval('unsavedChanges=true');
  w.openClient(s.key('Client A'));
  assert.strictEqual(s.ask, null, 'a deleted client has nothing left to save');
});

// ── Finding 16 ─────────────────────────────────────────────────────────────────────────────────
test('changing a field back after a save is saved too', async () => {
  const { w, s } = app();
  w.openClient(s.key('Client A'), 'info');
  const first = $(w, 'ei-phone').value;
  s.type('ei-phone', '(313) 555-7777'); w.saveClientInfo(); await tick();
  s.type('ei-phone', first); w.saveClientInfo(); await tick();
  assert.strictEqual(s.saves.length, 2);
  const d = (v) => v.replace(/\D/g, '');
  assert.strictEqual(d(s.saves[1].phone), d(first), 'the unwanted number stayed');
});

test('the same for a field with no formatting of its own', async () => {
  const { w, s } = app();
  w.openClient(s.key('Client A'), 'info');
  s.type('ei-nickname', 'Wrong'); w.saveClientInfo(); await tick();
  s.type('ei-nickname', ''); w.saveClientInfo(); await tick();
  assert.strictEqual(w.getProfiles()['Client A'].nickname, '');
});

test('after a failed save the field still counts as changed', async () => {
  const { w, s } = app();
  w.openClient(s.key('Client A'), 'info');
  s.result = () => Promise.reject(new Error('HTTP 409'));
  s.type('ei-phone', '(313) 555-7777'); w.saveClientInfo(); await tick(5);
  assert.strictEqual(w._touched($(w, 'ei-phone')), true);
});

test('an SSN corrected and then changed back is saved', async () => {
  const { w, s } = app();
  w.openClient(s.key('Client A'), 'info');
  w._showFetched($(w, 'ei-ssn'), '111-22-3333');
  s.type('ei-ssn', '111-22-4444'); w.saveClientInfo(); await tick();
  s.type('ei-ssn', '111-22-3333');
  assert.strictEqual(w._typedSecret($(w, 'ei-ssn')), '111-22-3333');
});

// ── Finding 40 ─────────────────────────────────────────────────────────────────────────────────
test('a partial SSN blocks the save on every form that takes one', () => {
  const { w, s } = app();
  w.openClient(s.key('Client A'), 'info');
  s.type('ei-ssn', '12345678');                 // eight digits, dashed by the field as it is typed
  w.saveClientInfo();
  assert.strictEqual(s.saves.length, 0, 'a partial number would replace the real one');
  s.type('ei-ssn', '123456789'); w.saveClientInfo();
  assert.strictEqual(s.saves.length, 1);
  assert.strictEqual(s.saves[0].ssn, '123-45-6789');
  ['nc-ssn', 'cg-ssn', 'cgi-ssn'].forEach((id) => {
    const had = $(w, id); if (!had) add(w, `<input id="${id}">`);
    s.type(id, '12345'); assert.strictEqual(w.ffCheck(id), false, id);
    s.type(id, ''); assert.strictEqual(w.ffCheck(id), true, id + ' may be blank');
    s.type(id, '123456789'); assert.strictEqual(w.ffCheck(id), true, id);
    if (!had) $(w, id).remove();
  });
});

test('a card read with only part of the SSN offers no SSN', () => {
  const { w, s } = app();
  w._showCardReview({ ssn: '123-45-67' }, {}, s.key('Client A'));
  assert.strictEqual($(w, 'cardReviewModal'), null);
});

// ── Finding 02 ─────────────────────────────────────────────────────────────────────────────────
function sendApp() {
  const { w, s } = app();
  const p = w.getProfiles();
  p['Client B'].invoices = [{ billingPeriod: '11/2026', status: 'draft', dbId: 21, data: { clientName: 'Client B', worker: 'Bob Baker' } }];
  w.saveProfilesLS(p);
  ['clientName', 'billingPeriod', 'worker'].forEach((i) => el(w, i, 'input'));
  el(w, 'sendEmailInvBtn', 'button');
  stub(w, 'validateInvoiceForSend', () => []);
  stub(w, 'captureFullInvoice', () => ({ svcHH: '20' }));
  stub(w, 'captureInvoicePDF', async () => 'BASE64');
  stub(w, 'claimInvoiceSend', async (ids, to) => { s.claimedTo = to; return { ok: true, attemptId: 'x' }; });
  stub(w, 'recordInvoiceSend', async () => [{ id: 21, status: 'submitted', send_state: 'sent' }]);
  stub(w, 'logEmailSend', () => {});
  s.mail = [];
  stub(w, 'sendMailWithPDF', async (to, subj, body) => { s.mail.push({ to, body }); return { ok: true }; });
  w.spToken = 'token';
  w._setActiveClient(s.key('Client B'));
  $(w, 'clientName').value = 'Client B'; $(w, 'billingPeriod').value = '11/2026'; $(w, 'worker').value = 'Bob Baker';
  return { w, s };
}

test("B's invoice goes to B's caseworker even with A's address left on the page", async () => {
  const { w, s } = sendApp();
  add(w, '<input id="activeAgentEmail" value="ann@example.com">');
  await w.sendEmail();
  $(w, 'activeAgentEmail').remove();
  assert.deepStrictEqual(s.mail.map((m) => m.to), ['bob@example.com']);
  assert.strictEqual(s.claimedTo, 'bob@example.com');
});

test('the recipient is shown first, and Cancel sends nothing', async () => {
  const { w, s } = sendApp();
  stub(w, '_confirmInvoiceTo', w._realConfirmInvoiceTo);
  $(w, 'worker').value = 'Ann Able';           // the saved invoice still names an earlier caseworker
  const p = w.sendEmail(); await tick();
  assert.match(s.ask.m, /Client B/); assert.match(s.ask.m, /bob@example\.com/); assert.match(s.ask.m, /Ann Able/);
  s.ask.cancel(); await p;
  assert.strictEqual(s.mail.length, 0);
});

test('a caseworker email changed while the PDF was being made stops the send', async () => {
  const { w, s } = sendApp();
  stub(w, 'captureInvoicePDF', async () => {
    const c = w.getCaseworkers(); c[1].email = 'new@example.com'; w.saveCaseworkersLS(c); return 'BASE64';
  });
  await w.sendEmail();
  assert.strictEqual(s.mail.length, 0);
  assert.match(s.alerts.join(' '), /changed while the invoice/);
});

// ── Finding 14 ─────────────────────────────────────────────────────────────────────────────────
async function compose(result) {
  const { w, s } = app();
  w.spToken = 'token'; w._setActiveClient(s.key('Client A'));
  stub(w, 'sendMailWithPDF', async () => result);
  w._openDocEmailModal(null, 'cg@example.com', 'Form', 'Hello', {});
  $(w, 'dem-body').value = 'typed text';
  $(w, 'dem-send').click(); await tick(5);
  const box = $(w, 'dem-status');
  const out = { s, open: !!box, text: box && box.textContent, body: box && $(w, 'dem-body').value };
  if ($(w, 'dem-cancel')) $(w, 'dem-cancel').click();
  return out;
}
test('a refused form email stays open and is never logged as emailed', async () => {
  const r = await compose({ ok: false, status: 403, err: 'denied' });
  assert.ok(r.open, 'the composer closed on a failure');
  assert.match(r.text, /Not sent.*403/); assert.strictEqual(r.body, 'typed text');
  assert.ok(!r.s.toasts.some((t) => /Emailed/.test(t)));
  assert.ok(!r.s.audit.some((t) => /^Emailed/.test(t)));
});
test('an unconfirmed form email says to check Sent Items', async () => {
  const r = await compose({ ok: false, uncertain: true });
  assert.ok(r.open); assert.match(r.text, /Sent Items/);
  assert.ok(!r.s.audit.some((t) => /^Emailed/.test(t)));
});
test('a sent form email closes and is logged', async () => {
  const r = await compose({ ok: true });
  assert.ok(!r.open); assert.ok(r.s.audit.some((t) => /^Emailed/.test(t)));
});

// ── Finding 17 ─────────────────────────────────────────────────────────────────────────────────
test('a shared office phone never overrides the name on the form', () => {
  const { w } = app(); const cws = w.getCaseworkers();
  const f = (r) => w._dhsFindCaseworker(r, cws);
  assert.strictEqual(f({ aswName: 'Bob Baker', aswPhone: '3135550100' }).cw.id, 'cwB');
  assert.strictEqual(f({ aswName: 'Cara Cole', aswPhone: '3135550100' }), null, 'nobody on file is Cara Cole');
  assert.strictEqual(f({ aswPhone: '3135550100' }), null, 'two people share it');
  assert.strictEqual(w._dhsFindCaseworker({ aswName: 'Cara Cole', aswPhone: '3135550100' }, [cws[0]]), null, 'a new worker on a line one person has');
  assert.strictEqual(f({ aswName: 'Cara Cole', aswEmail: 'bob@example.com' }).by, 'email');
});
test('a phone-only match says so and is not pre-checked', () => {
  const { w, s } = app();
  w.saveCaseworkersLS([w.getCaseworkers()[0]]);
  const p = w.getProfiles(); p['Client A'].caseworkerId = ''; p['Client A'].worker = ''; w.saveProfilesLS(p);
  w.showDhsReview({ name: 'x.pdf' }, { aswPhone: '3135550100', tasks: [] }, s.key('Client A'));
  assert.match($(w, 'dhsReviewModal').textContent, /phone only/);
  assert.strictEqual($(w, 'dhs-link-cw').checked, false);
  $(w, 'dhsReviewModal').remove();
});
test("the form's contact details are not offered to a different current caseworker", () => {
  const { w, s } = app();
  w.showDhsReview({ name: 'x.pdf' }, { aswName: 'Bob Baker', aswEmail: 'bob@example.com', aswPhone: '3135550199', tasks: [] }, s.key('Client A'));
  const txt = $(w, 'dhsReviewModal').textContent;
  assert.ok(!/ann@example\.com/.test(txt), "Ann's record would have been given Bob's email");
  $(w, 'dhsReviewModal').remove();
});
