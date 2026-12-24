'use strict';
// Release 9.2: an invoice goes out only for the right person, month, hours and rate, and a money
// question always says whose invoice it is.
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
const PAGE = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8')
  .replace(/^[\s\S]*<body[^>]*>/, '').replace(/<script[\s\S]*?<\/script>/g, '');
const NOV = '11/2026';
const auth = (h, eff, extra) => Object.assign({ hours: h, minutes: 0, effectiveDate: eff, tasks: [] }, extra || {});
const inv = (period, extra, data) => Object.assign({ billingPeriod: period, status: 'draft', savedAt: '12/1/2026, 9:00:00 AM',
  data: Object.assign({ clientName: 'Pat Doe', medicaidId: '1111', billingPeriod: period, svcHH: '20', svcMM: '00', grandHH: '20', grandMM: '00', hourlyRate: '27.00' }, data || {}) }, extra || {});

// The real page markup, two people named Pat Doe, one caseworker.
function app(a, b) {
  const w = loadApp(); resetStorage(w);
  w.document.body.innerHTML = PAGE;
  const s = { alerts: [], ask: null, toasts: [], saves: [], log: [] };
  ['renderOverviewPane', 'updateStats', 'renderSidebarClients', 'renderClientTable', 'revalidate', '_auditClientRef', 'addAuditEntry',
    'renderUndoBanner', 'previewMonthlyInvoices', '_syncReassessTask'].forEach((f) => stub(w, f, () => {}));
  stub(w, 'logActivity', (t, m) => s.log.push(String(m)));
  stub(w, 'isInvoiceAdmin', () => true);
  stub(w, 'apiRequest', async () => ({ ok: true, status: 200, data: { row_version: 'aa' } }));
  stub(w, 'getSigs', () => [{ id: 's1', data: 'x' }]);
  stub(w, 'showAlert', (m) => s.alerts.push(String(m)));
  stub(w, 'showToast', (m) => s.toasts.push(String(m)));
  stub(w, 'showConfirm', (m, ok, o) => { s.ask = { m: String(m), ok, o: o || {} }; });
  stub(w, 'saveProfileSP', (n, r) => { s.saves.push(r._dbId); return Promise.resolve({}); });
  const base = { _name: 'Pat Doe', clientName: 'Pat Doe', clientStatus: 'active', startDate: '2025-01-01', caseworkerId: 'cw1', worker: 'Casey' };
  w._store.setItem('lhca_clients', JSON.stringify({
    c1: Object.assign({}, base, { _dbId: 1, medicaidId: '1111', authorization: auth(20, '05/01/2026'), invoices: [] }, a || {}),
    c2: Object.assign({}, base, { _dbId: 2, medicaidId: '2222', authorization: auth(20, '05/01/2026'), invoices: [] }, b || {}),
  }));
  w._clientCacheOk = null;
  w.saveCaseworkersLS([{ id: 'cw1', name: 'Casey', email: 'casey@example.com', agency: '50-MACOMB', org: 'MDHHS' }]);
  w.eval("activeProfileName=null;_activeKey=null;_histCards=null;_newInvFor=null;_billTab=null;_billPeriod='" + NOV + "';unsavedChanges=false;");
  s.open = (k) => w.eval("_setActiveClient('" + k + "')");
  s.rec = (k) => w.getClients()[k];
  s.issues = (k) => plain(w.validateInvoiceForSend('Pat Doe', s.rec(k), s.rec(k).invoices[0], w.getCaseworkers()[0]));
  s.recheck = (k) => w._billingRecheck(s.rec(k), 'Pat Doe', NOV, 'casey@example.com', w.getCaseworkers());
  return { w, s };
}
const ok = (s, k) => assert.deepStrictEqual(s.issues(k), []);

// ── 04: only the copy the server holds ─────────────────────────────────────────────────────────
test('04: a server-confirmed draft passes; a conflicted, unsaved or versionless one is held back', () => {
  const { w, s } = app({ invoices: [inv(NOV)] }); serverSaved(w);
  assert.strictEqual(s.recheck('c1'), '');
  const set = (f) => { const p = w.getClients(); f(p.c1.invoices[0]); w.saveClients(p); };
  set((i) => { i._conflict = true; delete i._synced; delete i.rowVersion; });
  assert.match(s.recheck('c1'), /someone else changed its invoice/);
  assert.match(s.issues('c1').join(), /Someone else changed this invoice/);
  for (const f of ['_synced', 'rowVersion', 'dbId']) {
    set((i) => { delete i._conflict; }); serverSaved(w);
    set((i) => { delete i[f]; });
    assert.match(s.recheck('c1'), /not saved/, f);
  }
  serverSaved(w); set((i) => { i.data.svcHH = '19'; });
  assert.match(s.recheck('c1'), /not saved/);
});

// ── 19: whose Medicaid ID prints ───────────────────────────────────────────────────────────────
test('19: a draft with another Medicaid ID than the client’s is held, spacing is not', () => {
  const { w, s } = app({ invoices: [inv(NOV)] });
  ok(s, 'c1');
  const p = w.getClients(); p.c1.medicaidId = '9999'; w.saveClients(p);
  assert.match(s.issues('c1')[0], /prints Medicaid ID 1111, but the client’s file says 9999/);
  p.c1.medicaidId = ' 11-11 '; w.saveClients(p); ok(s, 'c1');
  p.c1.invoices[0].data.medicaidId = ''; w.saveClients(p); ok(s, 'c1');
  p.c1.invoices[0].status = 'submitted'; p.c1.medicaidId = '9999'; w.saveClients(p); ok(s, 'c1');
});
test('19: an invoice filed under a different month than it prints is held', () => {
  const { s } = app({ invoices: [inv(NOV, {}, { billingPeriod: '10/2026' })] });
  assert.match(s.issues('c1').join(), /form says 10\/2026 but it is filed under 11\/2026/);
});
test('19: copying last month uses the ID on file now, not the one printed then', () => {
  const { w, s } = app({ medicaidId: '7777', invoices: [inv('10/2026')] });
  s.open('c1'); w.confirmNewInvoice('copy');
  assert.strictEqual($(w, 'medicaidId').value, '7777');
  $(w, 'medicaidId').value = '1111'; w.copyMonth();
  assert.strictEqual($(w, 'medicaidId').value, '7777');
});

// ── 20: the approval in force that month ───────────────────────────────────────────────────────
test('20: a month before the only approval is not generated and not sent', () => {
  const { w, s } = app({ authorization: auth(40, '01/01/2027'), invoices: [] }, { invoices: [inv(NOV, {}, { medicaidId: '2222' })], authorization: auth(40, '01/01/2027') });
  assert.deepStrictEqual(plain(w.findClientsEligibleForAutoGen(NOV)), []);
  const row = w._billingRows(NOV)[0];
  assert.strictEqual(row.blocker, 'Approval starts 01/2027'); assert.strictEqual(row.canGen, false);
  assert.match(s.issues('c2').join(), /No approval on file covers 11\/2026/);
  assert.strictEqual(w.findClientsEligibleForAutoGen('01/2027').length, 2);
});
test('20: importing a renewal keeps the old approval, and each month bills its own', async () => {
  const { w, s } = app();
  stub(w, 'fetch', () => Promise.resolve({ ok: true, json: () => Promise.resolve({}) }));
  w._applyDhsImport({ name: 'x.pdf' }, { hours: 40, minutes: 0, effectiveDate: '01/01/2027', tasks: [] }, { target: 'c1' });
  const a = s.rec('c1').authorization;
  assert.strictEqual(a.hours, 40);
  assert.deepStrictEqual(plain(a.prior).map((x) => [x.hours, x.effectiveDate]), [[20, '05/01/2026']]);
  const e = w.findClientsEligibleForAutoGen(NOV).filter((x) => x.key === 'c1');
  w._doAutoGenerateInvoices(e, NOV);
  assert.strictEqual(s.rec('c1').invoices[0].data.svcHH, '20');
  ok(s, 'c1');
  const p = w.getClients(); p.c1.invoices[0].data.svcHH = '21'; w.saveClients(p);
  assert.match(s.issues('c1').join(), /exceeds the authorized 20:00/, 'checked against November’s hours, not January’s');
  w._doAutoGenerateInvoices(w.findClientsEligibleForAutoGen('01/2027').filter((x) => x.key === 'c1'), '01/2027');
  assert.strictEqual(s.rec('c1').invoices[0].data.svcHH, '40');
});
test('20: re-importing the same month replaces the approval instead of keeping both', () => {
  const { w } = app();
  assert.deepStrictEqual(plain(w._priorApprovals(auth(20, '05/01/2026'), auth(30, '05/18/2026'))), []);
  const kept = plain(w._priorApprovals(auth(30, '05/01/2026', { prior: [auth(10, '01/01/2026')] }), auth(40, '01/01/2027')));
  assert.deepStrictEqual(kept.map((x) => x.hours), [30, 10]);
  assert.ok(!kept[0].prior, 'no nesting');
});
test('20: with several earlier approvals, the latest one in force is used', () => {
  const { w } = app();
  const p = { authorization: auth(40, '01/01/2027', { prior: [auth(10, '01/01/2026'), auth(30, '09/01/2026'), auth(20, '05/01/2026')] }) };
  assert.deepStrictEqual(['02/2026', '08/2026', NOV, '01/2027', '12/2025'].map((m) => (w.authForPeriod(p, m) || {}).hours), [10, 20, 30, 40, undefined]);
});
test('20: moving the date by hand asks whether it is a renewal or a correction', () => {
  for (const [pick, prior] of [['ok', 1], ['onExtra', 0]]) {
    const { w, s } = app();
    s.open('c1'); w.renderAuthPane(true);
    $(w, 'ei-auth-permonth').value = '40:00'; $(w, 'ei-auth-eff').value = '1/1/2027';
    w.saveAuthPane();
    assert.match(s.ask.m, /Is this a new approval/);
    assert.strictEqual(s.rec('c1').authorization.hours, 20, 'nothing is saved before the answer');
    (s.ask[pick] || s.ask.o[pick])();
    const a = s.rec('c1').authorization;
    assert.strictEqual(a.effectiveDate, '01/01/2027'); assert.strictEqual((a.prior || []).length, prior, pick);
  }
});
test('20: an approval with no readable date still bills as before', () => {
  const { w } = app({ authorization: auth(20, '') });
  assert.strictEqual(w.findClientsEligibleForAutoGen(NOV).length, 2);
});

// ── 15: one spelling of a month ────────────────────────────────────────────────────────────────
test('15: months normalise, and nonsense is not a month', () => {
  const { w } = app();
  assert.deepStrictEqual(['5/2026', '05/2026', '13/2026', '0/2026', '5/26', '', null].map((v) => w._periodNorm(v)), ['05/2026', '05/2026', '', '', '', '', '']);
});
test('15: an invoice filed as 5/2026 counts as May, so no second one is made', () => {
  const { w, s } = app({ invoices: [inv('5/2026')] });
  assert.ok(!w.findClientsEligibleForAutoGen('05/2026').some((e) => e.key === 'c1'));
  s.open('c1'); w.createFirstInvoiceFromAuth();
  assert.match(s.alerts.join(), /already exists/); assert.strictEqual(s.rec('c1').invoices.length, 1);
});
test('15: a hand-typed 5/01/2026 is stored in full and creates 05/2026; a wrong date is refused', () => {
  const { w, s } = app();
  s.open('c1'); w.renderAuthPane(true);
  $(w, 'ei-auth-eff').value = '13/40/2026'; w.saveAuthPane();
  assert.match(s.alerts.join(), /is not a date/); assert.strictEqual(s.saves.length, 0);
  $(w, 'ei-auth-eff').value = '5/01/2026'; w.saveAuthPane();
  assert.strictEqual(s.rec('c1').authorization.effectiveDate, '05/01/2026');
  w.createFirstInvoiceFromAuth();
  assert.strictEqual(s.rec('c1').invoices[0].billingPeriod, '05/2026');
});
test('15: saving the form writes MM/YYYY and refuses a month that does not exist', () => {
  const { w, s } = app();
  s.open('c1'); w.confirmNewInvoice('blank');
  $(w, 'billingPeriod').value = '13/2026'; w.saveInvoiceToClient();
  assert.match(s.alerts.join(), /not a billing month/); assert.strictEqual(s.rec('c1').invoices.length, 0);
  $(w, 'billingPeriod').value = '9/2026'; w.saveInvoiceToClient();
  const i = s.rec('c1').invoices[0];
  assert.deepStrictEqual([i.billingPeriod, i.data.billingPeriod], ['09/2026', '09/2026']);
});
test('15: with both spellings on file, each row still acts on itself', () => {
  const { w } = app();
  const list = [inv('05/2026', { dbId: 1 }), inv('5/2026', { dbId: 2 })];
  assert.strictEqual(w._findInv(list, '5/2026').dbId, 2); assert.strictEqual(w._findInv(list, '05/2026').dbId, 1);
});

// ── 38: the month that was asked for ───────────────────────────────────────────────────────────
test('38: Create manually makes the month chosen on the Billing page, blank or copied', () => {
  for (const mode of ['blank', 'copy']) {
    const { w, s } = app({ invoices: [inv('10/2026')] });
    w.billingOpenInvoice('c1', '08/2026');
    assert.match($(w, 'newInvFor').textContent, /Pat Doe, Aug 2026/);
    w.confirmNewInvoice(mode);
    assert.deepStrictEqual([$(w, 'billingPeriod').value, $(w, 'billingPeriod2').value], ['08/2026', '08/2026'], mode);
    // The ordinary New Invoice button goes back to its usual month.
    w.navInvoice(); assert.strictEqual($(w, 'newInvFor').textContent, '');
    w.confirmNewInvoice('copy'); assert.strictEqual($(w, 'billingPeriod').value, '11/2026');
    assert.ok(s);
  }
});
test('38: a month asked for and then cancelled does not stick to the next New Invoice', () => {
  const { w } = app({ invoices: [inv('10/2026')] });
  w.billingOpenInvoice('c1', '08/2026');
  w.navInvoice(); w.confirmNewInvoice('copy');
  assert.strictEqual($(w, 'billingPeriod').value, '11/2026');
});
test('38: if that month appeared meanwhile it is opened, not made again', () => {
  const { w, s } = app();
  w.billingOpenInvoice('c1', '08/2026');
  const p = w.getClients(); p.c1.invoices = [inv('08/2026', {}, { svcHH: '17' })]; w.saveClients(p);
  w.confirmNewInvoice('blank');
  assert.strictEqual($(w, 'svcHH').value, '17'); assert.match(s.toasts.join(), /already exists/);
});
test('38: copying onto a month that already has an invoice shows the warning', () => {
  const { w, s } = app({ invoices: [inv('09/2026'), inv('10/2026')] });
  s.open('c1'); w.confirmNewInvoice('copy');
  assert.strictEqual($(w, 'dupWarning').style.display, 'block');
});

// ── 27: a card acts on the invoice it shows ────────────────────────────────────────────────────
test('27: after the list re-sorts, a card still acts on its own month', () => {
  const { w, s } = app({ invoices: [inv('10/2026', { dbId: 5 })] });
  s.open('c1'); w.renderInvHistory();
  const p = w.getClients(); p.c1.invoices.unshift(inv(NOV, { dbId: 6 })); w.saveClients(p);
  const sel = $(w, 'invHistoryContent').querySelector('select'); sel.value = 'submitted';
  w.changeInvStatus(sel); assert.match(s.ask.m, /10\/2026/);
  w.deleteInv(0); assert.match(s.ask.m, /10\/2026/);
  let shown = null; stub(w, 'navInvoice', (d) => { shown = d.billingPeriod; });
  w.loadInvFromHistory(0); assert.strictEqual(shown, '10/2026');
});
test('27: a card whose invoice changed or went away does nothing and redraws', () => {
  for (const f of [(l) => { l[0].status = 'paid'; }, (l) => { l.splice(0, 1); }]) {
    const { w, s } = app({ invoices: [inv('10/2026', { dbId: 5 }), inv('09/2026', { dbId: 4 })] });
    s.open('c1'); w.renderInvHistory();
    const p = w.getClients(); f(p.c1.invoices); w.saveClients(p);
    w.deleteInv(0);
    assert.strictEqual(s.ask, null); assert.match(s.toasts.join(), /just changed/);
    w.promptInvNote ? w.loadInvFromHistory(0) : 0;
    assert.strictEqual(s.toasts.length, 1, 'the redrawn card works');
  }
});
test('27: a status can be changed twice from the same card', () => {
  const { w, s } = app({ invoices: [inv('10/2026', { dbId: 5 })] });
  s.open('c1'); w.renderInvHistory();
  const sel = $(w, 'invHistoryContent').querySelector('select');
  sel.value = 'submitted'; w.changeInvStatus(sel); s.ask.ok();
  s.ask = null; sel.value = 'paid'; w.changeInvStatus(sel);
  assert.ok(s.ask, 'not mistaken for a stale card'); assert.strictEqual(s.toasts.length, 0);
});

// ── 41: which Pat Doe ──────────────────────────────────────────────────────────────────────────
test('41: payment rows and the Paid question carry ID, month and amount', async () => {
  const { w, s } = app({ invoices: [inv(NOV, { status: 'submitted', dbId: 5 })] }, { medicaidId: '', invoices: [inv(NOV, { status: 'submitted' })] });
  w.eval("_billTab='payments'"); w.renderBillingPage();
  const txt = $(w, 'billTabBody').textContent;
  assert.match(txt, /Medicaid ID 1111/); assert.match(txt, /client no\. 2/);
  w.billingMarkPaid('c1', NOV);
  for (const x of [/Pat Doe/, /Medicaid ID 1111/, /11\/2026/, /\$540\.00/]) assert.match(s.ask.m, x);
  s.ask.ok(); await new Promise((r) => setTimeout(r, 5)); assert.deepStrictEqual([s.rec('c1').invoices[0].status, s.rec('c2').invoices[0].status], ['paid', 'submitted']);
});
test('41: settling an unconfirmed send names the person', () => {
  const { w, s } = app({}, { invoices: [inv(NOV, { dbId: 9, sendState: 'uncertain', sendRecipient: 'casey@example.com' })] });
  assert.match(w._billSendChecksHtml(), /Medicaid ID 2222/);
  for (const r of ['sent', 'not_sent']) { w.billingResolveSend('c2', NOV, r); assert.match(s.ask.m, /Medicaid ID 2222[\s\S]*casey@example.com/); }
});

// ── 36: the rate ───────────────────────────────────────────────────────────────────────────────
test('36: a rate other than Settings is held until accepted for that month', () => {
  const { w, s } = app({ invoices: [inv(NOV, {}, { hourlyRate: '72.00' })] });
  assert.match(s.issues('c1').join(), /bills \$72\.00\/hr, but the rate in Settings is \$27\.00/);
  w.eval("_billTab='review'"); w.renderBillingPage();
  assert.match($(w, 'billTabBody').textContent, /1 draft bills \$72\.00\/hr/);
  w.billingAcceptRate(NOV, '72.00');
  assert.match(s.issues('c1').join(), /72/, 'not before the answer');
  s.ask.ok(); ok(s, 'c1');
  assert.match(w._rateIssue('72', '12/2026'), /72/, 'another month still asks');
  assert.match(w._rateIssue('71', NOV), /71/, 'another rate still asks');
});
test('36: an unusable rate is refused, the usual spellings pass', () => {
  const { w } = app();
  ['abc', '0', '-5', '27.0.0'].forEach((v) => assert.match(w._rateIssue(v, NOV), /not a valid amount/, v));
  ['27', '$27.00', '27.0', '', null].forEach((v) => assert.strictEqual(w._rateIssue(v, NOV), '', String(v)));
});
