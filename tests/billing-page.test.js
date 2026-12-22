'use strict';
// The MDHHS Billing page: owner only, MDHHS clients only, and it reuses the checked send path.
const { test, afterEach } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const restore = [];
function stub(w, name, fn) { restore.push([w, name, w[name]]); w[name] = fn; }
afterEach(() => { while (restore.length) { const [w, n, f] = restore.pop(); w[n] = f; } });

function billingApp() {
  const w = loadApp(); resetStorage(w);
  if (!w.document.getElementById('page-billing')) {
    w.document.body.insertAdjacentHTML('beforeend', '<div class="page" id="page-billing"><div id="billingBody"></div></div>');
  }
  w.document.getElementById('page-billing').classList.add('active');
  const auth = { hours: 20, minutes: 0, tasks: [] };
  const inv = (st) => [{ billingPeriod: '11/2026', status: st, data: { svcHH: '20', svcMM: '00', grandHH: '20', grandMM: '00' } }];
  w.saveProfilesLS({
    Ann: { clientName: 'Ann', clientStatus: 'active', startDate: '2026-01-01', caseworkerId: 'cw1', authorization: auth, invoices: inv('draft') },
    Ben: { clientName: 'Ben', clientStatus: 'active', startDate: '2026-01-01', caseworkerId: 'cw1', authorization: auth, invoices: [] },
    Cara: { clientName: 'Cara', clientStatus: 'active', startDate: '2026-01-01', caseworkerId: 'cw1', invoices: [] },
    Dan: { clientName: 'Dan', clientStatus: 'active', startDate: '2026-01-01', caseworkerId: 'cw1', authorization: auth, invoices: inv('submitted') },
    Hal: { clientName: 'Hal', clientStatus: 'active', program: 'carrier', startDate: '2026-01-01', invoices: inv('draft') },
    Ivy: { clientName: 'Ivy', clientStatus: 'inactive', authorization: auth, invoices: [] },
  });
  w.saveCaseworkersLS([{ id: 'cw1', name: 'Casey', email: 'casey@example.com', org: 'MDHHS' }]);
  w._billPeriod = '11/2026'; w._billTab = 'generate';
  return w;
}
const text = (w) => w.document.getElementById('billingBody').textContent;

test('only active MDHHS clients are billed; carrier and In Progress clients never appear', () => {
  const w = billingApp();
  const names = w._billingRows('11/2026').map(r => r.name);
  assert.deepStrictEqual(Array.from(names), ['Ann', 'Ben', 'Cara', 'Dan']);
});

test('the Generate tab shows each client\'s prerequisite and offers Generate only where it can work', () => {
  const w = billingApp();
  w.renderBillingPage();
  const rows = Array.from(w.document.querySelectorAll('#billTabBody tbody tr')).map(tr => tr.textContent);
  assert.match(rows.find(r => r.startsWith('Ben')), /Ready.*Generate/);
  assert.match(rows.find(r => r.startsWith('Cara')), /No authorized hours.*Create manually/);
  assert.match(rows.find(r => r.startsWith('Ann')), /Open.*Draft/);
  assert.match(text(w), /Missing invoices\s*2/);
});

test('Review lists the period\'s drafts with hours and amount', () => {
  const w = billingApp(); w._billTab = 'review';
  stub(w, 'stateRate', () => '27.00');
  w.renderBillingPage();
  const body = w.document.getElementById('billTabBody').textContent;
  assert.match(body, /Ann.*Casey.*20:00.*\$540\.00/);
  assert.doesNotMatch(body, /Dan|Hal/);
});

test('Send groups only invoiced clients, through the checked send path', () => {
  const w = billingApp(); stub(w, 'validateInvoiceForSend', () => []); w._billTab = 'send';
  w.renderBillingPage();
  const body = w.document.getElementById('billSendGroups').innerHTML;
  assert.match(body, /Ann/); assert.match(body, /sendMonthlyEmail\(/); assert.match(body, /Review email \(1 invoice\)/);
  assert.doesNotMatch(body, /Ben|Cara/, 'clients without an invoice belong on the Generate tab');
});

test('Payments marks a submitted invoice paid through the guarded status change', () => {
  const w = billingApp(); w._billTab = 'payments';
  w.renderBillingPage();
  assert.match(w.document.getElementById('billTabBody').textContent, /Dan.*Nov 2026.*Submitted.*Mark Nov 2026 paid/);
  let call = null;
  stub(w, 'setInvoiceStatus', (n, p, st) => { call = [n, p, st]; });
  w.billingMarkPaid('Dan', '11/2026');
  assert.deepStrictEqual(call, ['Dan', '11/2026', 'paid']);
});

test('staff see no billing', () => {
  const w = billingApp();
  stub(w, 'isInvoiceAdmin', () => false);
  w.renderBillingPage();
  assert.match(text(w), /Only the account owner/);
  assert.doesNotMatch(text(w), /Ann/);
});

test('a send or generate refreshes the Billing page, not the old modal', () => {
  const w = billingApp();
  let rendered = 0;
  stub(w, 'renderBillingPage', () => { rendered++; });
  w.previewMonthlyInvoices();
  assert.strictEqual(rendered, 1);
});
