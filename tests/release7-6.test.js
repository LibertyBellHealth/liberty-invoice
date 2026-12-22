'use strict';
// Release 7.6: invoice and billing actions hold the client's key while a dialog or a save is waiting, so
// a rename meanwhile (here or after a reload) lands the change on the same client, and someone who has
// taken the old name is never touched.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

let real = null;
function app() {
  const w = loadApp();
  const names = ['saveProfileSP', 'logActivity', 'updateStats', 'renderOverviewPane', 'addAuditEntry', 'aiTrack',
    'showAlert', 'showConfirm', 'showToast', 'navInvoice', 'captureFullInvoice', 'fetch', 'isInvoiceAdmin', 'renderInvHistory', 'openAllInvoicesModal'];
  real = real || Object.fromEntries(names.map((n) => [n, w[n]]));
  names.forEach((n) => { w[n] = real[n]; });
  resetStorage(w);
  ['billingPeriod', 'saveInvoiceBtn', 'dupWarning'].forEach((id) => {
    if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend',
      id === 'billingPeriod' ? '<input id="billingPeriod">' : '<div id="' + id + '"></div>');
  });
  w.audits = []; w.toasts = []; w.alerts = [];
  w.addAuditEntry = (n, a) => w.audits.push(n + ' | ' + a);
  w.saveProfileSP = () => Promise.resolve();
  w.logActivity = () => {}; w.updateStats = () => {}; w.renderOverviewPane = () => {}; w.aiTrack = () => {};
  w.renderInvHistory = () => {};
  w.showAlert = (m) => w.alerts.push(m); w.showToast = (m) => w.toasts.push(m);
  w.isInvoiceAdmin = () => true; w.apiRequest = () => Promise.resolve({ ok: true, status: 200, data: { row_version: 'aa' } });
  w.captureFullInvoice = () => ({ marker: 'FORM' });
  w.saveProfilesLS({
    Ann: { clientName: 'Ann', _dbId: 7, invoices: [{ billingPeriod: '08/2026', status: 'submitted', dbId: 70, savedAt: 's1', data: { marker: 'A' } }] },
    Bo:  { clientName: 'Bo',  _dbId: 9, invoices: [{ billingPeriod: '08/2026', status: 'submitted', dbId: 90, savedAt: 's2', data: { marker: 'B' } }] },
  });
  w.eval("activeProfileName=null; _activeKey=null");
  return w;
}
// Ann becomes "Ann Lee"; Bo takes the name "Ann".
function swapNames(w) {
  const p = w.getProfiles();
  p['Ann Lee'] = p.Ann; p['Ann Lee'].clientName = 'Ann Lee'; delete p.Ann; w.saveProfilesLS(p);
  const q = w.getProfiles(); q.Ann = q.Bo; q.Ann.clientName = 'Ann'; delete q.Bo; w.saveProfilesLS(q);
}
const inv = (w, name) => w.getProfiles()[name].invoices[0];

test('_clientRef / _nameNow follow a client through a rename, and know when it is gone', () => {
  const w = app();
  const ref = w._clientRef('Ann');
  assert.strictEqual(ref, 'c7');
  swapNames(w);
  assert.strictEqual(w._nameNow(ref), 'Ann Lee');
  assert.strictEqual(w._nameNow('c999'), null);
  assert.strictEqual(w._nameNow('Ann'), 'Ann', 'a plain name still works for older callers');
});

test('marking Paid: a rename while the dialog is open still marks the same client', async () => {
  const w = app();
  let ok; w.showConfirm = (m, f) => { ok = f; };
  w.setInvoiceStatus('Ann', '08/2026', 'paid');
  swapNames(w);
  ok(); await new Promise((r) => setTimeout(r, 5));
  assert.strictEqual(inv(w, 'Ann Lee').status, 'paid');
  assert.strictEqual(inv(w, 'Ann').status, 'submitted', 'whoever has the old name now is untouched');
});

test('marking Paid for a client deleted while the dialog was open does nothing', async () => {
  const w = app();
  let ok; w.showConfirm = (m, f) => { ok = f; };
  w.setInvoiceStatus('Ann', '08/2026', 'paid');
  const p = w.getProfiles(); delete p.Ann; w.saveProfilesLS(p);
  ok(); await new Promise((r) => setTimeout(r, 5));
  assert.strictEqual(inv(w, 'Bo').status, 'submitted');
});

test('the status list carries the key, so a stale list still reaches the right client', async () => {
  const w = app();
  let ok; w.showConfirm = (m, f) => { ok = f; };
  const sel = w.document.createElement('select');
  sel.innerHTML = '<option value="paid">paid</option>'; sel.value = 'paid';
  sel.setAttribute('data-client', w._clientRef('Ann')); sel.setAttribute('data-period', '08/2026');
  swapNames(w);   // the list was drawn before the rename
  w.openAllInvoicesModal = () => {};
  w.changeInvStatusFromList(sel); ok(); await new Promise((r) => setTimeout(r, 5));
  assert.strictEqual(inv(w, 'Ann Lee').status, 'paid');
  assert.strictEqual(inv(w, 'Ann').status, 'submitted');
});

test('overwriting an invoice: a rename while the dialog is open saves onto the same client', () => {
  const w = app();
  w.getProfiles(); const p = w.getProfiles(); p.Ann.invoices[0].status = 'draft'; p.Bo.invoices[0].status = 'draft'; w.saveProfilesLS(p);
  w.document.getElementById('billingPeriod').value = '08/2026';
  w.eval("activeProfileName='Ann'; _activeKey='c7'");
  let ok; w.showConfirm = (m, f) => { ok = f; };
  w.saveInvoiceToClient();
  swapNames(w);
  ok();
  assert.strictEqual(inv(w, 'Ann Lee').data.marker, 'FORM');
  assert.strictEqual(inv(w, 'Ann').data.marker, 'B', "Bo's invoice was not overwritten");
  assert.strictEqual(w._auditLines('i:c7|08/2026').join(), 'Invoice 08/2026 overwritten');
  assert.strictEqual(w._auditLines('i:c9|08/2026').length, 0);
});

test('overwriting an invoice for a client deleted meanwhile says so and writes nothing', () => {
  const w = app();
  const p = w.getProfiles(); p.Ann.invoices[0].status = 'draft'; w.saveProfilesLS(p);
  w.document.getElementById('billingPeriod').value = '08/2026';
  w.eval("activeProfileName='Ann'; _activeKey='c7'");
  let ok; w.showConfirm = (m, f) => { ok = f; };
  w.saveInvoiceToClient();
  const q = w.getProfiles(); delete q.Ann; w.saveProfilesLS(q);
  ok();
  assert.match(w.alerts.join(), /no longer in the list/);
  assert.strictEqual(inv(w, 'Bo').data.marker, 'B');
});

test('a new invoice id from the server lands on the same client after a rename mid-save', async () => {
  const w = app();
  const p = w.getProfiles();
  p.Ann.invoices = [{ billingPeriod: '09/2026', status: 'draft', savedAt: 'n1', data: {} }];
  p.Bo.invoices = [{ billingPeriod: '09/2026', status: 'draft', savedAt: 'n2', data: {} }];
  w.saveProfilesLS(p);
  const posts = [];
  w.fetch = (url, opt) => {
    posts.push(JSON.parse(opt.body));
    swapNames(w);   // the rename arrives while the request is out
    return Promise.resolve({ ok: true, status: 200, json: () => Promise.resolve({ id: 501, row_version: 'V1' }) });
  };
  await w.syncNewInvoices('Ann', w.getProfiles().Ann);
  assert.strictEqual(posts[0].homecare_client_id, 7);
  assert.strictEqual(inv(w, 'Ann Lee').dbId, 501);
  assert.strictEqual(inv(w, 'Ann').dbId, undefined, "Bo's unsaved invoice must not get Ann's id");
});

test('an invoice save uses the record\'s own id, not the name lookup', async () => {
  const w = app();
  w._store.setItem('lhca_id_map', JSON.stringify({ Ann: 9 }));   // stale: the name now maps elsewhere
  const p = w.getProfiles(); p.Ann.invoices = [{ billingPeriod: '09/2026', status: 'draft', savedAt: 'n1', data: {} }]; w.saveProfilesLS(p);
  const posts = [];
  w.fetch = (url, opt) => { posts.push(JSON.parse(opt.body)); return Promise.resolve({ ok: true, status: 200, json: () => Promise.resolve({ id: 1 }) }); };
  await w.syncNewInvoices('Ann', w.getProfiles().Ann);
  assert.strictEqual(posts[0].homecare_client_id, 7);
});

test('settling a conflict after a rename settles it on the same client', () => {
  const w = app();
  const p = w.getProfiles(); p.Ann.invoices[0]._conflict = true; p.Ann.invoices[0]._conflictVersion = 'SV'; w.saveProfilesLS(p);
  const ref = w._clientRef('Ann');
  swapNames(w);
  assert.strictEqual(w.resolveInvoiceConflict(ref, '08/2026', 'mine'), true);
  assert.strictEqual(inv(w, 'Ann Lee')._conflict, undefined);
  assert.strictEqual(inv(w, 'Ann Lee').rowVersion, 'SV');
});

test('deleting an invoice: the local copy is removed from the same client after a rename', async () => {
  const w = app();
  w.eval("activeProfileName='Ann'; _activeKey='c7'");
  let resolveDel;
  w.fetch = () => new Promise((r) => { resolveDel = r; });
  w.doDeleteInv(0);
  swapNames(w);
  resolveDel({ ok: true, status: 200 });
  await new Promise((r) => setTimeout(r, 20));
  assert.strictEqual(w.getProfiles()['Ann Lee'].invoices.length, 0);
  assert.strictEqual(w.getProfiles().Ann.invoices.length, 1, "Bo's invoice is still there");
});

test('opening an invoice from the list goes by key and period', () => {
  const w = app();
  const opened = []; w.navInvoice = (d) => opened.push(d);
  if (!w.document.getElementById('allInvoicesModal')) w.document.body.insertAdjacentHTML('beforeend', '<div id="allInvoicesModal"></div>');
  const ref = w._clientRef('Ann');
  swapNames(w);
  w.openInvFromModal(ref, '08/2026');
  assert.strictEqual(opened[0].marker, 'A');
  assert.strictEqual(w.eval('activeProfileName'), 'Ann Lee');
  assert.strictEqual(w.eval('_activeKey'), 'c7');
  w.openInvFromModal(ref, '01/1999');
  assert.strictEqual(opened.length, 1);
  assert.match(w.toasts.join(), /no longer there/);
});

test('the billing page opens a client that is gone with a message, not a blank invoice', () => {
  const w = app();
  const opened = []; w.navInvoice = (d) => opened.push(d);
  w.billingOpenInvoice('c999', '08/2026');
  assert.deepStrictEqual(opened, []);
  w.billingOpenInvoice('c9', '08/2026');
  assert.strictEqual(opened[0].marker, 'B');
  assert.strictEqual(w.eval('_activeKey'), 'c9');
});
