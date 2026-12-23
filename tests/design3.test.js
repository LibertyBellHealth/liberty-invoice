'use strict';
// Design round 3: clients and billing read as cards on a phone, billing lists what needs a fix first, and a
// new client starts with only what a short call gives you.
const fs = require('node:fs'); const path = require('node:path');
const { test, after } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
after(() => loadApp().close());
const html = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
const $ = (w, id) => w.document.getElementById(id);
const press = (w, id) => w.eval($(w, id).getAttribute('onclick'));   // jsdom here doesn't run inline handlers
function mount(w, from, to, id) {
  if ($(w, id)) $(w, id).remove();
  const host = w.document.createElement('div'); host.innerHTML = html.slice(html.indexOf(from), html.indexOf(to));
  w.document.body.appendChild(host.firstElementChild);
}
function clients(profiles) {
  const w = loadApp(); resetStorage(w); mount(w, '<div class="page active" id="page-home">', '<!-- CLIENT DETAIL -->', 'page-home');
  w.eval("_clientSort={key:'name',dir:'asc'};_clientPage=1;bulkSelected={};_clientPreset=null;");
  w.saveProfilesLS(profiles); w._profilesCache = null; w.renderClientTable();
  return { w, rows: () => [...$(w, 'clientTableBody').querySelectorAll('tr')], names: () => [...$(w, 'clientTableBody').querySelectorAll('.ct-name')].map((e) => e.textContent) };
}
const c = (x) => Object.assign({ clientStatus: 'active' }, x);

test('Clients: a call link only for a whole phone number, and empty assignments say Unassigned', () => {
  const { rows } = clients({ Ann: c({ phone: '(555) 555-0101', worker: 'Casey' }), Bea: c({ phone: '555-01' }), Cal: c({}) });
  const [a, b, d] = rows();
  assert.strictEqual(a.querySelector('.ct-tel').getAttribute('href'), 'tel:+15555550101');
  assert.ok(!a.querySelector('.ct-c-phone').dataset.l);
  for (const r of [b, d]) { assert.ok(!r.querySelector('.ct-tel')); assert.strictEqual(r.querySelector('.ct-c-phone').dataset.l, 'Phone'); }
  assert.deepStrictEqual([...a.querySelectorAll('.ct-c-line')].map((e) => e.dataset.l + '=' + e.textContent), ['Caregiver=Unassigned', 'Caseworker=Casey', 'Last invoice=—']);
  assert.match(b.querySelectorAll('.ct-c-line')[1].textContent, /Unassigned/);
});

test('Clients: the phone sort menu puts the newest invoice first and shows the current sort', () => {
  const inv = (d) => ({ invoices: [{ billingPeriod: '10/2026', savedAt: d, status: 'draft' }] });
  const { w, names } = clients({ Ann: c(inv('10/1/2026, 9:00:00 AM')), Bea: c(inv('12/1/2026, 9:00:00 AM')) });
  const size = w.eval('_clientPageSize'); w.eval('_clientPageSize=1;_clientPage=2'); w.clientSortPick('lastInvoice');
  assert.deepStrictEqual(names(), ['Bea'], 'back to the first page');
  w.eval(`_clientPageSize=${size}`); w.renderClientTable(); assert.deepStrictEqual(names(), ['Bea', 'Ann']);
  w.clientSortPick('name'); assert.deepStrictEqual(names(), ['Ann', 'Bea']);
  w.sortClientBy('status'); assert.strictEqual($(w, 'clientSortSel').value, 'status');
});

test('Clients: leaving Select on a phone drops the selection, so nothing hidden stays picked', () => {
  const { w } = clients({ Ann: c({}), Bea: c({}) });
  const wrap = w.document.querySelector('.client-table-wrap'), btn = $(w, 'ctSelectBtn');
  w.toggleClientSelect(); assert.ok(wrap.classList.contains('ct-selecting')); assert.strictEqual(btn.textContent, 'Done');
  w.toggleBulkClient('Ann', { checked: true });
  assert.strictEqual(Object.keys(w.eval('bulkSelected')).length, 1);
  w.toggleClientSelect();
  assert.strictEqual(Object.keys(w.eval('bulkSelected')).length, 0); assert.strictEqual(btn.textContent, 'Select');
  assert.ok(!wrap.classList.contains('ct-selecting')); assert.ok(!$(w, 'ctBulkBar').classList.contains('visible'));
  w.toggleClientSelect(); w.clearBulkSelect(); assert.ok(!wrap.classList.contains('ct-selecting'));   // Cancel leaves too
});

test('Billing, Generate: what needs a fix, then ready, then made; A to Z inside each', () => {
  const w = loadApp(); resetStorage(w);
  const auth = { hours: 20, minutes: 0, effectiveDate: '01/01/2026', tasks: [] };
  const inv = (status) => [{ dbId: 1, billingPeriod: '11/2026', status, savedAt: 'x', data: { svcHH: '20', svcMM: '00' } }];
  const p = (x) => Object.assign({ clientStatus: 'active', medicaidId: '1', startDate: '2025-01-01', caseworkerId: 'cw1', worker: 'Casey', authorization: auth, invoices: [] }, x);
  w.saveCaseworkersLS([{ id: 'cw1', name: 'Casey', email: 'casey@example.com', agency: 'MDHHS - Test', org: 'MDHHS' }]);
  w.saveProfilesLS({ Ann: p({ invoices: inv('draft') }), Bea: p(), Cal: p({ authorization: undefined }), Dot: p({ invoices: inv('draft'), caseworkerId: '', worker: '' }), Eli: p(), Fay: p({ invoices: inv('paid'), caseworkerId: '', worker: '' }) });
  if (!$(w, 'billingBody')) w.document.body.insertAdjacentHTML('beforeend', '<div id="billingBody"></div>');
  const was = w.isInvoiceAdmin; w.isInvoiceAdmin = () => true;
  w.eval("_billPeriod='11/2026';_billTab='generate'"); w.renderBillingPage(); w.isInvoiceAdmin = was;
  assert.deepStrictEqual([...w.document.querySelectorAll('#billTabBody tbody tr')].map((r) => r.querySelector('a').textContent), ['Cal', 'Dot', 'Bea', 'Eli', 'Ann', 'Fay']);
});

test('New client: the first step is enough, and Skip to review still checks it', () => {
  const w = loadApp(); resetStorage(w); mount(w, '<div class="page" id="page-new-client">', '<!-- CAREGIVERS PAGE -->', 'page-new-client');
  w.eval('window.__alerts=[];showAlert=function(m){window.__alerts.push(m)};_icStep=1;ncProgramToggle();icRender();');
  const step = () => w.document.querySelector('.ic-step.active');
  assert.deepStrictEqual([...step().querySelectorAll('input,select')].map((e) => e.id), ['nc-first', 'nc-last', 'nc-program', 'nc-carrier', 'nc-member', 'nc-dob', 'nc-phone']);
  press(w, 'icSkip'); assert.strictEqual(step().dataset.step, '1');
  $(w, 'nc-first').value = 'Rosa'; $(w, 'nc-last').value = 'Diaz';
  press(w, 'icSkip'); assert.strictEqual(step().dataset.step, '1'); assert.match(w.__alerts.pop(), /Program/);
  $(w, 'nc-program').value = 'champs';
  press(w, 'icSkip'); assert.strictEqual(step().dataset.step, '5');
  assert.strictEqual($(w, 'icSkip').style.display, 'none');
  assert.match($(w, 'icReview').textContent, /ProgramMDHHS \(CHAMPS\).*Still needed later/);
});

test('New client: a bad number in the folded section opens it instead of hiding the problem', () => {
  const w = loadApp(); resetStorage(w); mount(w, '<div class="page" id="page-new-client">', '<!-- CAREGIVERS PAGE -->', 'page-new-client');
  w.eval('showAlert=function(){};_icStep=1;ncProgramToggle();icRender();');
  $(w, 'nc-first').value = 'Rosa'; $(w, 'nc-last').value = 'Diaz'; $(w, 'nc-program').value = 'champs'; $(w, 'nc-ssn').value = '123-4';
  const d = w.document.querySelector('.ic-more'); assert.ok(!d.open);
  w.icGo(5);
  assert.strictEqual(w.document.querySelector('.ic-step.active').dataset.step, '2'); assert.ok(d.open);
});
