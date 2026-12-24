'use strict';
// The Reports page: missing invoices first, then the counts by client and by month, with filters.
const { test, after } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
after(() => loadApp().close());
const fire = (w, el) => new w.Function(el.getAttribute('onclick')).call(el);
const inv = (p, status) => ({ billingPeriod: p, status, savedAt: '2026-11-02T00:00:00Z', data: {} });
const month = (back) => { const d = new Date(); d.setDate(1); d.setMonth(d.getMonth() - back); return String(d.getMonth() + 1).padStart(2, '0') + '/' + d.getFullYear(); };
const LAST = month(1), BEFORE = month(2);

function setup(clients) {
  const w = loadApp(); resetStorage(w); const d = w.document;
  const old = d.getElementById('reportsContent'); if (old) old.remove();
  d.body.insertAdjacentHTML('beforeend', '<div id="reportsContent"></div>');
  const c = {}; Object.keys(clients).forEach((n, i) => { c['c' + (i + 1)] = Object.assign({ _name: n, _dbId: i + 1, clientStatus: 'active', startDate: '2025-01-01', invoices: [] }, clients[n]); });
  w._store.setItem('lhca_clients', JSON.stringify(c)); w.eval("_profilesCache=null;_clientCacheOk=null;_rep={due:'',month:'',status:''}");
  w.renderReports();
  const text = (q) => d.querySelector(q).textContent;
  const rows = (q) => [...d.querySelectorAll(q + ' tbody tr')].map((r) => [...r.cells].map((x) => x.textContent).join('|'));
  return { w, d, text, rows };
}
const PEOPLE = {
  'Ann Ash': { invoices: [inv(LAST, 'paid'), inv(BEFORE, 'submitted')] },
  'Ben Birch': { invoices: [inv(BEFORE.replace(/^0/, ''), 'draft')] },
  'Cy Cedar': { program: 'carrier' },
  'Di Dogwood': { clientStatus: 'inactive' },
  'Ed Elm': { startDate: '' },
  'Flo Fir': { startDate: '2099-01-01' },
};

test('missing invoices open on last month, for clients due only, and name who could not be checked', () => {
  const s = setup(PEOPLE);
  assert.strictEqual(s.d.getElementById('repDue').value, LAST);
  assert.match(s.text('#missingReportList'), /1 of 2 clients due an invoice/);
  assert.deepStrictEqual([...s.d.querySelectorAll('.rep-line .task-client')].map((b) => b.textContent), ['Ben Birch']);
  assert.match(s.text('#missingReportList'), /no start date is entered: Ed Elm$/);
  s.w._repSet('due', BEFORE);
  assert.match(s.text('#missingReportList'), /Every client due an invoice for .* has one/);   // '5/2026' counts as '05/2026'
});

test('Create invoice is for that client and the month being checked', () => {
  const s = setup(PEOPLE); const got = []; const real = s.w.navInvoice;
  s.w.navInvoice = (load, period) => got.push([s.w.eval('_activeKey'), load, period]);
  fire(s.w, s.d.querySelector('.rep-line .btn')); s.w.navInvoice = real;
  assert.deepStrictEqual(got, [['c2', null, LAST]]);
});

test('counts by client and month agree, one month however it was typed', () => {
  const s = setup(PEOPLE);
  const by = s.rows('#repInvoices');
  assert.strictEqual(by[0], 'Ann Ash|2|0|1|1'); assert.strictEqual(by[1], 'Ben Birch|1|1|0|0');
  assert.strictEqual(by.length, 7, 'every client, and the total'); assert.strictEqual(by[6], 'Total|3|1|1|1');
  assert.deepStrictEqual(s.rows('.report-section:last-child').map((r) => r.replace(/^[^|]*/, '')), ['|1|0|0|1', '|2|1|1|0']);
});

test('the filters narrow the list, survive a reload of the data, and can be cleared', () => {
  const s = setup(PEOPLE);
  s.w._repSet('month', BEFORE); assert.deepStrictEqual(s.rows('#repInvoices'), ['Ann Ash|1|0|1|0', 'Ben Birch|1|1|0|0', 'Total|2|1|1|0']);
  s.w._repSet('status', 'draft'); assert.deepStrictEqual(s.rows('#repInvoices'), ['Ben Birch|1|1|0|0', 'Total|1|1|0|0']);
  s.w.renderReports(); assert.strictEqual(s.d.getElementById('repStatus').value, 'draft'); assert.strictEqual(s.rows('#repInvoices').length, 2);
  s.w._repSet('status', 'paid'); assert.match(s.text('#repInvoices'), /No invoices match/);
  fire(s.w, s.d.querySelector('#repInvoices button')); assert.strictEqual(s.d.getElementById('repStatus').value, ''); assert.strictEqual(s.rows('#repInvoices').length, 7);
});

test('odd or missing data: no month, no status, a name with markup, no clients', () => {
  let s = setup({ '<b>Gus</b>': { invoices: [inv('', undefined), inv('13/2026', 'weird'), null] } });
  assert.strictEqual(s.d.querySelector('#reportsContent b'), null);
  assert.strictEqual(s.rows('#repInvoices')[0], '<b>Gus</b>|2|2|0|0'); assert.deepStrictEqual(s.rows('.report-section:last-child'), ['No month|2|2|0|0']);
  s = setup({}); assert.match(s.text('#reportsContent'), /No clients yet/);
});
