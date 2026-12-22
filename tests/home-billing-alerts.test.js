'use strict';
// The bar above Clients is gone: its two billing alerts are on Home, for the owner only, and open Billing.
const { test, afterEach } = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs'); const path = require('node:path');
const { loadApp, resetStorage } = require('./harness');
const w = loadApp(); const real = { isInvoiceAdmin: w.isInvoiceAdmin, navBilling: w.navBilling };
afterEach(() => { Object.assign(w, real); });
const days = (n) => new Date(Date.now() - n * 86400000).toLocaleString();
function home(owner) {
  resetStorage(w); w.isInvoiceAdmin = () => owner; const P = w.defaultGenInvPeriod();
  const c = (name, x) => Object.assign({ clientName: name, clientStatus: 'active', startDate: '2025-01-01', invoices: [] }, x);
  const inv = (st, n, p) => ({ billingPeriod: p || '01/2026', status: st, savedAt: days(n), data: {} });
  w.saveProfilesLS({ Ann: c('Ann'), Bea: c('Bea', { invoices: [inv('submitted', 45, P), inv('submitted', 5), inv('paid', 90, '02/2026'), inv('draft', 90, '03/2026')] }),
    Car: c('Car', { program: 'carrier', invoices: [inv('submitted', 60)] }), Lou: c('Lou', { clientStatus: 'lost', invoices: [inv('submitted', 60)] }) });
  let b = w.document.getElementById('dashBody'); if (!b) { w.document.body.insertAdjacentHTML('beforeend', '<div id="dashBody"></div>'); b = w.document.getElementById('dashBody'); }
  w.renderDashboard();
  const tile = (t) => [...b.querySelectorAll('.dash-att')].find((e) => e.textContent.startsWith(t));
  return { b, P, tile };
}
test('Home counts last month\'s missing invoices, as Billing does, and invoices unpaid 30+ days', () => {
  const { tile, P } = home(true);
  assert.strictEqual(tile('Missing invoices').querySelector('.dash-pill').textContent, '1');
  assert.strictEqual(w._billingRows(P).filter((r) => !r.inv).length, 1); assert.ok(tile('Missing invoices').textContent.includes(w._monthShort(P)));
  assert.strictEqual(tile('Unpaid 30+ days').querySelector('.dash-pill').textContent, '2', 'a client who left can still owe; carrier, paid, draft and recent ones do not count');
});
test('each opens its Billing tab, on the month it counted', () => {
  const { tile, P } = home(true); let n = 0; w.navBilling = () => { n++; };
  w.eval("_billPeriod='01/2020';_billTab='send'");
  new w.Function(tile('Missing invoices').getAttribute('onclick')).call(w); assert.deepStrictEqual([w.eval('_billPeriod'), w.eval('_billTab'), n], [P, 'generate', 1]);
  w.eval("_billPeriod='01/2020'");
  new w.Function(tile('Unpaid').getAttribute('onclick')).call(w); assert.deepStrictEqual([w.eval('_billPeriod'), w.eval('_billTab'), n], ['01/2020', 'payments', 2]);
});
test('staff see neither, and birthdays and the old bar are gone', () => {
  const { b } = home(false); assert.doesNotMatch(b.textContent, /Missing invoices|Unpaid|birthday/i); assert.match(b.textContent, /No caregiver/);
  for (const f of ['app.js', 'index.html', 'styles.css']) assert.doesNotMatch(fs.readFileSync(path.join(__dirname, '..', f), 'utf8'), /attentionPanel|attn-item|dashBirthdays/, f);
});
