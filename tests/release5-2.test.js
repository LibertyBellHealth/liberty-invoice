'use strict';
// Release 5.2: the browser sends backup clients to the server's restore and never merges them itself.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const reply = (status, body) => Promise.resolve({ ok: status < 400, status, text: () => Promise.resolve(JSON.stringify(body)) });
function capture(w, status, body) {
  const sent = [];
  w.fetch = (url, opt) => { sent.push({ url: String(url), body: JSON.parse(opt.body) }); return reply(status, body); };
  return sent;
}

test('the restore request carries the backup client and its invoices, never an id', async () => {
  const w = loadApp(); resetStorage(w);
  const sent = capture(w, 200, { id: 5, filled: [] });
  await w.restoreClientOnServer('Ann Lee', { _dbId: 99, phone: '555', ssn: '123-45-6789',
    invoices: [{ billingPeriod: '2026-11', status: 'paid', invoiceNote: 'n', data: { svcHH: '2' }, dbId: 7, rowVersion: 'AA' }] });
  const b = sent[0].body;
  assert.match(sent[0].url, /\/homecare-clients\/restore$/);
  assert.strictEqual(b.client.client_name, 'Ann Lee');
  assert.strictEqual(b.client.phone, '555');
  assert.strictEqual(b.client.ssn, '123-45-6789');
  assert.ok(!('id' in b.client) && !('expected_version' in b.client), 'the server finds the client by name');
  assert.deepStrictEqual(b.invoices, [{ billing_period: '2026-11', status: 'paid', invoice_note: 'n', invoice_data: '{"svcHH":"2"}',
    send_state: '', send_recipient: '', send_claimed_at: '' }]);
});

test('a masked SSN from a weekly backup is not sent', async () => {
  const w = loadApp(); resetStorage(w);
  const sent = capture(w, 200, {});
  await w.restoreClientOnServer('Ann Lee', { ssn: '***-**-6789' });
  assert.ok(!('ssn' in sent[0].body.client));
});

test('a refused restore rejects with the server’s message', async () => {
  const w = loadApp(); resetStorage(w);
  capture(w, 500, { error: 'Server error. Nothing was restored for this client — try again.' });
  await assert.rejects(w.restoreClientOnServer('Ann Lee', {}), /Nothing was restored/);
});

test('invoices only the owner may restore are named in the summary', async () => {
  const w = loadApp(); resetStorage(w);
  const shown = [];
  w.showConfirm = (msg, ok, opts) => { shown.push(String(msg)); if (typeof ok === 'function' && /already here/.test(msg)) ok(); };
  w.showToast = () => {}; w.loadProfilesAPI = () => {}; w.logActivity = () => {};
  w.restoreClientOnServer = () => Promise.resolve({ invoicesSkipped: [{ period: '2026-11', reason: 'owner only' }] });
  w.importProfiles({ target: { files: [new w.File([JSON.stringify({ clients: { 'Ann Lee': { clientName: 'Ann Lee' } } })], 'b.json')], value: '' } });
  for (let i = 0; i < 60 && !shown.some(m => /confirmed saved/.test(m)); i++) await new Promise(r => setTimeout(r, 5));
  assert.ok(shown.some(m => /Invoices left out:[^]*Ann Lee 2026-11 \(only the owner can restore a sent or paid invoice\)/.test(m)), shown.join(' | '));
});
