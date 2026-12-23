'use strict';
// Opening the CRM before signing in showed "The CRM has not accepted <owner>": Home asked for the owner's
// alerts with no token, the 401 was taken for a rejected account, and a locked page was handed a token.
const { test, after } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const tick = (ms) => new Promise((r) => setTimeout(r, ms || 10));
after(() => loadApp().close());
let real = null;
function page() {
  const w = loadApp(); resetStorage(w); real = real || w.fetch;
  w.eval('_apiToken = null; _ownerAttAt = 0; _ownerAtt = null; _apiEverOk = false; _authRecovering = false; _hideAuthExpiredBanner(); _acct = null;');
  w.document.querySelectorAll('#authExpiredBar').forEach((b) => b.remove());
  if (!w.document.getElementById('dashBody')) { const d = w.document.createElement('div'); d.id = 'dashBody'; w.document.body.appendChild(d); }
  const s = { asked: 0 };
  w.fetch = async (u) => { if (/\/attention$/.test(String(u))) s.asked++; return { ok: true, status: 200, json: async () => ({ items: [] }) }; };
  w.eval('msalInstance = { getAllAccounts: () => [{ homeAccountId: "h1", username: "tommy@mybellcare.com" }], acquireTokenSilent: async () => { window._gave = (window._gave || 0) + 1; return { accessToken: "new" }; } }');
  w._gave = 0;
  s.bar = () => { const b = w.document.getElementById('authExpiredBar'); return !!b && b.style.display !== 'none'; };
  return { w, s };
}

test('Home asks for the owner’s alerts only once signed in, and then right away', async () => {
  const { w, s } = page();
  w.renderDashboard(); await tick(); assert.ok(w.document.getElementById('dashBody').innerHTML, 'Home was drawn'); assert.strictEqual(s.asked, 0);
  w.eval("_apiToken = 't'"); w.renderDashboard(); w.renderDashboard(); await tick();
  assert.strictEqual(s.asked, 1, 'asked at once after sign-in, then at most once a minute');
});
test('a refusal on a locked page shows no banner and brings back no token', async () => {
  const { w, s } = page(); w.localStorage.setItem('lhca_locked', 'idle');
  w._onApiAuthFail(); await tick();
  assert.deepStrictEqual([s.bar(), w._gave, w.eval('_apiToken')], [false, 0, null]);
  // Unlocked, an expired sign-in is still reported and renewed.
  w.localStorage.removeItem('lhca_locked'); w._onApiAuthFail(); await tick();
  assert.deepStrictEqual([s.bar(), w._gave, w.eval('_apiToken')], [true, 1, 'new']);
});
