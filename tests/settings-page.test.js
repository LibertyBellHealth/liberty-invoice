'use strict';
// The Settings page: one section at a time, nothing typed is lost, and the wording matches what the app does.
const fs = require('node:fs'); const path = require('node:path');
const { test, after } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
after(() => loadApp().close());
const html = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
const PAGE = html.slice(html.indexOf('<div class="page" id="page-settings">'), html.indexOf('<!-- TASKS PAGE -->'));

function setup(owner) {
  const w = loadApp(); resetStorage(w);
  const d = w.document, $ = (q) => d.querySelector(q);
  const old = d.getElementById('page-settings'); if (old) old.remove();
  d.body.insertAdjacentHTML('beforeend', PAGE);
  ['revalidate', 'loadSigningTemplates', 'renderEmailAuditTable', 'bc'].forEach((n) => { w[n] = () => {}; });
  w.showPage = (n) => { d.querySelectorAll('.page').forEach((p) => p.classList.toggle('active', p.id === 'page-' + n)); };
  w.isInvoiceAdmin = () => owner !== false;
  w.eval("_setTab=''"); w.navSettings();
  const shown = () => [...d.querySelectorAll('#page-settings [data-set]')].filter((x) => !x.hidden).map((x) => x.getAttribute('data-set')).join();
  return { w, d, $, shown };
}

test('every menu entry has its own section, and one shows at a time', () => {
  const s = setup(); const tabs = s.w.eval('_SET_TABS').map((t) => t[0]);
  assert.deepStrictEqual([...s.d.querySelectorAll('#page-settings [data-set]')].map((x) => x.getAttribute('data-set')), [...tabs]);
  assert.strictEqual(s.shown(), 'account'); assert.ok(s.$('#setPage').classList.contains('set-menu-first'), 'a phone starts on the menu');
  for (const t of tabs) { s.w._setGo(t); assert.strictEqual(s.shown(), t); assert.strictEqual(s.d.querySelectorAll('#setMenu .on').length, 1); }
  assert.ok(!s.$('#setPage').classList.contains('set-menu-first'));
  s.w._setGo(''); assert.ok(s.$('#setPage').classList.contains('set-menu-first'));
});

test('a redraw after a load keeps the section and what was typed; opening the page again starts fresh', () => {
  const s = setup();
  s.w._setGo('agency'); s.$('#ag-phone').value = '313-555-0100'; s.w._setGo('rate');
  s.$('#stateRateInput').focus(); s.$('#stateRateInput').value = '28';
  s.w.navSettings();
  assert.deepStrictEqual([s.shown(), s.$('#ag-phone').value, s.$('#stateRateInput').value], ['rate', '313-555-0100', '28']);
  s.$('#stateRateInput').blur(); s.w.navSettings(); assert.strictEqual(s.$('#stateRateInput').value, String(s.w.stateRate()), 'a stale rate never stays');
  s.w.showPage('home'); s.w.navSettings(); assert.strictEqual(s.$('#ag-phone').value, s.w.getAgencyInfo().agency_phone);
});

test('only the owner can change the rate', () => {
  let s = setup(false); assert.ok(s.$('#stateRateInput').disabled); assert.strictEqual(s.$('#stateRateSave').style.display, 'none');
  s = setup(true); assert.ok(!s.$('#stateRateInput').disabled); assert.strictEqual(s.$('#stateRateSave').style.display, '');
});

test('the email log is newest first, from the server or from this browser', () => {
  const s = setup(); const row = (t, r) => ({ timestamp: t, recipient: r, success: true });
  const a = row('2026-10-01T10:00:00Z', 'old@example.com'), b = row('2026-12-01T10:00:00Z', 'new@example.com');
  for (const rows of [[a, b], [b, a]]) {
    s.w._renderEmailAuditTableFromArray(rows);
    assert.match(s.$('#emailAuditTableWrap').textContent, /new@example.com.*old@example.com/);
  }
});

test('plain words: no database names, file paths or claims that server records are only on this computer', () => {
  assert.doesNotMatch(PAGE.replace(/<!--[\s\S]*?-->/g, '').replace(/<[^>]+>/g, ' '), /Azure|SharePoint|Graph|JSON|PHI|cache|~\/|code change|stored locally/i);
  assert.match(PAGE, /id="dhsImportFile"/); assert.match(PAGE, /id="importFile"/);
});
