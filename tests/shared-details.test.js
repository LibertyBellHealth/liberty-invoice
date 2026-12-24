'use strict';
// The parts every page shares: one title each, the menu highlight, button sizes, date style.
const fs = require('node:fs'); const path = require('node:path');
const { test, after } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
after(() => loadApp().close());
const read = (f) => fs.readFileSync(path.join(__dirname, '..', f), 'utf8');
const html = read('index.html'), js = read('app.js');

test('every page has one main title, as a heading', () => {
  assert.doesNotMatch(html + js, /<div class="home-title"/);
  const pages = html.split('<div class="page').slice(1);
  for (const id of ['dashboard', 'home', 'new-client', 'caregivers', 'settings', 'tasks', 'reports', 'caseworkers', 'forms']) {
    const p = pages.find((x) => x.includes('id="page-' + id + '"'));
    // Caregivers and Caseworkers also hold a hidden detail view, headed by the person's name.
    const titles = (p.match(/<h1[ >][^>]*>?[^<]*/g) || []).filter((h) => !/detail/i.test(h));
    assert.strictEqual(titles.length, 1, id + ': ' + titles);
  }
});

test('the menu always shows where you are: a client, a new client and an invoice are under Clients', () => {
  const w = loadApp(); resetStorage(w); const d = w.document;
  const ids = [...html.matchAll(/id="(sb-[a-z]+)"/g)].map((m) => m[1]);
  const want = { detail: 'sb-home', 'new-client': 'sb-home', invoice: 'sb-home', home: 'sb-home', dashboard: 'sb-dashboard', 'form-fill': 'sb-forms', reports: 'sb-reports' };
  ids.concat(Object.keys(want).map((p) => 'page-' + p)).forEach((id) => { if (!d.getElementById(id)) d.body.insertAdjacentHTML('beforeend', '<div id="' + id + '" class="' + (id.startsWith('page-') ? 'page' : 'sb-btn') + '"></div>'); });
  for (const p of Object.keys(want)) {
    w.showPage(p);
    assert.deepStrictEqual([...d.querySelectorAll('[id^="sb-"].active')].map((x) => x.id), [want[p]], p);
  }
});

test('buttons use the two shared sizes: no one-off padding or text size on a small button', () => {
  const odd = [...(html + js).matchAll(/class="btn [^"]*btn-sm[^"]*" style="([^"]*)"/g)].map((m) => m[1]).filter((s) => /padding:(?!4px 10px)|font-size:(?!14px)/.test(s));
  assert.deepStrictEqual(odd, []);
});
