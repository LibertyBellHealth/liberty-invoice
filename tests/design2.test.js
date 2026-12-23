'use strict';
// Design round 2: readable text, Home led by what is due, one set of task filters, one way to write a date.
const fs = require('node:fs'); const path = require('node:path');
const { test, after } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
after(() => loadApp().close());
const read = (f) => fs.readFileSync(path.join(__dirname, '..', f), 'utf8');

const ymd = (n) => { const d = new Date(); d.setDate(d.getDate() + n); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };
function app(profiles, todos) {
  const w = loadApp(); resetStorage(w);
  w.eval("_dashLaterOpen=false;_taskView.tab='today';");
  ['dashBody', 'dashDate', 'taskTabs', 'todoList'].forEach((id) => { if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend', `<div id="${id}"></div>`); });
  w.saveProfilesLS(profiles || {}); w._store.setItem('lhca_todos', JSON.stringify(todos || [])); w._profilesCache = null;
  w.isInvoiceAdmin = () => false;
  return w;
}
const carrier = (end) => ({ clientStatus: 'active', program: 'carrier', carrier: 'Humana', worker: 'Sam', carrierAuth: { startDate: '2026-01-01', endDate: end } });

test('dates read Jan 5, 2026 whatever form they were saved in, and odd text is left alone', () => {
  const w = loadApp();
  assert.strictEqual(w.showDate('2026-01-05'), 'Jan 5, 2026');
  assert.strictEqual(w.showDate('01/05/2026'), 'Jan 5, 2026');
  assert.strictEqual(w.showDate('2026-12-31T00:00:00.000Z'), 'Dec 31, 2026');   // a day, never moved by the time zone
  assert.strictEqual(w.showDate(''), ''); assert.strictEqual(w.showDate('spring'), 'spring'); assert.strictEqual(w.showDate('13/05/2026'), '13/05/2026');
  assert.strictEqual(w.showWhen('12/1/2026, 10:10:42 AM'), 'Dec 1, 2026, 10:10 AM');
  assert.strictEqual(w.showWhen('12/1/2026, 12:05:00 AM'), 'Dec 1, 2026, 12:05 AM');
  assert.strictEqual(w.showWhen('12/1/2026, 12:05:00 PM', true), 'Dec 1, 2026');
  assert.strictEqual(w.showWhen('12/1/2026, 12:05:00 PM'), 'Dec 1, 2026, 12:05 PM');
  assert.strictEqual(w.showWhen(null), ''); assert.strictEqual(w.showWhen('long ago'), 'long ago');
});

test('Home: due work, then what needs attention, then renewals; empty checks are one line', () => {
  const w = app({ Ann: carrier(ymd(10)), Bob: carrier(ymd(90)) }, [
    { id: 'a', text: 'Mine', due: ymd(0), assignee: 'pat@example.com' }, { id: 'b', text: 'Nobody', due: ymd(-1) }]);
  w.renderDashboard();
  const el = w.document.getElementById('dashBody');
  assert.deepStrictEqual([...el.querySelectorAll('h2')].map((h) => h.firstChild.textContent.trim()), ['Today’s priorities', 'Needs attention', 'Renewals in the next 30 days']);
  const rows = [...el.querySelectorAll('.dash-panel')[0].querySelectorAll('.dash-row')];
  assert.match(rows[0].textContent, /Nobody.*Unassigned/); assert.ok(rows[0].querySelector('.tk-unassigned'));
  assert.match(rows[1].textContent, /Mine.*Pat/); assert.ok(!rows[1].querySelector('.tk-unassigned'));
  assert.ok([...el.querySelectorAll('.dash-att')].every((b) => +b.querySelector('.dash-pill').textContent > 0));
  assert.match(el.querySelector('.dash-clear').textContent, /None: .*authorization expired/); assert.doesNotMatch(el.querySelector('.dash-clear').textContent, /no caregiver/);
  const later = el.querySelector('.dash-later');
  assert.match(later.textContent, /Later \(1\).*Bob/); assert.ok(!later.open);
  assert.match(el.querySelectorAll('.dash-panel')[2].textContent, /^Renewals in the next 30 daysAAnn/);
  w.eval('_dashLaterOpen=true'); w.renderDashboard();   // a background refresh keeps it open
  assert.ok(el.querySelector('.dash-later').open);
});

test('Home says how many due tasks it is not showing', () => {
  const t = (n) => Array.from({ length: n }, (_, i) => ({ id: 't' + i, text: 'T' + i, due: ymd(-1) }));
  let w = app({}, t(8)); w.renderDashboard();
  assert.strictEqual(w.document.querySelector('#dashBody .dash-more').textContent, '2 more');
  w = app({}, t(6)); w.renderDashboard();
  assert.ok(!w.document.querySelector('#dashBody .dash-more'));
});

test('Tasks: one set of counted tabs, with the owner of each task beside its date', () => {
  const w = app({}, [{ id: 'a', text: 'Call', due: ymd(-1) }, { id: 'b', text: 'File', due: ymd(0), assignee: 'pat@example.com' }]);
  w.renderTodos();
  assert.match(w.document.getElementById('taskTabs').textContent, /^Today & overdue 2/);
  const due = [...w.document.querySelectorAll('#todoList .tk-due')];
  assert.match(due[0].textContent, /^Overdue · [A-Z][a-z]{2} \d+, \d{4}Unassigned$/); assert.ok(due[0].querySelector('.tk-unassigned'));
  assert.match(due[1].textContent, /^Due todayPat$/); assert.ok(!due[1].querySelector('.tk-unassigned'));
  assert.doesNotMatch(read('index.html'), /taskSummary/);
});

test('screen text is 13px or larger, apart from initials, icons and the program tag in lists', () => {
  const css = read('styles.css').replace(/@media print\s*\{(?:[^{}]*\{[^{}]*\})*[^{}]*\}/g, '');
  const small = [...css.matchAll(/([^{}]+)\{([^{}]*)\}/g)].filter((m) => [...m[2].matchAll(/font-size: *([\d.]+)px/g)].some((f) => +f[1] > 0 && +f[1] < 13)).map((m) => m[1].replace(/\/\*[\s\S]*?\*\//g, '').trim());
  assert.deepStrictEqual(small.filter((x) => !/avatar|-av$|ic-num|wf-step-num|fileicon|sortable::after|\.ct-id>span/.test(x)), []);
  assert.doesNotMatch(read('index.html'), /font-size: *(\d|1[0-2])(\.\d+)?px/);
});

test('the state invoice form and its print rules are exactly as approved', () => {
  const crypto = require('node:crypto'); const sum = (s) => crypto.createHash('sha256').update(s).digest('hex').slice(0, 16);
  const html = read('index.html'), css = read('styles.css');
  const i = html.indexOf('class="wrap', html.indexOf('id="page-invoice"'));
  assert.strictEqual(sum(html.slice(i, html.indexOf('<div class="modal-overlay', i))), '6c172c73586bce91');
  assert.strictEqual(sum(css.slice(css.indexOf('/* INVOICE FORM (print-safe'), css.indexOf('/* DB sync-in-progress'))), '2799631be979c311');
  assert.strictEqual(sum(css.slice(css.indexOf('/* PRINT */'), css.indexOf('/* Hover-copy'))), '0172d87294e19903');
});
