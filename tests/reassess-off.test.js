'use strict';
// Reassessments are off: nothing shows, counts or creates one, and nothing saved is lost. Carrier end dates stay.
const { test, after } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const tick = (ms) => new Promise((r) => setTimeout(r, ms || 5));
const plain = (o) => JSON.parse(JSON.stringify(o));
after(() => loadApp().close());
const real = {};
function stub(w, n, f) { if (!(n in real)) real[n] = w[n]; w[n] = f; }
const CW = { id: 'cw1', name: 'Casey', email: 'casey@example.com', agency: 'MDHHS - Test', org: 'MDHHS' };
const auth = (hours, effectiveDate, x) => Object.assign({ hours, minutes: 0, effectiveDate, tasks: [{ task: 'Bathing', freq: '7 days per week' }] }, x);
const time = (hh, x) => Object.assign({ svcHH: hh, svcMM: '00', hasComplex: false, medicaidId: '1', sigId: '1' }, x);
const client = (a, x) => Object.assign({ clientName: 'Ann', medicaidId: '1', clientStatus: 'active', caseworkerId: 'cw1', worker: 'Casey', startDate: '2026-12-01', authorization: a, invoices: [] }, x);
function app(prof) {
  const w = loadApp(); Object.keys(real).forEach((n) => { w[n] = real[n]; }); resetStorage(w);
  w.eval("_apiToken='t'; spToken='x'; activeProfileName=null; _activeKey=null; _savesInFlight=0;");
  const s = { alerts: [], confirms: [], saves: [] };
  stub(w, 'fetch', async () => { throw new Error('offline'); });
  stub(w, 'showAlert', (m) => s.alerts.push(String(m)));
  stub(w, 'showConfirm', (m, ok, o) => { s.confirms.push(String(m)); s.ok = ok; s.opt = o; });
  stub(w, 'saveProfileSP', async (n, p) => { s.saves.push(plain(p)); });
  ['showToast', 'updateStats', 'renderSidebarClients', 'aiTrack', 'switchTab', 'logActivity', 'batchSaveWithSummary', 'renderOverviewPane', 'previewMonthlyInvoices'].forEach((n) => { if (typeof w[n] === 'function') stub(w, n, () => Promise.resolve({})); });
  w.saveSigsLS([{ id: '1', data: 'x' }]); w.saveCaseworkersLS([CW]);
  if (prof) { w.saveProfilesLS({ Ann: prof }); w._setActiveClient(w._clientRef('Ann')); }
  s.ann = () => w.getProfiles().Ann;
  w.document.querySelectorAll('#saveStatusToast').forEach((e) => e.remove());   // an earlier test's notice
  if (!w.document.getElementById('dupWarning')) w.document.body.insertAdjacentHTML('beforeend', '<div id="dupWarning"></div>');
  return { w, s };
}


const mdy = (n) => { const d = new Date(); d.setDate(d.getDate() + n); return [d.getMonth() + 1, d.getDate()].map((x) => String(x).padStart(2, '0')).join('/') + '/' + d.getFullYear(); };
const ymd = (n) => { const p = mdy(n).split('/'); return p[2] + '-' + p[0] + '-' + p[1]; };
const OLD = { id: 't1', dbId: 1, text: 'DHS-1210 reassessment due (' + mdy(-5) + ')', client: 'Ann', due: ymd(-5), done: false, sourceKey: 'renew-dhs:7' };
const KEEP = { id: 't2', dbId: 2, text: 'Call Ann', client: 'Ann', due: ymd(-5), done: false };
function page() {
  const { w, s } = app(client(Object.assign(auth(40, '01/01/2026'), { reassessDate: mdy(-5) })));
  const all = w.getClients(); const k = Object.keys(all)[0];
  all.Car = { clientName: 'Car', clientStatus: 'active', program: 'carrier', startDate: '2026-01-01', carrierAuth: { startDate: '2026-01-01', endDate: ymd(10) } };
  w.saveProfilesLS(all); w.saveTodos([OLD, KEEP].map((t) => Object.assign({}, t, { client: w.clientNameOf(k) })));
  ['dashBody', 'dashDate', 'overviewContent', 'taskBadge', 'todoList', 'taskSummary'].forEach((id) => { if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend', `<div id="${id}"></div>`); });
  return { w, s, k };
}
test('Home shows no reassessment, and still shows the carrier end date and other tasks', () => {
  const { w } = page(); assert.strictEqual(w.dashboardData().reassessOverdue.length, 0); w.renderDashboard(); const t = w.document.getElementById('dashBody').textContent;
  assert.doesNotMatch(t, /reassess/i); assert.match(t, /Car.*Authorization ends/); assert.match(t, /Call Ann/); assert.match(t, /Tasks needing attention1/); assert.match(t, /Upcoming renewals1Managed care/);
});
test('hidden tasks are not listed, searched or counted, but stay saved and return with the switch', () => {
  const { w } = page(); w._taskView.tab = 'open'; w.renderTodos(); w.updateTaskBadge();
  const list = () => w.document.getElementById('todoList').textContent;
  assert.doesNotMatch(list(), /reassess/i); assert.match(list(), /Call Ann/); assert.strictEqual(w.document.getElementById('taskBadge').textContent, '1');
  assert.strictEqual(w.gsResults('reassessment').length, 0);
  assert.strictEqual(w.getTodos().length, 2, 'still saved');
  w.REASSESS_ON = true; try { w.renderTodos(); assert.match(list(), /reassess/i); } finally { w.REASSESS_ON = false; }
  assert.strictEqual(w.shownTodos().length, 1);
  assert.ok(!w._isReassessTask({ text: 'DHS-1210 reassessment: call Ann' }), 'a task someone typed is not hidden');
  w.saveTodos([Object.assign({}, OLD, { done: true })]); assert.strictEqual(w.shownTodos().length, 1, 'finished ones stay in Completed');
});
test('no reassessment task is made or raised', () => {
  const { w, k } = page(); const n = w.getTodos().length;
  w.saveTodos([]); w._syncReassessTask(k, mdy(30)); assert.strictEqual(w.getTodos().length, 0); assert.ok(n);
  const p = { a: { clientName: 'Ann', _dbId: 7, clientStatus: 'active', authorization: { hours: 5, reassessDate: mdy(-5) } } };
  assert.strictEqual(w.autoTaskPlan(p, {}, [], [Object.assign({}, OLD)], ymd(0)).escalate.length, 0);
});
test('the Authorization tab, its form and the Overview hide the date, and saving keeps it', () => {
  const { w, k } = page(); w._setActiveClient(k);
  if (!w.document.getElementById('authContent')) w.document.body.insertAdjacentHTML('beforeend', '<div id="authContent"></div>');
  w.renderAuthPane(false); const pane = w.document.getElementById('authContent'); assert.match(pane.textContent, /Effective/); assert.doesNotMatch(pane.textContent, /reassess/i);
  w.renderAuthPane(true); const f = w.document.getElementById('ei-auth-reassess'); assert.strictEqual(f.value, mdy(-5)); assert.strictEqual(f.closest('.info-field').style.display, 'none');
  w.saveAuthPane(); assert.strictEqual(w.getClients()[k].authorization.reassessDate, mdy(-5));
});
test('every place that prints the date asks the switch', () => {
  const src = require('node:fs').readFileSync(require('node:path').join(__dirname, '..', 'app.js'), 'utf8');
  for (const re of [/\(REASSESS_ON\?row\('Reassessment due'/, /var reassess=REASSESS_ON\?/, /\(!REASSESS_ON\?'':'<div class="ov-row"><span class="ov-label">Reassess due/]) assert.match(src, re);
});
