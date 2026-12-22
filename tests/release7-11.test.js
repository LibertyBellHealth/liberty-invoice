'use strict';
// Release 7.11: every list shows clients by store key. Two clients with the same name are two rows,
// each opening, counting and exporting as its own person. The duplicate-name block stays on; these
// tests put duplicates in directly.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
loadApp().REASSESS_ON = true;   // off in the app for now; kept working for when it returns

const tick = (ms = 20) => new Promise((r) => setTimeout(r, ms));
const raw = (w) => JSON.parse(w._store.getItem('lhca_clients') || '{}');
const STUBS = ['fetch', 'showConfirm', 'showAlert', 'saveProfileSP', 'addAuditEntry', 'navHome', 'showToast',
  'logActivity', 'navDetail', 'renderSidebarClients', 'updateStats', 'showPage', 'switchTab', 'bc', 'navInvoice',
  'loadInvoiceForCapture', 'captureInvoicePDF', '_logBulkExport', 'deleteClientOnServer', 'clearBulkSelect',
  'renderClientTable', 'openClient', 'exportReportExcel'];
let real = null;
function app() {
  const w = loadApp();
  if (!real) { real = {}; STUBS.forEach((f) => { real[f] = w[f]; }); real.XLSX = w.XLSX; real.JSZip = w.JSZip; }
  Object.assign(w, real);
  resetStorage(w);
  w.eval("activeProfileName=null; _activeKey=null; _savesInFlight=0; spToken=null; bulkSelected={}; _clientPreset=null;");
  const s = { saves: [], audits: [], alerts: [], opened: [], activity: [] };
  w.saveProfileSP = (n, d) => { s.saves.push({ name: n, id: d._dbId, status: d.clientStatus }); return Promise.resolve(); };
  w.addAuditEntry = (n, a, id) => { s.audits.push({ name: n, action: a, id }); };
  w.showConfirm = (m, ok) => { s.confirm = String(m); s.ok = ok; };
  w.showAlert = (m) => { s.alerts.push(String(m)); };
  w.logActivity = (t, m) => { s.activity.push(m); };
  ['navHome', 'showToast', 'renderSidebarClients', 'updateStats', 'showPage', 'switchTab', 'bc', '_logBulkExport']
    .forEach((f) => { w[f] = () => {}; });
  return { w, s };
}
function dom(w, html) {
  const d = w.document.createElement('div'); d.innerHTML = html;
  Array.from(d.children).forEach((el) => { const old = w.document.getElementById(el.id); if (old) old.remove(); w.document.body.appendChild(el); });
}
// Two Jane Does (ids 7 and 8) and a Bo, as the store would hold them.
function seedTwins(w, extra) {
  const base = { clientStatus: 'active', startDate: '2025-01-01', invoices: [], caregiverId: 'cg1', caseworkerId: 'cw1',
    authorization: { hours: 10, minutes: 0, tasks: [], effectiveDate: '06/20/2026', reassessDate: '01/05/2027' } };
  const c = {
    c7: Object.assign({}, base, { _name: 'Jane Doe', clientName: 'Jane Doe', _dbId: 7, medicaidId: '1111', city: 'Flint', dob: '1950-12-20' }),
    c8: Object.assign({}, base, { _name: 'Jane Doe', clientName: 'Jane Doe', _dbId: 8, medicaidId: '2222', city: 'Lansing', dob: '1950-12-22' }),
    c9: { _name: 'Bo Ray', clientName: 'Bo Ray', _dbId: 9, clientStatus: 'active', startDate: '2025-01-01', invoices: [] },
  };
  Object.keys(extra || {}).forEach((k) => Object.assign(c[k], extra[k]));
  w._store.setItem('lhca_clients', JSON.stringify(c));
  w._store.setItem('lhca_caregivers', JSON.stringify({ cg1: { id: 'cg1', name: 'Pat Care', status: 'active' } }));
  w._store.setItem('lhca_caseworkers', JSON.stringify([{ id: 'cw1', name: 'Sam Worker', supervisor_id: 's1' }]));
  w._profilesCache = null;
}
// Values from the app's window compare unequal across windows; compare plain copies.
const eq = (a, b) => assert.deepStrictEqual(JSON.parse(JSON.stringify(a)), b);
// Inline handlers don't run in this harness; call one as the page would.
const fire = (w, el, attr) => new w.Function(el.getAttribute(attr || 'onclick')).call(el);
const inv = (period, status) => ({ billingPeriod: period, status: status || 'draft', savedAt: '2026-11-02T00:00:00Z', data: {} });

test('opening a client by key opens that twin, not the first of the name', () => {
  const { w } = app(); seedTwins(w);
  dom(w, '<div id="detailAvatar"></div><div id="detailName"></div><div id="detailMeta"></div><button id="detailNewInvoiceBtn"></button>');
  w.openClient('c8');
  eq([w.eval('_activeKey'), w.eval('activeProfileName'), w.curClient().city], ['c8', 'Jane Doe', 'Lansing']);
  w.openClient('c7');
  assert.strictEqual(w.curClient().city, 'Flint');
  w._setActiveClient('c8');
  assert.strictEqual(w.curClient().city, 'Lansing');
  eq([w.getClientById(8).city, w._clientNameById(8), w._nameNow('c8')], ['Lansing', 'Jane Doe', 'Jane Doe']);
});

test('the client table shows both twins, and each row opens its own', () => {
  const { w, s } = app(); seedTwins(w);
  w.openClient = (k) => s.opened.push(k);
  w.renderClientTable('active');
  const rows = Array.from(w.document.querySelectorAll('#clientTableBody tr'));
  assert.strictEqual(rows.length, 3);
  rows.forEach((r) => r.children[2].dispatchEvent(new w.MouseEvent('click', { bubbles: true })));
  eq(s.opened.slice().sort(), ['c7', 'c8', 'c9']);
  const links = rows.map((r) => r.querySelector('a').getAttribute('href')).sort();
  eq(links, ['#/client/7', '#/client/8', '#/client/9']);
});

test('searching the table by name finds both twins; ticking one selects only it', () => {
  const { w } = app(); seedTwins(w);
  dom(w, '<input id="clientSearch" value="jane">');
  w.renderClientTable('active');
  const boxes = Array.from(w.document.querySelectorAll('#clientTableBody tr input[type=checkbox]'));
  assert.strictEqual(boxes.length, 2);
  boxes[1].checked = true; fire(w, boxes[1], 'onchange');
  assert.strictEqual(Object.keys(w.eval('bulkSelected')).length, 1);
  assert.ok(['c7', 'c8'].includes(Object.keys(w.eval('bulkSelected'))[0]));
  w.document.getElementById('clientSearch').remove();
});

test('the dashboard counts each twin and opens the list narrowed to their keys', () => {
  const { w } = app(); seedTwins(w);
  const d = w.dashboardData('2026-12-16');
  eq(d.active.slice().sort(), ['c7', 'c8', 'c9']);
  eq(d.reassessSoon.slice().sort(), ['c7', 'c8']);
  eq(d.renewals.map((r) => r.key).sort(), ['c7', 'c8']);
  eq(d.renewals.map((r) => w.buildClientUrl(r.key)).sort(), ['#/client/7', '#/client/8']);
  w.renderClientTable = () => {};
  w.navClientsPreset('x', ['c8']);
  w.renderClientTable = real.renderClientTable;
  w.renderClientTable('active');
  const rows = w.document.querySelectorAll('#clientTableBody tr');
  assert.strictEqual(rows.length, 1);
  assert.strictEqual(rows[0].querySelector('a').getAttribute('href'), '#/client/8');
});

test('the home stats and attention panel count both twins', () => {
  const { w } = app(); seedTwins(w, { c7: { invoices: [inv('11/2026')] }, c8: { invoices: [inv('11/2026'), inv('10/2026')] } });
  w.updateStats = real.updateStats;
  w.updateStats();
  assert.strictEqual(w.document.getElementById('statTotal').textContent, '3');
  assert.strictEqual(w.document.getElementById('statInvoices').textContent, '3');
});

test('global search lists both twins, each opening its own', () => {
  const { w, s } = app(); seedTwins(w);
  w.openClient = (k) => s.opened.push(k);
  const hits = w.gsResults('jane').filter((x) => x.kind === 'Clients');
  assert.strictEqual(hits.length, 2);
  hits.forEach((h) => h.go());
  eq(s.opened.slice().sort(), ['c7', 'c8']);
  eq(w.gsResults('2222').filter((x) => x.kind === 'Clients').map((x) => x.meta), ['2222']);
});

test('birthdays and recently viewed list a twin hidden from the name view', () => {
  const { w } = app(); seedTwins(w);
  const bd = w.upcomingBirthdays('2026-12-16', 14).filter((b) => b.kind === 'Client');
  eq(bd.map((b) => b.id + ':' + b.name), ['c7:Jane Doe', 'c8:Jane Doe']);
  w._dashRemember('client', 'c8');
  eq(w._dashRecent().filter((r) => r.kind === 'Client').map((r) => r.href), ['#/client/8']);
});

test('bulk status change touches only the ticked twin', async () => {
  const { w, s } = app(); seedTwins(w);
  w.eval("bulkSelected={c8:true}");
  w.bulkSetClientStatus('lost');
  await tick();
  eq([raw(w).c7.clientStatus, raw(w).c8.clientStatus], ['active', 'lost']);
  eq(s.saves.map((x) => x.id + ':' + x.status), ['8:lost']);
  eq([w._auditLines('c:c8').length, w._auditLines('c:c7').length], [1, 0]);
});

test('bulk Mark Active names a twin without authorization by name', () => {
  const { w, s } = app(); seedTwins(w, { c8: { clientStatus: 'inactive', authorization: {} } });
  w.eval("bulkSelected={c8:true}");
  w.bulkSetClientStatus('active');
  assert.match(s.alerts[0], /• Jane Doe/);
  assert.strictEqual(raw(w).c8.clientStatus, 'inactive');
});

test('bulk delete deletes the ticked twin by id and keeps the other', async () => {
  const { w, s } = app(); seedTwins(w);
  const del = [];
  w.deleteClientOnServer = (ref) => { del.push(ref); return Promise.resolve({ ok: true }); };
  w.clearBulkSelect = () => {}; w.renderClientTable = () => {};
  w.eval("bulkSelected={c8:true}");
  w.bulkDelete();
  assert.match(s.confirm, /• Jane Doe/);
  await s.ok(); await tick();
  eq(del, ['c8']);
  eq(Object.keys(raw(w)).sort(), ['c7', 'c9']);
});

test('bulk delete skips a client deleted elsewhere while the dialog was open', async () => {
  const { w, s } = app(); seedTwins(w);
  const del = [];
  w.deleteClientOnServer = (ref) => { del.push(ref); return Promise.resolve({ ok: true }); };
  w.clearBulkSelect = () => {}; w.renderClientTable = () => {};
  w.eval("bulkSelected={c8:true,c9:true}");
  w.bulkDelete();
  const c = raw(w); delete c.c8; w._store.setItem('lhca_clients', JSON.stringify(c)); w._profilesCache = null;
  await s.ok(); await tick();
  eq(del, ['c9']);
});

test('caregiver and caseworker pages list both twins, each opening its own', () => {
  const { w, s } = app(); seedTwins(w);
  w.openClient = (k) => s.opened.push(k);
  dom(w, '<div id="cgClientsContent"></div><div id="cwClientsContent"></div><div id="cwpane-overview"></div>');
  w.eval("activeCgId='cg1'; activeCwId='cw1'");
  w.renderCgClientsPane();
  Array.from(w.document.querySelectorAll('#cgClientsContent > div')).forEach((r) => r.click());
  w.renderCwClientsPane();
  Array.from(w.document.querySelectorAll('#cwClientsContent > div')).forEach((r) => r.click());
  eq(s.opened.slice().sort(), ['c7', 'c7', 'c8', 'c8']);
  s.opened.length = 0;
  w.renderCwOverviewPane();
  Array.from(w.document.querySelectorAll('#cwpane-overview [onclick^="openClient"]')).forEach((r) => fire(w, r));
  eq(s.opened.slice().sort(), ['c7', 'c8']);
  w.eval("activeCgId=null; activeCwId=null");
});

test('a supervisor\'s client list carries each twin\'s key', () => {
  const { w } = app(); seedTwins(w);
  w._store.setItem('lhca_supervisors', JSON.stringify({ s1: { id: 's1', name: 'Sue Boss' } }));
  const rows = w._supClientNames('s1');
  eq(rows.map((r) => r.key + ':' + r.name), ['c7:Jane Doe', 'c8:Jane Doe']);
});

test('the activity feed links a name one client has, never a name twins share', () => {
  const { w } = app(); seedTwins(w);
  w._store.setItem('lhca_activity', JSON.stringify([
    { type: 'edit', text: 'Profile updated: Jane Doe', ts: 'now' },
    { type: 'edit', text: 'Profile updated: Bo Ray', ts: 'now' }]));
  const opened = []; w.navDetail = (k) => opened.push(k);
  w.renderActivityFeed();
  const items = Array.from(w.document.querySelectorAll('#activityList .af-item'));
  items.forEach((i) => i.click());
  eq(opened, ['c9']);
});

test('reports keep twins apart: per-client rows, missing invoices, the export', () => {
  const { w, s } = app(); seedTwins(w, { c7: { invoices: [inv('11/2026', 'paid')] } });
  dom(w, '<div id="reportsContent"></div>');
  w.openClient = (k) => s.opened.push(k);
  w.renderReports();
  const per = Array.from(w.document.querySelectorAll('#reportsContent td[onclick^="openClient"]'));
  per.forEach((td) => fire(w, td));
  eq(s.opened.slice().sort(), ['c7', 'c8', 'c9']);
  w.document.getElementById('missingPeriodCustom').value = '11/2026';
  w.updateMissingReport(true);
  const btns = Array.from(w.document.querySelectorAll('#missingReportList button'));
  assert.strictEqual(btns.length, 2);   // c8 and Bo; c7 has 11/2026
  const set = []; w.navInvoice = () => set.push(w.eval('_activeKey'));
  btns.forEach((b) => fire(w, b));
  eq(set.sort(), ['c8', 'c9']);
});

test('the roster spreadsheet has a row per twin, with each one\'s own details', () => {
  const { w } = app(); seedTwins(w, { c8: { invoices: [inv('11/2026')] } });
  const sheets = {};
  w.XLSX = { utils: { book_new: () => ({}), json_to_sheet: (r) => r, aoa_to_sheet: (r) => r,
    book_append_sheet: (wb, sh, name) => { sheets[name] = sh; } }, writeFile: () => {} };
  w.exportClientsXLSX();
  const jane = sheets.Clients.filter((r) => r['Client Name'] === 'Jane Doe').map((r) => r['Medicaid ID']).sort();
  eq(jane, ['1111', '2222']);
  eq(sheets.Invoices.map((r) => r['Client Name'] + ':' + r['Medicaid ID']), ['Jane Doe:2222']);
  w.exportReportExcel();
  eq(sheets.Invoices.slice(1).map((r) => r[0] + ':' + r[1]), ['Jane Doe:2222']);
});

test('a FULL-SSN roster export audits each client by id', () => {
  const { w, s } = app(); seedTwins(w);
  w._logRosterExport(true);
  eq(s.audits.map((a) => a.id).sort(), [7, 8, 9]);
});

test('PDF folders: each twin\'s invoices come from that twin, in a folder of their own', async () => {
  const { w, s } = app(); seedTwins(w, { c7: { invoices: [inv('10/2026')] }, c8: { invoices: [inv('11/2026')] } });
  dom(w, '<div id="page-invoice" class="page"></div>');
  const folders = {}, captured = [];
  w.JSZip = function () { this.folder = (n) => { folders[n] = []; return { file: (f) => folders[n].push(f) }; };
    this.generateAsync = () => Promise.resolve(new w.Blob([''])); };
  w.loadInvoiceForCapture = (ref, i) => { captured.push(w._recOf(ref).medicaidId + ':' + i.billingPeriod); return Promise.resolve(); };
  w.captureInvoicePDF = () => Promise.resolve('');
  w.URL.createObjectURL = () => 'blob:x'; w.URL.revokeObjectURL = () => {};
  await w.exportClientsAsPDFFolders();
  if (s.ok) await s.ok();
  await tick(50);
  eq(captured.sort(), ['1111:10/2026', '2222:11/2026']);
  eq(Object.keys(folders).sort(), ['Jane Doe (1111)', 'Jane Doe (2222)']);
});

test('opening a deleted twin by key does not open the namesake left behind', () => {
  const { w } = app(); seedTwins(w);
  const c = raw(w); delete c.c8; w._store.setItem('lhca_clients', JSON.stringify(c)); w._profilesCache = null;
  const opened = [], toasts = []; w.navDetail = (k) => opened.push(k); w.showToast = (m) => toasts.push(m);
  w.openClient('c8');
  eq([opened, toasts.length], [[], 1]);
});

test('an invoice PDF prints the twin it was made for', async () => {
  const { w } = app(); seedTwins(w);
  dom(w, '<input id="clientName"><input id="clientName2"><input id="medicaidId"><input id="hourlyRate">');
  try { await w.loadInvoiceForCapture('c8', inv('11/2026'), '11/2026'); } catch (e) { /* later fields are not on this test page */ }
  eq([w.document.getElementById('clientName').value, w.document.getElementById('medicaidId').value], ['Jane Doe', '2222']);
});

test('the caseworker list counts both twins', () => {
  const { w } = app(); seedTwins(w);
  dom(w, '<table><tbody id="cwTableBody"></tbody></table>');
  w.renderCaseworkerList();
  const row = w.document.querySelector('#cwTableBody tr');
  assert.ok(Array.from(row.children).some((td) => td.textContent.trim() === '2'), row.textContent);
});

test('the caregiver list counts both twins', () => {
  const { w } = app(); seedTwins(w);
  dom(w, '<table><tbody id="cgTableBody"></tbody></table>');
  w.renderCaregiverGrid();
  const row = w.document.querySelector('#cgTableBody tr');
  assert.ok(Array.from(row.children).some((td) => td.textContent.trim() === '2'), row.textContent);
});
