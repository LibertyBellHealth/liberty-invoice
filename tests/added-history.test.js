'use strict';
// New people and new invoices show on their own Audit tab, and so do supervisor edits.
const { test, after } = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const path = require('node:path');
const { loadApp, resetStorage } = require('./harness');

const PAGE = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8').replace(/^[\s\S]*<body[^>]*>/, '').replace(/<script[\s\S]*?<\/script>/g, '');

const wait = (ms) => new Promise((r) => setTimeout(r, ms || 30));
after(() => loadApp().close());
const real = {};
function stub(w, n, f) { if (!(n in real)) real[n] = w[n]; w[n] = f; }
function app(server) {
  const w = loadApp(); Object.keys(real).forEach((n) => { w[n] = real[n]; }); resetStorage(w); w.document.body.innerHTML = PAGE;
  w.eval("_apiToken='t'; spToken='x'; activeProfileName=null; _activeKey=null; _savesInFlight=0;");
  const s = { calls: [] };
  stub(w, 'fetch', async (url, o) => {
    const p = String(url).replace(/^.*\/api/, ''), body = o && typeof o.body === 'string' && o.body[0] === '{' ? JSON.parse(o.body) : null;
    s.calls.push({ path: p, body, method: (o && o.method) || 'GET' });
    const [st, b] = (server && server(p, body)) || (p === '/homecare-clients' ? [201, { id: 7, row_version: 'v1' }] : p === '/invoices' ? [200, { id: 70, row_version: 'i1' }] : [200, { id: 'x', row_version: 'v1' }]);
    return { ok: st < 400, status: st, json: async () => b, text: async () => JSON.stringify(b) };
  });
  stub(w, 'showConfirm', (m, ok, o) => { s.ok = ok; s.opt = o; });
  ['showAlert', 'showToast', 'loadTasksAPI', 'renderTodos', 'updateStats', 'renderSidebarClients', 'aiTrack', 'navDetail', 'bc', '_fillSupHeader', 'refreshSupervisorDropdowns'].forEach((n) => { if (typeof w[n] === 'function') stub(w, n, () => {}); });
  // Lines about one record; the general activity log (event types other than 'audit') is not that.
  s.lines = () => s.calls.filter((c) => c.path === '/audit' && c.body.event_type === 'audit').map((c) => [c.body.action, c.body.client_id || c.body.record_type + ':' + c.body.record_id]);
  s.sent = (p) => s.calls.filter((c) => c.method === 'POST' && c.path === p).map((c) => c.body);
  return { w, s };
}
const set = (w, o) => Object.keys(o).forEach((id) => { w.document.getElementById(id).value = o[id]; });

test('a new client gets a line under the id the server just gave them; a failed save records nothing until it works', async () => {
  let up = false;
  const { w, s } = app((p) => (p === '/homecare-clients' && !up ? [500, { error: 'x' }] : null));
  set(w, { 'nc-program': 'champs', 'nc-status': 'inactive' });
  w._doCreateClient('Ann Lee', 'Ann', '', 'Lee', ''); await wait();
  assert.deepStrictEqual(s.lines(), []);
  up = true; const k = Object.keys(w.getClients())[0];
  await w.saveProfileSP('Ann Lee', w._recOf(k), true); await wait();
  assert.deepStrictEqual(s.lines(), [['Client added', 7]]);
});

test('caregivers: the form says added for a new one and updated for an existing one', async () => {
  const { w, s } = app();
  set(w, { 'cg-editing-id': '', 'cg-first': 'Pat', 'cg-last': 'Care' }); w.saveCaregiver(); await wait();
  const id = Object.keys(w.getCaregivers())[0];
  set(w, { 'cg-editing-id': id, 'cg-first': 'Pat', 'cg-last': 'Carey' }); stub(w, 'openCgDetail', () => {}); w.saveCaregiver(); await wait();
  assert.deepStrictEqual(s.lines(), [['Caregiver added', 'caregiver:' + id], ['Caregiver profile updated', 'caregiver:' + id]]);
});

test('quick-create from a picker records the new caregiver or caseworker', async () => {
  for (const kind of ['caregiver', 'caseworker']) {
    const { w, s } = app(); let got;
    const fn = Object.keys(w).find((n) => typeof w[n] === 'function' && /qc-save/.test(String(w[n])));
    w[fn](kind, 'Kim Doe', (id) => { got = id; });
    w.document.getElementById('qc-save').click(); await wait();
    assert.deepStrictEqual(s.lines(), [[kind === 'caregiver' ? 'Caregiver added' : 'Caseworker added', kind + ':' + got]]);
  }
});

test('caseworker form: added, then updated', async () => {
  const { w, s } = app();
  const fn = Object.keys(w).find((n) => typeof w[n] === 'function' && /saveCaseworkerAPI\(cws\.find/.test(String(w[n])));
  set(w, { 'cw-editing-id': '', 'cw-first-name': 'Rae', 'cw-last-name': 'Voss' }); w[fn](); await wait();
  const id = w.getCaseworkers()[0].id;
  set(w, { 'cw-editing-id': id, 'cw-first-name': 'Rae', 'cw-last-name': 'Vossen' }); w[fn](); await wait();
  assert.deepStrictEqual(s.lines(), [['Caseworker added', 'caseworker:' + id], ['Caseworker profile updated', 'caseworker:' + id]]);
});

test('supervisors: added and updated are recorded; saving with no change is not; a conflict drops the line', async () => {
  let clash = false;
  const { w, s } = app((p) => (p === '/supervisors' && clash ? [409, { error: 'changed' }] : null));
  w.openSupervisorModal(); set(w, { 'sup-name': 'Sue Vis' }); w._saveSupervisorFromModal(''); await wait();
  const id = Object.keys(w.getSupervisors())[0], me = 'supervisor:' + id;
  assert.deepStrictEqual(s.lines(), [['Supervisor added', me]]);
  const save = async (phone) => { set(w, { 'supd-id': id, 'supd-name': 'Sue Vis', 'supd-phone': phone, 'supd-email': '' }); w.saveSupDetail(); await wait(); };
  await save(''); assert.strictEqual(s.lines().length, 1, 'nothing changed');
  await save('3135550100'); assert.deepStrictEqual(s.lines()[1], ['Supervisor profile updated', me]);
  clash = true; await save('3135550111');
  assert.strictEqual(s.lines().length, 2); assert.strictEqual(w._auditLines(me).length, 0);
});

test('a first invoice from the authorization goes on the client, and says when it was prorated', async () => {
  const { w, s } = app();
  w.saveClients({ c7: { _name: 'Ann Lee', clientName: 'Ann Lee', _dbId: 7, program: 'champs', clientStatus: 'active', startDate: '2026-11-10', invoices: [],
    authorization: { hours: 40, minutes: 30, effectiveDate: '11/10/2026', rate: '27', tasks: [] } } });
  w.eval("_activeKey='c7'; activeProfileName='Ann Lee';");
  w.createFirstInvoiceFromAuth(); s.opt.onExtra(); await wait(60);
  assert.deepStrictEqual(s.sent('/invoices')[0].audit, ['Invoice 11/2026 created from the authorization, prorated to 28:21']);
  assert.deepStrictEqual(s.lines().filter((l) => /Invoice/.test(l[0])), [['Invoice 11/2026 created from the authorization, prorated to 28:21', 7]]);
});

test('Generate Invoices, an imported caseworker and Email Worker record what they add', async () => {
  const { w, s } = app();
  const ann = { _name: 'Ann Lee', clientName: 'Ann Lee', _dbId: 7, program: 'champs', clientStatus: 'active', startDate: '2026-01-01', invoices: [],
    authorization: { hours: 40, minutes: 30, effectiveDate: '01/01/2026', rate: '27', tasks: [] } };
  w.saveClients({ c7: ann });
  w._doAutoGenerateInvoices([{ key: 'c7', name: 'Ann Lee' }], '11/2026'); await wait(80);
  assert.deepStrictEqual(s.sent('/invoices')[0].audit, ['Invoice 11/2026 created by Generate Invoices']);
  await w._applyDhsImport({ name: 'x.pdf' }, { hours: 10, minutes: 0, tasks: [], aswName: 'A Sawyer' }, { target: 'c7', add: true }); await wait();
  const cw = w.getCaseworkers().find((c) => c.name === 'A Sawyer');
  assert.ok(s.lines().some((l) => l[0] === 'Caseworker added from a DHS-1210 import' && l[1] === 'caseworker:' + cw.id), JSON.stringify(s.lines()));
  // Emailing an invoice that was never saved saves it first; that save is a creation too.
  assert.match(fs.readFileSync(path.join(__dirname, '..', 'app.js'), 'utf8'), /rSE\.invoices\.unshift\([^\n]+\n\s+_auditWithSave\('i:'\+\(rSE\._key\|\|ref\)\+'\|'\+bp,/);
});
