'use strict';
// Supervisor profiles: tabbed page like caseworkers, clients via their caseworkers, notes that save
// and survive a reload, documents under clientType=supervisor, nothing written onto the wrong record.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
const fs = require('fs');
const path = require('path');

// The real Caseworkers page markup, so the tests drive the shipped ids and tab structure.
const HTML = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
const CW_PAGE = HTML.slice(HTML.indexOf('<div class="page" id="page-caseworkers">'), HTML.indexOf('<!-- FORMS PAGE -->'));

const tick = () => new Promise((r) => setTimeout(r, 0));
const settle = async () => { for (let i = 0; i < 8; i++) await tick(); };
const ok = (body) => Promise.resolve({ ok: true, status: 200, json: () => Promise.resolve(body) });

function app() {
  const w = loadApp();
  resetStorage(w);
  const old = w.document.getElementById('page-caseworkers'); if (old) old.remove();
  if (!w.document.getElementById('page-tasks')) w.document.body.insertAdjacentHTML('beforeend', '<div class="page" id="page-tasks"></div>');
  w.document.body.insertAdjacentHTML('beforeend', CW_PAGE);
  w.eval('_savesInFlight = 0; activeSupId = null; activeCwId = null; supUnsavedChanges = false;');
  w._showSaveStatus = () => {};
  w.showConfirm = () => {};
  w.saveSupervisorsLS({ S1: { id: 'S1', name: 'Sally Super', phone: '5551234567', email: 's@mi.gov', _rowVersion: 'AABBCCDDEEFF0011' },
                        S2: { id: 'S2', name: 'Other Boss' } });
  w.saveCaseworkersLS([
    { id: 'C1', name: 'Carl Case', agency: 'Wayne DHS', supervisor_id: 'S1' },
    { id: 'C2', name: 'Cara Work', agency: 'Oakland DHS', supervisor_id: 'S1' },
    { id: 'C3', name: 'Not Hers', supervisor_id: 'S2' },
  ]);
  w.saveProfilesLS({
    'Ann Client': { clientName: 'Ann Client', caseworkerId: 'C1', invoices: [] },
    'Bob Legacy': { clientName: 'Bob Legacy', worker: 'Cara Work', invoices: [] },   // name-only link
    'Zed Elsewhere': { clientName: 'Zed Elsewhere', caseworkerId: 'C3', invoices: [] },
  });
  return w;
}
const $ = (w, id) => w.document.getElementById(id);
const shown = (w, id) => $(w, id).style.display !== 'none';

test('opening a supervisor shows the tabbed profile with their caseworkers and clients', () => {
  const w = app();
  w.fetch = () => ok([]);
  w.openSupDetail('S1');
  assert.ok(shown(w, 'supDetailView'));
  assert.ok(!shown(w, 'cwGridView'), 'the list is hidden while the profile is open');
  assert.strictEqual($(w, 'supDetailName').textContent, 'Sally Super');
  assert.match($(w, 'supDetailMeta').textContent, /2 caseworkers/);
  const ov = $(w, 'suppane-overview').textContent;
  assert.match(ov, /Carl Case/); assert.match(ov, /Cara Work/); assert.doesNotMatch(ov, /Not Hers/);
  assert.match(ov, /2 \(through their caseworkers\)/);
  w.switchSupTab('clients');
  const cl = $(w, 'supClientsContent').textContent;
  assert.match(cl, /Ann Client/); assert.match(cl, /Bob Legacy/); assert.doesNotMatch(cl, /Zed Elsewhere/);
});

test('opening a supervisor from another page switches to the Caseworkers page', () => {
  const w = app();
  w.fetch = () => ok([]);
  w.showPage('tasks');
  w.openSupDetail('S1');
  assert.ok($(w, 'page-caseworkers').classList.contains('active'));
});

test('a supervisor note saves to that supervisor and survives a reload', async () => {
  const w = app();
  const posts = [];
  w.fetch = (url, opt) => { if (opt && opt.method === 'POST') posts.push(JSON.parse(opt.body));
    return ok(/\/supervisors$/.test(String(url)) && !(opt && opt.method) ? [] : { row_version: 'AABBCCDDEEFF0022' }); };
  w.openSupDetail('S1'); w.switchSupTab('notes');
  const ta = $(w, 'supNotesArea');
  ta.value = 'Prefers email'; ta.dispatchEvent(new w.Event('input'));
  assert.strictEqual(w.getSupervisors().S1.notes, 'Prefers email', 'kept locally at once');
  w._flushPendingNoteSaves(); await settle();
  const p = posts.find((b) => b.id === 'S1');
  assert.ok(p, 'saved to the backend');
  assert.strictEqual(p.notes, 'Prefers email');
  assert.strictEqual(p.expected_version, 'AABBCCDDEEFF0011', 'with the version guard');
  assert.ok(!w.getSupervisors().S2.notes, 'not on another supervisor');
  // reload from the server keeps notes
  w.fetch = () => ok([{ id: 'S1', name: 'Sally Super', notes: 'Prefers email', row_version_hex: 'AABBCCDDEEFF0022' }]);
  await w.loadSupervisorsAPI(); await settle();
  assert.strictEqual(w.getSupervisors().S1.notes, 'Prefers email');
});

test('a note typed then a switch to another supervisor saves to the first one', async () => {
  const w = app();
  const posts = [];
  w.fetch = (url, opt) => { if (opt && opt.method === 'POST') posts.push(JSON.parse(opt.body)); return ok({ row_version: 'AABBCCDDEEFF0099' }); };
  w.openSupDetail('S1'); w.switchSupTab('notes');
  const ta = $(w, 'supNotesArea'); ta.value = 'For Sally'; ta.dispatchEvent(new w.Event('input'));
  w.openSupDetail('S2');
  w._flushPendingNoteSaves(); await settle();
  assert.deepStrictEqual(posts.map((b) => b.id + ':' + b.notes), ['S1:For Sally']);
  assert.ok(!w.getSupervisors().S2.notes);
});

test('documents load for clientType=supervisor; a late reply for another supervisor is dropped', async () => {
  const w = app();
  let release; const urls = [];
  w.fetch = (url) => { urls.push(String(url));
    return /documents/.test(String(url)) ? new Promise((r) => { release = () => r({ ok: true, status: 200, json: () => Promise.resolve([{ name: 'Other/letter.pdf' }]) }); }) : ok([]); };
  w.openSupDetail('S1'); w.switchSupTab('docs');
  assert.ok(urls.some((u) => /documents\?clientType=supervisor&clientId=S1$/.test(u)), urls.join(' | '));
  w.openSupDetail('S2');
  release(); await settle();
  assert.doesNotMatch($(w, 'supDocsContent').textContent, /letter\.pdf/);
});

test('documents for the open supervisor are shown', async () => {
  const w = app();
  w.fetch = (url) => ok(/documents/.test(String(url)) ? [{ name: 'Other/letter.pdf', size: 10 }] : []);
  w.openSupDetail('S1'); w.switchSupTab('docs');
  await settle();
  assert.match($(w, 'supDocsContent').textContent, /letter/);
});

test('unsaved Profile edits ask before leaving the tab', () => {
  const w = app();
  w.fetch = () => ok([]);
  let asked = 0; w.showConfirm = () => { asked++; };
  w.openSupDetail('S1'); w.switchSupTab('info');
  $(w, 'supd-phone').value = '5559999999';
  $(w, 'supd-phone').dispatchEvent(new w.Event('input', { bubbles: true }));
  w.switchSupTab('overview');
  assert.strictEqual(asked, 1);
  assert.ok($(w, 'suppane-info').classList.contains('active'), 'stays on Profile until confirmed');
});

test('saving the Profile keeps the version guard and the note', async () => {
  const w = app();
  const posts = [];
  w.fetch = (url, opt) => { if (opt && opt.method === 'POST') posts.push(JSON.parse(opt.body)); return ok({ row_version: 'AABBCCDDEEFF0033' }); };
  const m = w.getSupervisors(); m.S1.notes = 'Keep me'; w.saveSupervisorsLS(m);
  w.openSupDetail('S1'); w.switchSupTab('info');
  $(w, 'supd-name').value = 'Sally Q. Super';
  w.saveSupDetail(); await settle();
  assert.strictEqual(posts[0].name, 'Sally Q. Super');
  assert.strictEqual(posts[0].notes, 'Keep me');
  assert.strictEqual(posts[0].expected_version, 'AABBCCDDEEFF0011');
  assert.strictEqual($(w, 'supDetailName').textContent, 'Sally Q. Super');
});

test('leaving the profile returns to the Supervisors list', () => {
  const w = app();
  w.fetch = () => ok([]);
  w.openSupDetail('S1');
  w.backToSupList();
  assert.ok(!shown(w, 'supDetailView'));
  assert.ok(shown(w, 'cwGridView'));
  assert.ok(shown(w, 'cwViewSupervisors'));
  w.openSupDetail('S1'); w.openCwDetail('C1');
  assert.ok(!shown(w, 'supDetailView'), 'opening a caseworker closes the supervisor profile');
  assert.ok(shown(w, 'cwDetailView'));
});
