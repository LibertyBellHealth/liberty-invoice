'use strict';
// Release 5.3: business data lives only in the page's memory; the server is the real copy.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const BIZ = ['lhca_profiles', 'lhca_clients', 'lhca_client_notes', 'lhca_note_drafts', 'lhca_caregivers', 'lhca_caseworkers', 'lhca_supervisors', 'lhca_signatures',
  'lhca_todos', 'lhca_id_map', 'lhca_activity', 'lhca_audit', 'lhca_email_audit', 'lhca_autogen_undo'];

test('saving and logging business data never writes it to browser storage', () => {
  const w = loadApp(); resetStorage(w);
  const written = [];
  const real = w.Storage.prototype.setItem;
  w.Storage.prototype.setItem = function (k, v) { written.push(k); return real.call(this, k, v); };
  try {
    w.saveProfilesLS({ 'Jane Doe': { clientName: 'Jane Doe', invoices: [] } });
    w.saveCaregiversLS({ cg1: { name: 'Casey Giver' } });
    w.saveCaseworkersLS([{ id: 'cw1', name: 'Case Worker' }]);
    w.saveSupervisorsLS({ s1: { name: 'Sup' } });
    w.saveSigsLS([{ id: 'x', data: 'data:image/png;base64,AA==' }]);
    w.saveTodos([{ id: 't1', text: 'call Jane' }]);
    w.logActivity('test', 'Jane Doe saved');
  } finally { w.Storage.prototype.setItem = real; }
  const leaked = written.filter(k => /^lhca_/.test(k) && w.BIZ_KEY.test(k));
  assert.deepStrictEqual(leaked, [], 'business data reached browser storage');
  assert.ok(Object.keys(w.localStorage).every(k => !w.BIZ_KEY.test(k)));
  assert.strictEqual(w.getProfiles()['Jane Doe'].clientName, 'Jane Doe', 'and it is still readable from memory');
  assert.strictEqual(w.getCaseworkers()[0].name, 'Case Worker');
});

test('every business key is covered by the memory store', () => {
  const w = loadApp();
  BIZ.concat(['lhca_sig', 'lhca_draft_Jane Doe']).forEach(k => assert.ok(w.BIZ_KEY.test(k), k));
  ['lhca_state_rate', 'lhca_client_col_widths', 'lhca_pdf_mode', 'lhca_recent'].forEach(k => assert.ok(!w.BIZ_KEY.test(k), k));
});

test('a copy left in browser storage by an older version is removed when the app loads', () => {
  const src = require('fs').readFileSync(require('path').join(__dirname, '..', 'app.js'), 'utf8');
  const { JSDOM } = require('jsdom');
  const dom = new JSDOM('<!doctype html><body></body>', { runScripts: 'outside-only', url: 'http://localhost/' });
  dom.window.localStorage.setItem('lhca_profiles', '{"Old Copy":{}}');
  dom.window.localStorage.setItem('lhca_client_col_widths', '[1]');
  try { dom.window.eval(src); } catch (e) { /* the page needs more DOM than this; the cleanup runs first */ }
  assert.strictEqual(dom.window.localStorage.getItem('lhca_profiles'), null);
  assert.strictEqual(dom.window.localStorage.getItem('lhca_client_col_widths'), '[1]', 'preferences stay');
});

test('sign-out and idle timeout clear the memory store', () => {
  const w = loadApp(); resetStorage(w);
  w.saveProfilesLS({ 'Jane Doe': { clientName: 'Jane Doe' } });
  w.saveTodos([{ id: 't1' }]);
  w.clearPHIFromStorage();
  assert.deepStrictEqual(Array.from(w._store.keys()), []);
  assert.strictEqual(Object.keys(w.getProfiles()).length, 0);
});

test('the default day pattern is sent with the client, loaded back, and counts as a change', () => {
  const w = loadApp(); resetStorage(w);
  const grid = { r0: [true, false], r1: [false, true] };
  assert.deepStrictEqual(JSON.parse(JSON.stringify(w._clientBody('Ann Lee', { tasks: grid }).day_pattern)), grid);
  assert.strictEqual(w._clientBody('Ann Lee', {}).day_pattern, null);
  assert.notStrictEqual(w._clientSig({ tasks: grid }), w._clientSig({ tasks: { r0: [false, false] } }),
    'a changed pattern must be saved');
  const src = require('fs').readFileSync(require('path').join(__dirname, '..', 'app.js'), 'utf8');
  assert.match(src, /tasks: _parseAuth\(c\.day_pattern\)/, 'the load reads the pattern back from the server');
});
