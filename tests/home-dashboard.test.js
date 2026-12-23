'use strict';
// Home dashboard counts: which clients land in which list, with MDHHS reassessments kept apart from
// carrier authorization end dates, and the client-list preset the cards open.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
loadApp().REASSESS_ON = true;   // off in the app for now; kept working for when it returns

const TODAY = '2026-12-16';

function seed(w) {
  resetStorage(w);
  const profiles = {
    'Ann Champs': { clientStatus: 'active', caregiverId: 'cg1', caseworkerId: 'cw1',
      authorization: { hours: '20', effectiveDate: '06/20/2026', reassessDate: '12/20/2026' } },
    'Bob Late': { clientStatus: 'active', caregiverId: 'cg1', worker: 'Legacy Worker',
      authorization: { hours: '10', effectiveDate: '04/01/2026', reassessDate: '10/01/2026' } },
    'Cal Carrier': { clientStatus: 'active', program: 'carrier', carrier: 'Humana', caregiverId: 'cg1', caseworkerId: 'cw1',
      carrierAuth: { startDate: '2026-07-01', endDate: '2027-01-05' } },
    'Dee Expired': { clientStatus: 'active', program: 'carrier', caseworkerId: 'cw1',
      carrierAuth: { startDate: '2026-01-01', endDate: '2026-12-01' } },
    'Eve NoAuth': { clientStatus: 'active', caregiverId: 'ghost' },
    'Fay Onboard': { clientStatus: 'inactive' },
    'Gus Lost': { clientStatus: 'lost' },
  };
  w.saveProfilesLS((profiles));
  w._store.setItem('lhca_caregivers', JSON.stringify({ cg1: { id: 'cg1', name: 'Pat Care' } }));
  w._store.setItem('lhca_caseworkers', JSON.stringify([{ id: 'cw1', name: 'Sam Worker' }]));
  w._store.setItem('lhca_todos', JSON.stringify([
    { id: 't1', text: 'Overdue thing', due: '2026-12-10', done: false },
    { id: 't2', text: 'Today thing', due: TODAY, done: false },
    { id: 't3', text: 'Done thing', due: '2026-12-01', done: true },
    { id: 't4', text: 'Later thing', due: '2026-12-30', done: false },
  ]));
  w._profilesCache = null;
  W = w;
}
// The lists hold store keys (7.11); compare by the names they stand for.
let W;
const names = (arr) => Array.from(arr).map((k) => W.clientNameOf(k)).sort().join('|');

test('dashboard: active/onboarding counts and the program split', () => {
  const w = loadApp(); seed(w);
  const d = w.dashboardData(TODAY);
  assert.strictEqual(names(d.active), 'Ann Champs|Bob Late|Cal Carrier|Dee Expired|Eve NoAuth');
  assert.strictEqual(d.champs, 3);
  assert.strictEqual(d.carrier, 2);
  assert.strictEqual(names(d.onboarding), 'Fay Onboard');
});

test('dashboard: MDHHS reassessment and carrier authorization are separate lists', () => {
  const w = loadApp(); seed(w);
  const d = w.dashboardData(TODAY);
  assert.strictEqual(names(d.reassessSoon), 'Ann Champs');
  assert.strictEqual(names(d.reassessOverdue), 'Bob Late');
  assert.strictEqual(names(d.authSoon), 'Cal Carrier');
  assert.strictEqual(names(d.authExpired), 'Dee Expired');
  assert.strictEqual(names(d.authMissing), 'Eve NoAuth');
  // Upcoming renewals: future dates only, soonest first.
  assert.strictEqual(d.renewals.map(r => r.name + ':' + r.kind).join('|'),
    'Ann Champs:Reassessment|Cal Carrier:Authorization ends');
});

test('dashboard: assignment gaps and tasks', () => {
  const w = loadApp(); seed(w);
  const d = w.dashboardData(TODAY);
  // A caregiver id that no longer exists counts as unassigned.
  assert.strictEqual(names(d.noCaregiver), 'Dee Expired|Eve NoAuth');
  // A legacy free-text worker counts as having a caseworker.
  assert.strictEqual(names(d.noCaseworker), 'Eve NoAuth');
  assert.strictEqual(d.tasksOverdue.map(t => t.id).join(), 't1');
  assert.strictEqual(d.tasksToday.map(t => t.id).join(), 't2');
});

test('dashboard renders, and a card opens the client list narrowed to its clients', () => {
  const w = loadApp(); seed(w);
  const d = w.document;
  d.body.insertAdjacentHTML('beforeend', '<div id="dashBody"></div><div id="clientPresetBar"></div>');
  w.renderDashboard();
  const html = d.getElementById('dashBody').innerHTML;
  assert.ok(html.includes('Reassessment overdue'));
  assert.ok(html.includes('Authorization expired'));
  assert.ok(html.includes('Overdue thing'), 'priorities list shows the overdue task');
  assert.ok(!html.includes('Done thing'));
  w.eval('_clientPreset=null');
  w.navClientsPreset('No caregiver', ['Dee Expired', 'Eve NoAuth']);
  assert.strictEqual(w.eval('_clientPreset.count'), 2);
  assert.strictEqual(w.eval('!!_clientPreset.keys["Eve NoAuth"] && !_clientPreset.keys["Ann Champs"]'), true);
  w.clearClientPreset();
  assert.strictEqual(w.eval('_clientPreset'), null);
  d.getElementById('dashBody').remove(); d.getElementById('clientPresetBar').remove();
});

test('recently viewed keeps ids only, newest first, no duplicates', () => {
  const w = loadApp(); seed(w);
  const key = w.getProfiles()['Ann Champs']._key;
  w._dashRemember('client', key);
  w._dashRemember('caregiver', 'cg1');
  w._dashRemember('client', key);
  const raw = JSON.parse(w.localStorage.getItem('lhca_recent'));
  assert.strictEqual(raw.length, 2);
  assert.strictEqual(raw[0].id, key);
  assert.ok(!/Ann/.test(w.localStorage.getItem('lhca_recent')), 'no client name in browser storage');
  const shown = w._dashRecent();
  assert.strictEqual(shown.map(r => r.kind + ':' + r.label).join('|'), 'Client:Ann Champs|Caregiver:Pat Care');
});
