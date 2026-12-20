'use strict';
// Birthday emails, app side: the "Don't send birthday email" boxes on the client and caregiver
// profiles round-trip to the API, and the dashboard lists who has a birthday coming up using the
// same rules as the backend job (active only, Feb 29 on Feb 28, says when no email would go out).
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

// loadApp() hands back ONE shared page, so stubs leak between tests. Keep the real ones and put
// them back each time.
const STUBBED = ['saveProfileSP', 'loadProfilesAPI', 'loadCaregiversAPI', 'loadCaseworkersAPI', 'loadSupervisorsAPI',
  'loadSettingsAPI', 'loadTasksAPI', 'loadSignaturesAPI', 'saveCaregiverAPI', 'renderSidebarClients',
  'renderClientGrid', 'updateStats', 'switchTab', 'navDetail', 'navCaregivers', 'openCgDetail'];
const REAL = (() => { const w = loadApp(); const r = {}; STUBBED.forEach((n) => { r[n] = w[n]; }); return r; })();
function fresh() {
  const w = loadApp(); resetStorage(w);
  STUBBED.forEach((n) => { w[n] = REAL[n]; });
  w.eval('_savesInFlight = 0;');
  return w;
}
const settle = async () => { for (let i = 0; i < 10; i++) await new Promise((r) => setTimeout(r, 0)); };
const plain = (v) => JSON.parse(JSON.stringify(v));
const ok = (body) => Promise.resolve({ ok: true, status: 200, json: () => Promise.resolve(body) });
function quiet(w) {
  w.showAlert = () => {}; w.showToast = () => {}; w.addAuditEntry = () => {}; w.logActivity = () => {};
  w.showConfirm = () => {}; w.aiTrack = () => {};
  if (!w.Element.prototype.scrollIntoView) w.Element.prototype.scrollIntoView = function () {};
}
function people(w, profiles, cgs) {
  w.localStorage.setItem('lhca_profiles', JSON.stringify(profiles || {}));
  w.localStorage.setItem('lhca_caregivers', JSON.stringify(cgs || {}));
  w._profilesCache = null;
}

test('upcoming birthdays: next 14 days, soonest first, active people only', () => {
  const w = fresh();
  people(w, {
    'Ann Today': { clientStatus: 'active', dob: '1950-12-19', clientEmail: 'ann@x.com' },
    'Bob Soon': { clientStatus: 'active', dob: '1960-12-25' },
    'Cal Far': { clientStatus: 'active', dob: '1960-01-20' },
    'Dee Gone': { clientStatus: 'lost', dob: '1960-12-20', clientEmail: 'd@x.com' },
    'Eve Optout': { clientStatus: 'active', dob: '1970-12-21', clientEmail: 'e@x.com', noBirthdayEmail: true },
  }, {
    g1: { name: 'Pat Care', status: 'active', dob: '1990-12-20', email: 'pat@x.com' },
    g2: { name: 'Old Care', status: 'inactive', dob: '1990-12-20', email: 'o@x.com' },
  });
  const b = w.upcomingBirthdays('2026-12-19', 14);
  assert.deepStrictEqual(plain(b.map((x) => x.name)), ['Ann Today', 'Pat Care', 'Eve Optout', 'Bob Soon']);
  assert.deepStrictEqual(plain(b.map((x) => x.days)), [0, 1, 2, 6]);
  assert.strictEqual(b[0].age, 76);
  assert.strictEqual(b[0].note, '', 'has an email and is not opted out');
  assert.strictEqual(b[1].kind, 'Caregiver');
  assert.strictEqual(b[2].note, 'Opted out');
  assert.strictEqual(b[3].note, 'No email on file');
});

test('upcoming birthdays: wraps into January and skips bad dates', () => {
  const w = fresh();
  people(w, {
    'Jan Baby': { dob: '1980-01-02', clientEmail: 'j@x.com' },
    'Bad Year': { dob: '19800-12-25' },
    'Future': { dob: '2030-12-25' },
    'Slashy': { dob: '12/25/1980' },
  });
  const b = w.upcomingBirthdays('2026-12-28', 14);
  assert.deepStrictEqual(plain(b.map((x) => [x.name, x.date, x.days])), [['Jan Baby', '2027-01-02', 5]]);
  // A typo'd future year (or 1800s) is not a birthday, even when the month/day is close.
  people(w, { 'Future': { dob: '2030-12-25' }, 'Ancient': { dob: '1850-12-25' }, 'Real': { dob: '1950-12-25' } });
  assert.deepStrictEqual(plain(w.upcomingBirthdays('2026-12-19', 14).map((x) => x.name)), ['Real']);
});

test('upcoming birthdays: Feb 29 shows on Feb 28 in a non-leap year', () => {
  const w = fresh();
  people(w, { 'Leap Day': { dob: '1988-02-29', clientEmail: 'l@x.com' } });
  assert.deepStrictEqual(plain(w.upcomingBirthdays('2027-02-20', 14).map((x) => x.date)), ['2027-02-28']);
  assert.deepStrictEqual(plain(w.upcomingBirthdays('2028-02-20', 14).map((x) => x.date)), ['2028-02-29']);
});

test('dashboard shows the birthdays panel, escaped', () => {
  const w = fresh(); quiet(w);
  const today = w._dashYmd(0);
  people(w, { '<b>Ann</b>': { clientStatus: 'active', dob: '1950' + today.slice(4), clientEmail: 'a@x.com' } });
  w.document.body.insertAdjacentHTML('beforeend', '<div id="dashBody"></div><div id="dashDate"></div>');
  w.renderDashboard();
  const panel = w.document.getElementById('dashBirthdays');
  assert.ok(panel, 'the panel is there');
  assert.match(panel.textContent, /<b>Ann<\/b>/, 'the name shows as text');
  assert.strictEqual(panel.querySelector('b b'), null, 'and is not parsed as markup');
  assert.match(panel.textContent, /Today/);
});

test('client: the opt-out box saves, sends no_birthday_email, and loads back', async () => {
  const w = fresh(); quiet(w);
  w.fetch = () => ok({});
  ['saveProfileSP', 'renderSidebarClients', 'renderClientGrid', 'updateStats', 'switchTab', 'navDetail']
    .forEach((f) => { w[f] = () => {}; });
  w.document.body.insertAdjacentHTML('beforeend', '<div id="infoGrid"></div><div id="detailName"></div>' +
    '<div id="detailMeta"></div><button id="saveInfoBtn"></button><div id="breadcrumb"></div>');
  w.saveProfilesLS({ 'Pat Client': { clientName: 'Pat Client', firstName: 'Pat', lastName: 'Client',
    clientStatus: 'active', startDate: '2026-01-05', invoices: [] } });
  w.activeProfileName = 'Pat Client';
  w.renderInfoPane();
  const box = w.document.getElementById('ei-no-bday');
  assert.ok(box && !box.checked, 'unchecked by default');
  box.checked = true;
  w.saveClientInfo();
  const saved = w.getProfiles()['Pat Client'];
  assert.strictEqual(saved.noBirthdayEmail, true);

  // An opt-out-only edit must still count as a change, or the POST is skipped.
  assert.notStrictEqual(w._clientSig({ ...saved, noBirthdayEmail: false }), w._clientSig(saved));

  let body = null;
  const real = fresh(); quiet(real);
  real.fetch = (url, opts) => {
    if (opts && opts.method === 'POST' && /homecare-clients$/.test(url)) body = JSON.parse(opts.body);
    return ok({ id: 7, row_version: '00000000000007D1' });
  };
  real.saveProfilesLS({ 'Pat Client': saved });
  await real.saveProfileSP('Pat Client', saved, true);
  assert.ok(body, 'the POST ran');
  assert.strictEqual(body.no_birthday_email, 1);

  // Load: the API row maps back to the checkbox value.
  await settle();
  const l = fresh(); quiet(l);
  l.loadCaregiversAPI = () => {}; l.loadCaseworkersAPI = () => {}; l.loadSupervisorsAPI = () => {};
  l.loadSettingsAPI = () => {}; l.loadTasksAPI = () => {}; l.loadSignaturesAPI = () => {};
  l.eval('_savesInFlight = 0;');
  l.fetch = () => ok([{ id: 7, client_name: 'Pat Client', client_status: 'active', no_birthday_email: true, invoices: [] }]);
  await l.loadProfilesAPI();
  for (let i = 0; i < 5; i++) await new Promise((r) => setTimeout(r, 0));
  assert.strictEqual(l.getProfiles()['Pat Client'].noBirthdayEmail, true);
});

test('caregiver: the opt-out box saves, sends no_birthday_email, and loads back', async () => {
  const w = fresh(); quiet(w);
  w.document.body.insertAdjacentHTML('beforeend', '<div id="cgInfoContent"></div><span id="cgDetailName"></span>' +
    '<span id="cgDetailMeta"></span>');
  w.saveCaregiversLS({ cg1: { id: 'cg1', name: 'Casey Giver', firstName: 'Casey', lastName: 'Giver', status: 'active' } });
  w.activeCgId = 'cg1';
  let sent = null;
  w.saveCaregiverAPI = (id, cg) => { sent = JSON.parse(JSON.stringify(cg)); return Promise.resolve({}); };
  w.renderCgInfoPane();
  const box = w.document.getElementById('cgi-no-bday');
  assert.ok(box && !box.checked);
  box.checked = true;
  w.saveCgInfoPane();
  assert.strictEqual(sent && sent.noBirthdayEmail, true);

  const a = fresh(); quiet(a);
  let body = null;
  a.fetch = (url, opts) => { if (opts && opts.method === 'POST') body = JSON.parse(opts.body); return ok({ id: 'cg1' }); };
  await a.saveCaregiverAPI('cg1', sent, true);
  assert.strictEqual(body.no_birthday_email, 1);

  await settle();
  const l = fresh(); quiet(l);
  l.eval('_savesInFlight = 0;');
  l.fetch = () => ok([{ id: 'cg1', name: 'Casey Giver', status: 'active', no_birthday_email: true }]);
  await l.loadCaregiversAPI();
  for (let i = 0; i < 5; i++) await new Promise((r) => setTimeout(r, 0));
  assert.strictEqual(l.getCaregivers().cg1.noBirthdayEmail, true);
});

test('a caregiver birthday row opens the Caregivers page, not a profile hidden behind the dashboard', async () => {
  const w = fresh(); quiet(w);
  const calls = [];
  w.navCaregivers = () => calls.push('nav'); w.openCgDetail = (id) => calls.push('open:' + id);
  w.dashOpenCaregiver('g1');
  await new Promise((r) => setTimeout(r, 120));
  assert.deepStrictEqual(plain(calls), ['nav', 'open:g1']);
});
