'use strict';
// Release 10.1: one billed time, one first-month rule, approvals kept by month, and no sending past a real error.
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
  return { w, s };
}
const issues = (w, prof, data) => plain(w.validateInvoiceForSend('Ann', prof, { billingPeriod: '12/2026', status: 'draft', data }, CW));
const DEC16 = () => auth(31, '12/16/2026');

// ── one billed time ─────────────────────────────────────────────
test('editing 31 hours to 16 changes the hours and amount Billing shows, with no page 2', () => {
  const { w } = app(); stub(w, 'stateRate', () => '27.00');
  const inv = { data: time('16', { grandHH: '31', grandMM: '00' }) };
  assert.strictEqual(w._billHM(w._billHours(inv)), '16:00');
  assert.strictEqual(w._billAmount(inv), '$432.00');
  inv.data = time('16', { hasComplex: true, cplxHH: '4', cplxMM: '30', grandHH: '20', grandMM: '30' });
  assert.strictEqual(w._billAmount(inv), '$553.50');
  assert.strictEqual(w._billedMins({ hasComplex: true, svcHH: '16', cplxHH: '4' }), 1200);
  assert.strictEqual(w._billedMins({ hasComplex: true, svcHH: '16', cplxHH: '4', grandHH: '19' }), 1140, 'what the form prints');
  assert.strictEqual(w._billedMins({ grandHH: '31' }), null);
});
test('a hidden left-over total does not hold an invoice that was corrected below the approval', () => {
  const { w } = app();
  assert.deepStrictEqual(issues(w, client(auth(20, '12/01/2026')), time('16', { grandHH: '31', grandMM: '00' })), []);
  assert.match(issues(w, client(auth(20, '12/01/2026')), time('21', { grandHH: '16' })).join(), /21:00\) exceeds the authorized 20:00/);
});
test('complex care: the printed totals must add up, and the pages together may not exceed the approval', () => {
  const { w } = app(), p = client(auth(20, '12/01/2026'));
  const cx = (x) => time('16', Object.assign({ hasComplex: true, cplxHH: '4', cplxMM: '00', grandHH: '20', grandMM: '00', tasks: { svc: [[true]], cplx: [[true]] } }, x));
  assert.deepStrictEqual(issues(w, p, cx()), []);
  assert.deepStrictEqual(issues(w, p, cx({ p1HH: '16', p1MM: '00' })), []);
  assert.match(issues(w, p, cx({ grandHH: '19' })).join(), /is 19:00, but the two pages add up to 20:00/);
  assert.match(issues(w, p, cx({ p1HH: '15' })).join(), /Previous Page” is 15:00, but page 1 says 16:00/);
  assert.match(issues(w, p, cx({ cplxHH: '9', grandHH: '20' })).join(), /25:00\) exceeds/);
  assert.match(issues(w, p, cx({ hasComplex: false })).join(), /“Include Page 2” is off/);
});

// ── approved hours are required ─────────────────────────────────
test('missing or zero approved hours hold the invoice; minutes alone are an approval', () => {
  const { w } = app();
  for (const a of [auth(null, '12/01/2026'), auth(0, '12/01/2026'), auth('', '12/01/2026')])
    assert.match(issues(w, client(a), time('16')).join(), /no approved hours/);
  assert.match(issues(w, client(auth(0, '12/01/2026', { minutes: 30 })), time('16')).join(), /exceeds the authorized 0:30/);
  assert.deepStrictEqual(issues(w, client(auth(31, '12/01/2026')), time('16')), []);
  assert.strictEqual(w.hasAuthorization(client(auth(null, '12/01/2026'))), true, 'still enough to be Active');
});

// ── approvals by month ──────────────────────────────────────────
const importing = async (w, res) => w._applyDhsImport({ name: 'f.pdf' }, Object.assign({ tasks: [], minutes: 0 }, res), {});
const covers = (w, s, m) => { const a = w.authForPeriod(s.ann(), m); return a && a.hours; };
test('re-importing December after January keeps January, and corrects December', async () => {
  const { w, s } = app(client(null)); stub(w, '_whenSaved', async () => {});
  await importing(w, { hours: 20, effectiveDate: '12/01/2026' });
  await importing(w, { hours: 40, effectiveDate: '01/01/2027', reassessDate: '07/01/2027' });
  await importing(w, { hours: 22, effectiveDate: '12/01/2026', reassessDate: '06/01/2027' });
  assert.deepStrictEqual([covers(w, s, '11/2026'), covers(w, s, '12/2026'), covers(w, s, '01/2027')], [null, 22, 40]);
  assert.strictEqual(s.ann().authorization.reassessDate, '07/01/2027');
  assert.strictEqual(s.ann().authorization.prior.length, 1);
});
test('three renewals entered newest first each cover their own months', async () => {
  const { w, s } = app(client(null)); stub(w, '_whenSaved', async () => {});
  for (const [h, d] of [[40, '01/01/2027'], [30, '12/01/2026'], [20, '06/01/2026']]) await importing(w, { hours: h, effectiveDate: d });
  assert.deepStrictEqual(['06/2026', '11/2026', '12/2026', '03/2027'].map((m) => covers(w, s, m)), [20, 20, 30, 40]);
});
test('an older form with no readable hours changes nothing', async () => {
  const { w, s } = app(client(auth(40, '01/01/2027')));
  const before = plain(s.ann()); await importing(w, { hours: null, effectiveDate: '12/01/2026' });
  assert.deepStrictEqual(plain(s.ann()), before); assert.strictEqual(s.saves.length, 0); assert.match(s.alerts.join(), /Nothing was saved/);
});
test('the import review says an older form will not replace the current approval', () => {
  const { w } = app(client(auth(40, '01/01/2027', { prior: [auth(20, '12/01/2026')] })));
  const show = (d) => { w.showDhsReview({ name: 'f.pdf' }, { hours: 22, minutes: 0, effectiveDate: d, tasks: [], aswName: 'New Person' }); const m = w.document.getElementById('dhsReviewModal'); const o = [m.textContent, w.document.getElementById('dhs-add-cw').checked]; m.remove(); return o; };
  const [text, add] = show('12/01/2026');
  assert.match(text, /older than the approval on file \(Jan 1, 2027, 40:00 a month\).*replacing the 20:00/); assert.strictEqual(add, false);
  const [later, add2] = show('06/01/2027'); assert.doesNotMatch(later, /older than/); assert.strictEqual(add2, true);
});

// ── the first month ─────────────────────────────────────────────
const elig = (w) => plain(w.findClientsEligibleForAutoGen('12/2026')).map((e) => !!e.partialMonth);
test('a mid-month approval or start is held for the owner; a renewal is not', () => {
  const cases = [
    ['import default start', client(DEC16()), true],
    ['no start date', client(DEC16(), { startDate: '' }), true],
    ['start mid-month, approval on the 1st', client(auth(31, '12/01/2026'), { startDate: '2026-12-16' }), true],
    ['both on the 1st', client(auth(31, '12/01/2026')), false],
    ['in service since an earlier month', client(DEC16(), { startDate: '2025-01-01' }), false],
    ['an earlier approval', client(auth(31, '12/16/2026', { prior: [auth(20, '06/01/2026')] })), false],
    ['an earlier invoice', client(DEC16(), { startDate: '', invoices: [{ billingPeriod: '11/2026', status: 'paid' }] }), false],
    ['approved mid-November, billing December', client(auth(31, '11/16/2026'), { startDate: '' }), false],
    ['January renewal already in', client(auth(40, '01/01/2027', { prior: [DEC16()] })), true],
  ];
  for (const [name, p, want] of cases) assert.deepStrictEqual(elig(app(p).w), [want], name);
});
test('a client who became partial after the list was made is not generated in full', () => {
  const { w, s } = app(client(DEC16()));
  w._doAutoGenerateInvoices([{ key: w._clientRef('Ann'), name: 'Ann' }], '12/2026');
  assert.strictEqual(s.ann().invoices.length, 0);
});
const made = (s) => s.ann().invoices[0].data;
test('every route asks, and prorating marks no day before the first', async () => {
  for (const x of [{}, { startDate: '2026-12-16', authorization: auth(31, '12/01/2026') }]) {
    const { w, s } = app(client(DEC16(), x));
    w.createFirstInvoiceFromAuth();
    assert.strictEqual(s.ann().invoices.length, 0); assert.match(s.confirms[0], /12\/2026, is partial: .* on day 16/);
    s.opt.onExtra(); await tick();
    assert.strictEqual(made(s).svcHH, '16');
    const days = made(s).tasks.svc.map((r, i) => (r.some(Boolean) ? i + 1 : 0)).filter(Boolean);
    assert.deepStrictEqual([days[0], days.length], [16, 16]);
  }
  const { w, s } = app(client(DEC16())); w.createFirstInvoiceFromAuth(); s.ok(); await tick();
  assert.strictEqual(made(s).svcHH, '31');
});
test('Review first month opens the month Billing is on, not the renewal\'s', async () => {
  const jan = { billingPeriod: '01/2027', status: 'draft', data: {} };
  const { w, s } = app(client(auth(40, '01/01/2027', { prior: [DEC16()] }), { invoices: [jan] }));
  stub(w, 'navDetail', (k) => w._setActiveClient(k));
  w.billingReviewFirstMonth(w._clientRef('Ann'), '12/2026');
  assert.match(s.confirms[0], /12\/2026.*Prorated: 16:00.*Full month: 31:00/s);
  s.opt.onExtra(); await tick();
  assert.deepStrictEqual(plain(s.ann().invoices.map((i) => i.billingPeriod)).sort(), ['01/2027', '12/2026']); assert.strictEqual(made(s).svcHH, '16');
});
test('unsaved edits that keep another client open make no invoice', () => {
  const { w, s } = app(client(DEC16())); stub(w, 'navDetail', () => {}); stub(w, '_isCurClient', () => false);
  w.billingReviewFirstMonth('x', '12/2026'); assert.strictEqual(s.confirms.length, 0);
});
test('the first invoice is for the month service starts, when that is after the approval', () => {
  const { w } = app();
  assert.strictEqual(w._firstInvoicePeriod(client(auth(31, '12/01/2026'), { startDate: '2027-01-10' })), '01/2027');
  assert.strictEqual(w._firstInvoicePeriod(client(auth(31, '12/01/2026'), { startDate: '2026-02-10' })), '12/2026');
});

// ── sending one invoice ─────────────────────────────────────────
function sending(prof, form, cw) {
  const { w, s } = app(prof); if (cw) w.saveCaseworkersLS([Object.assign({}, CW, cw)]);
  ['clientName', 'billingPeriod', 'worker'].forEach((i) => { if (!w.document.getElementById(i)) w.document.body.insertAdjacentHTML('beforeend', `<input id="${i}">`); });
  w.document.getElementById('clientName').value = 'Ann'; w.document.getElementById('billingPeriod').value = '12/2026';
  stub(w, 'captureFullInvoice', () => plain(form)); s.pastChecks = 0;
  stub(w, '_confirmInvoiceTo', async () => { s.pastChecks++; return false; });
  return { w, s };
}
const ok = () => client(auth(20, '12/01/2026'));
test('a wrong recipient, ID, approval or total cannot be sent past; there is no Send Anyway', async () => {
  const cases = [
    [client(auth(20, '12/01/2026'), { medicaidId: '2' }), time('16'), null, /Medicaid ID/],
    [ok(), time('21'), null, /exceeds the authorized/],
    [client(null), time('16'), null, /No DHS-1210/],
    [client(auth(0, '12/01/2026')), time('16'), null, /no approved hours/],
    [client(auth(20, '01/01/2027')), time('16'), null, /No approval on file covers/],
    [ok(), time('16'), { org: 'Molina' }, /must not be emailed to a carrier/],
    [ok(), time(''), null, /Total Time/],
  ];
  for (const [p, form, cw, want] of cases) {
    const { w, s } = sending(p, form, cw); await w.sendEmail();
    assert.match(s.alerts.join(), want); assert.match(s.alerts[0], /^Nothing was sent/);
    assert.deepStrictEqual([s.confirms.length, s.pastChecks], [0, 0], String(want));
  }
});
test('a clean invoice goes through, and a missing agency or an old rate only asks', async () => {
  let a = sending(ok(), time('16')); await a.w.sendEmail(); assert.deepStrictEqual([a.s.alerts, a.s.pastChecks], [[], 1]);
  for (const [form, cw] of [[time('16'), { agency: '' }], [time('16', { hourlyRate: '26.00' }), null]]) {
    a = sending(ok(), form, cw); const p = a.w.sendEmail(); await tick();
    assert.match(a.s.confirms.join(), /Send anyway/); a.s.ok(); await p; assert.strictEqual(a.s.pastChecks, 1);
  }
});
test('a Submitted invoice can be sent again for the same time after its approval was replaced, not for more', async () => {
  const p = () => client(auth(10, '12/01/2026'), { invoices: [{ billingPeriod: '12/2026', status: 'submitted', data: time('16') }] });
  let a = sending(p(), time('16')); const q = a.w.sendEmail(); await tick(); a.s.ok(); await q; assert.strictEqual(a.s.pastChecks, 1);
  a = sending(p(), time('17')); await a.w.sendEmail(); assert.match(a.s.alerts.join(), /exceeds/); assert.strictEqual(a.s.pastChecks, 0);
  a = sending(p(), time('16'), { org: 'Molina' }); await a.w.sendEmail(); assert.strictEqual(a.s.pastChecks, 0);
});

// ── the state rate ──────────────────────────────────────────────
const settings = (status, body) => async (u) => { if (/settings$/.test(u)) return { ok: status < 400, status, json: async () => body }; throw new Error('offline'); };
test('one invoice is checked against the server\'s rate, and not sent when that cannot be read', async () => {
  const run = async (f) => { const a = sending(ok(), time('16', { hourlyRate: '27.00' })); a.w.localStorage.setItem('lhca_state_rate', '27.00'); stub(a.w, 'fetch', f); stub(a.w, '_confirmStateRate', a.w._realConfirmStateRate); const p = a.w.sendEmail(); await tick(); return Object.assign(a, { p }); };
  let a = await run(settings(200, { state_rate: '28.50' }));
  assert.match(a.s.confirms.join(), /bills \$27\.00\/hr, but the rate in Settings is \$28\.5/); a.s.opt.onCancel(); await a.p;
  for (const f of [settings(500, {}), async () => { throw new Error('offline'); }]) { a = await run(f); await a.p; assert.match(a.s.alerts.join(), /state rate in Settings could not be checked/); assert.strictEqual(a.s.pastChecks, 0); }
  a = await run(settings(200, { state_rate: '27' })); await a.p; assert.strictEqual(a.s.pastChecks, 1);
});
test('a second click while the rate is being checked starts nothing', async () => {
  const { w, s } = sending(ok(), time('16')); let go; stub(w, '_confirmStateRate', () => new Promise((r) => { go = r; }));
  const p = w.sendEmail(); await w.sendEmail(); go(true); await p; assert.strictEqual(s.pastChecks, 1);
});
test('another client opened while the rate is being checked: nothing is sent', async () => {
  const { w, s } = sending(ok(), time('16')); let go; stub(w, '_confirmStateRate', () => new Promise((r) => { go = r; }));
  const p = w.sendEmail(); w.activeProfileName = 'Bob'; go(true); await p; assert.strictEqual(s.pastChecks, 0); assert.match(s.alerts.join(), /open client changed/);
});
test('the monthly send stops when the settings did not load', async () => {
  const { w } = app();
  stub(w, 'loadProfilesAPI', async () => { w.eval('_profilesLoadOk++'); }); stub(w, 'loadCaseworkersAPI', async () => { w.eval('_cwLoadOk++'); }); stub(w, 'loadSupervisorsAPI', async () => { w.eval('_loadOk.supervisors++'); });
  stub(w, 'fetch', settings(500, {})); assert.strictEqual(await w._realRefreshBillingData(), false);
  stub(w, 'fetch', settings(200, { state_rate: '28.50' })); assert.strictEqual(await w._realRefreshBillingData(), true); assert.strictEqual(w.stateRate(), '28.50');
});
