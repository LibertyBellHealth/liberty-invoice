'use strict';
// Before December billing: an invoice goes to the caseworker it names, with every page and hour it bills,
// for a month the client was served, under the client's own Medicaid ID.
const { test, after } = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const path = require('path');
const { loadApp, resetStorage, serverSaved } = require('./harness');
const { jsPDF } = require('jspdf');

const PAGE = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8')
  .replace(/^[\s\S]*<body[^>]*>/, '').replace(/<script[\s\S]*?<\/script>/g, '');
const DEC = '12/2026', NOV = '11/2026';
const tick = () => new Promise((r) => setTimeout(r, 10));
const plain = (o) => JSON.parse(JSON.stringify(o));
const OLD = { id: 'cw1', name: 'Old Worker', email: 'old@example.com', agency: '50-MACOMB', org: 'MDHHS' };
const NEW = { id: 'cw2', name: 'New Worker', email: 'new@example.com', agency: '63-OAKLAND', org: 'MDHHS' };
const auth = (h, d) => ({ hours: h, minutes: 0, effectiveDate: d || '05/01/2026', tasks: [{ task: 'Bathing', freq: '7 days per week' }] });
const inv = (p, d) => ({ billingPeriod: p, status: 'draft', dbId: 1, savedAt: '12/1/2026, 9:00:00 AM', data: Object.assign({
  clientName: 'Pat Doe', medicaidId: '1111', billingPeriod: p, worker: 'Old Worker', billTo: '50-MACOMB', svcHH: '20', svcMM: '00',
  hourlyRate: '27.00', sigId: 's1', dateSubmitted: '12/31/2026', sigDate1: '12/31/2026', tasks: { svc: [[true]], cplx: [] } }, d) });
const real = {};
after(() => loadApp().close());
function app(client, cws) {
  const w = loadApp(); Object.keys(real).forEach((n) => { w[n] = real[n]; }); resetStorage(w);
  w.document.body.innerHTML = PAGE;
  const s = { alerts: [], asks: [], saves: 0, pdfs: 0 };
  s.stub = (n, f) => { if (!(n in real)) real[n] = w[n]; w[n] = f; };
  ['renderOverviewPane', 'updateStats', 'renderSidebarClients', 'renderClientTable', 'revalidate', '_auditClientRef', 'addAuditEntry', 'renderUndoBanner',
    'previewMonthlyInvoices', '_syncReassessTask', 'logActivity', 'showToast', '_auditWithSave', 'renderAuthPane', 'closeMonthlyInvModal'].forEach((n) => s.stub(n, () => {}));
  s.stub('_blankBoxes', w._realBlankBoxes); s.stub('_hoursNoTasks', w._realHoursNoTasks);
  s.stub('isInvoiceAdmin', () => true); s.stub('getSigs', () => [{ id: 's1', data: 'x' }]);
  s.stub('showAlert', (m) => s.alerts.push(String(m))); s.stub('showConfirm', (m, ok) => { s.asks.push(String(m)); s.ok = ok; });
  s.stub('saveProfileSP', async () => { s.saves++; return {}; });
  s.stub('captureInvoicePDF', async () => { s.pdfs++; return 'QQ=='; });
  s.stub('fetch', async () => { throw new Error('offline'); });
  w._store.setItem('lhca_clients', JSON.stringify({ c1: Object.assign({ _name: 'Pat Doe', clientName: 'Pat Doe', firstName: 'Pat', lastName: 'Doe', _dbId: 1,
    clientStatus: 'active', startDate: '2025-01-01', caseworkerId: 'cw1', worker: 'Old Worker', medicaidId: '1111', authorization: auth(20), invoices: [] }, client) }));
  w._clientCacheOk = null; w.saveCaseworkersLS(cws || [OLD, NEW]);
  w.eval("activeProfileName=null;_activeKey=null;_newInvFor=null;unsavedChanges=false;spToken='x';_setActiveClient('c1');");
  s.$ = (id) => w.document.getElementById(id); s.rec = () => w.getClients().c1;
  s.check = (p, d) => { const r = s.rec(); return plain(w.validateInvoiceForSend('Pat Doe', r, inv(p, d), w._clientCaseworker(r) || {})).join(' | '); };
  s.form = () => ['medicaidId', 'worker', 'worker2', 'billTo'].map((id) => s.$(id).value);
  return { w, s };
}

// ── the caseworker box ──────────────────────────────────────────
async function typeWorker(text, client, cws) {
  const a = app(client, cws); a.w.renderInfoPane(); await tick();
  const box = a.s.$('ei-worker-search'); box.value = text; a.w.cwSearch(box, 'ei-worker-val', 'ei-worker-drop');
  a.w.saveClientInfo(); await tick();
  a.now = [a.s.rec().caseworkerId, a.s.rec().worker]; return a;
}
test('a caseworker typed but not clicked is the one saved, and the one emailed', async () => {
  for (const t of ['New Worker', ' new  worker ']) {
    const { w, s, now } = await typeWorker(t, { invoices: [inv(DEC, { worker: 'New Worker' })] });
    assert.deepStrictEqual(now, ['cw2', 'New Worker']);
    assert.deepStrictEqual(plain(w._sendGroups(DEC).map((g) => g.email)), ['new@example.com']);
    assert.strictEqual(s.alerts.length, 0);
  }
});
test('erasing the name unassigns the caseworker', async () => {
  assert.deepStrictEqual((await typeWorker('')).now, ['', '']);
});
test('a name that is nobody, or two people, saves nothing at all', async () => {
  for (const [t, cws, says] of [['Somebody Else', null, /not in your caseworker list/], ['Twin', [OLD, { id: 'a', name: 'Twin' }, { id: 'b', name: 'Twin' }], /More than one/]]) {
    const { s, now } = await typeWorker(t, {}, cws);
    assert.deepStrictEqual(now, ['cw1', 'Old Worker']); assert.match(s.alerts.join(), says); assert.strictEqual(s.saves, 0);
  }
});
test('a clicked namesake stays the one clicked', async () => {
  const { w, s } = app({}, [OLD, { id: 'a', name: 'Twin' }, { id: 'b', name: 'Twin' }]);
  w.renderInfoPane(); await tick(); s.$('ei-worker-search').value = 'Twin'; s.$('ei-worker-val').value = 'b';
  w.saveClientInfo(); await tick(); assert.strictEqual(s.rec().caseworkerId, 'b');
});
test('saving another field leaves the caseworker alone, even one no longer in the list', async () => {
  const { w, s } = app({ caseworkerId: 'gone', worker: 'Left Agency' });
  w.renderInfoPane(); await tick(); s.$('ei-nickname').value = 'Patty'; w.saveClientInfo(); await tick();
  assert.deepStrictEqual([s.rec().nickname, s.rec().caseworkerId, s.rec().worker], ['Patty', 'gone', 'Left Agency']);
});
test('a new client gets the caseworker whose name shows', () => {
  const { w, s } = app();
  const make = (val, name) => { const v = { 'nc-first': 'Ann', 'nc-last': 'Ray', 'nc-program': 'champs', 'nc-status': 'inactive', 'nc-worker-val': val, 'nc-worker-search': name };
    const prog = s.$('nc-program'); v['nc-program'] = [...prog.options].map((o) => o.value).find((x) => x && x !== 'carrier');
    Object.keys(v).forEach((k) => { s.$(k).value = v[k]; }); s.alerts.length = 0; w.createClient();
    return Object.values(w.getClients()).find((c) => c.clientName === 'Ann Ray'); };
  assert.strictEqual(make('cw1', 'Nobody Here'), undefined); assert.match(s.alerts.join(), /not in your caseworker list/);
  const c = make('cw1', 'New Worker'); assert.deepStrictEqual([c.caseworkerId, c.worker], ['cw2', 'New Worker']);
});

// ── new and copied invoices ─────────────────────────────────────
const MOVED = { caseworkerId: 'cw2', worker: 'New Worker', medicaidId: '2222', invoices: [inv(NOV)] };
test('copying the last invoice, or the month, names the client’s caseworker and ID of today', () => {
  for (const go of [(w) => w.confirmNewInvoice('copy'), (w) => { w.applyFullInvoice(inv(NOV).data); w.copyMonth(); }, (w) => w.confirmNewInvoice('blank')]) {
    const { w, s } = app(MOVED); go(w);
    assert.deepStrictEqual(s.form(), ['2222', 'New Worker', 'New Worker', '63-OAKLAND']);
  }
  const r = app(Object.assign({}, MOVED, { clientName: 'Pat Newname' })); r.w.confirmNewInvoice('copy');
  assert.deepStrictEqual([r.s.$('clientName').value, r.s.$('clientName2').value], ['Pat Newname', 'Pat Newname']);
  const { w, s } = app(Object.assign({}, MOVED, { medicaidId: '' })); w.confirmNewInvoice('copy');
  assert.strictEqual(s.$('medicaidId').value, '', 'a blank ID never keeps last month’s');
});
test('a Bill To typed by hand carries over only for the same caseworker', () => {
  const bare = [Object.assign({}, OLD, { agency: '' }), Object.assign({}, NEW, { agency: '' })];
  for (const [id, want] of [['cw1', 'TYPED'], ['cw2', '']]) {
    const { w, s } = app({ caseworkerId: id, invoices: [inv(NOV, { billTo: 'TYPED' })] }, bare); w.confirmNewInvoice('copy');
    assert.strictEqual(s.$('billTo').value, want);
  }
});
test('a renamed caseworker’s new invoices print the new name; reopening an old invoice does not change it', () => {
  const { w, s } = app({ worker: 'Maiden Name', invoices: [inv(NOV, { worker: 'Maiden Name', billTo: 'THEN' })] });
  w.confirmNewInvoice('blank'); assert.strictEqual(s.$('worker').value, 'Old Worker');
  assert.strictEqual(w._dhsBuildFirstInvoice({ hours: 20, minutes: 0, tasks: [] }, s.rec(), DEC).data.worker, 'Old Worker');
  w.applyFullInvoice(s.rec().invoices[0].data); assert.deepStrictEqual(s.form(), ['1111', 'Maiden Name', 'Maiden Name', 'THEN']);
});
test('opening an invoice with missing fields never shows the last client’s', () => {
  const { w, s } = app(); w.applyFullInvoice(inv(NOV, { medicaidId: '9999', p1HH: '7' }).data);
  const d = inv(DEC).data; delete d.medicaidId; delete d.svcHH; d.p1HH = null; w.applyFullInvoice(d);
  assert.deepStrictEqual(['medicaidId', 'svcHH', 'p1HH'].map((id) => s.$(id).value), ['', '', '']);
});

// ── the send check ──────────────────────────────────────────────
test('an invoice naming someone other than who it is emailed to is held', () => {
  const { w, s } = app({ caseworkerId: 'cw2', worker: 'New Worker', invoices: [inv(DEC)] });
  assert.match(s.check(DEC), /names “Old Worker”.*emailed to New Worker/);
  assert.strictEqual(w._sendGroups(DEC)[0].clients[0].state, 'blocked');
  for (const worker of [' new worker ', '']) assert.strictEqual(s.check(DEC, { worker, billTo: '63-OAKLAND' }), '');
});
test('a middle initial added to the caseworker holds nothing; another caseworker’s exact name does', () => {
  const AL = Object.assign({}, OLD, { name: 'Old A Worker' });
  assert.strictEqual(app({}, [AL]).s.check(DEC), '');
  assert.match(app({}, [AL, Object.assign({}, NEW, { name: 'Old Worker' })]).s.check(DEC), /names “Old Worker”/);
});
test('billed to another caseworker’s office is held, even under the same name; a typed Bill To is not', () => {
  const twins = [Object.assign({}, OLD, { name: 'Twin' }), Object.assign({}, NEW, { name: 'Twin' })], { s } = app({ caseworkerId: 'cw2', worker: 'Twin' }, twins);
  assert.match(s.check(DEC, { worker: 'Twin' }), /billed to 50-MACOMB, but Twin is with 63-OAKLAND/);
  for (const billTo of ['63-oakland', 'MDHHS Oakland County', '']) assert.strictEqual(s.check(DEC, { worker: 'Twin', billTo }), '', billTo);
});
test('the Send tab is ready only for a caseworker the send will accept', () => {
  const twins = [Object.assign({}, OLD, { name: 'Twin' }), Object.assign({}, NEW, { name: 'Twin' })];
  for (const caseworkerId of ['gone', '']) {
    const { w } = app({ caseworkerId, worker: 'Twin', invoices: [inv(DEC, { worker: 'Twin' })] }, caseworkerId ? twins.slice(0, 1) : twins), g = w._sendGroups(DEC)[0];
    assert.deepStrictEqual([g.email, g.clients[0].state], ['', 'blocked']);
  }
  assert.strictEqual(app({ caseworkerId: '', worker: 'New  Worker', invoices: [inv(DEC, { worker: '', billTo: '' })] }).w._sendGroups(DEC)[0].clients[0].state, 'ready');
});
test('a month before service starts is held; the start month is not', () => {
  const { s } = app({ startDate: '2026-12-15' });
  assert.match(s.check(NOV), /service starts Dec 15, 2026, after 11\/2026/); assert.strictEqual(s.check(DEC), '');
  assert.strictEqual(app({ startDate: '' }).s.check(NOV), '');
  assert.match(app({ medicaidId: '--' }).s.check(DEC), /Missing Medicaid ID/);
});
test('complex care time goes out only when the PDF will have page 2', async () => {
  const cx = (cplx) => ({ hasComplex: true, svcHH: '16', cplxHH: '4', cplxMM: '00', grandHH: '20', grandMM: '00', tasks: cplx && { svc: [[true]], cplx } });
  for (const [cplx, pages] of [[undefined, 1], [[], 1], [[[false], null], 1], [[[false, true]], 2]]) {
    const { w, s } = app(), says = s.check(DEC, cx(cplx));
    assert.strictEqual(/page 2 would be left out/.test(says), pages === 1, JSON.stringify(cplx) + says);
    if (cplx && cplx.includes(null)) continue;
    w.jspdf = { jsPDF }; const d = Object.assign({}, inv(DEC, cx(cplx)).data, { tasks: { svc: [[true]], cplx: cplx || [] } }); s.stub('captureFullInvoice', () => d);
    const raw = Buffer.from(await w.captureInvoicePDFVector(), 'base64').toString('latin1');
    assert.strictEqual((raw.match(/\/Type\s*\/Page[^s]/g) || []).length, pages);
  }
});

test('hours with no task checked are held, and Generate’s empty grid says why', () => {
  const none = /Hours are billed but no tasks are checked/, why = /approval on file has no task list/;
  for (const tasks of [undefined, {}, { svc: [] }, { svc: [[false, false], null] }]) {
    const { w, s } = app({ invoices: [inv(DEC, { tasks })] });
    assert.match(s.check(DEC, { tasks }), none); assert.doesNotMatch(s.check(DEC, { tasks }), why);
    assert.strictEqual(w._sendGroups(DEC)[0].clients[0].state, 'blocked');
  }
  assert.match(s0({ svcHH: '0', svcMM: '30' }), none); assert.doesNotMatch(s0({ svcHH: '0', svcMM: '00' }), none, 'no page 1 time, nothing to mark');
  const { w, s } = app({ authorization: Object.assign(auth(20), { tasks: [] }) });
  assert.match(s.check(DEC, w._dhsBuildFirstInvoice({ hours: 20, minutes: 0, tasks: [] }, s.rec(), DEC).data), why);
  assert.strictEqual(s.check(DEC), '');
});
const s0 = (d) => app().s.check(DEC, Object.assign({ tasks: { svc: [[false]] } }, d));

// ── Email Worker, Print and Download ────────────────────────────
async function email(client, data, period) {
  const a = app(Object.assign({ invoices: [inv(period || DEC, data)] }, client));
  a.w.applyFullInvoice(a.s.rec().invoices[0].data); a.w.sendEmail(); for (let i = 0; i < 4; i++) await tick(); return a.s;
}
test('Email Worker refuses a blank Medicaid ID and a month before service, before asking anything', async () => {
  for (const bad of [undefined, '', '  ', '--']) assert.match((await email({}, { medicaidId: bad })).alerts.join(), /Medicaid ID Number on this invoice is blank/, String(bad));
  const s = await email({ startDate: '2026-12-15' }, {}, NOV); assert.match(s.alerts.join(), /service starts/); assert.strictEqual(s.asks.length, 0);
  assert.strictEqual((await email({}, {})).pdfs, 1, 'a good invoice is not stopped');
});
test('Email Worker refuses a form with a blank name, Attention or date', async () => {
  for (const [f, says] of [['clientName', /Client Name/], ['worker', /Attention/], ['dateSubmitted', /Date Submitted/], ['sigDate1', /beside the signature/]]) {
    const s = await email({}, { [f]: undefined }); assert.match(s.alerts.join(), says); assert.strictEqual(s.pdfs, 0);
  }
});
test('Email Worker asks before sending hours with no tasks, and sends only on a yes', async () => {
  const s = await email({}, { tasks: { svc: [[false]], cplx: [] } });
  assert.match(s.asks.join(), /no tasks are checked[\s\S]*Send anyway\?/); assert.strictEqual(s.pdfs, 0);
  s.ok(); for (let i = 0; i < 4; i++) await tick(); assert.strictEqual(s.pdfs, 1);
});
test('Print and Download refuse a form with no Medicaid ID', async () => {
  for (const [form, pdfs] of [['--', 0], ['1111', 1]]) {
    const { w, s } = app(); w.URL.createObjectURL = () => 'blob:x'; w.URL.revokeObjectURL = () => {}; w.HTMLAnchorElement.prototype.click = () => {};
    s.$('medicaidId').value = form; await w.printInvoiceAsPDF(); assert.strictEqual(s.pdfs, pdfs, form);
  }
  for (const [mine, saved, pdfs] of [['', '', 0], ['1111', '', 1], ['', '1111', 1]]) {
    const { w, s } = app({ medicaidId: mine, invoices: [inv(DEC, { medicaidId: saved })] }); s.stub('_captureInvoiceFor', async () => { s.pdfs++; return 'QQ=='; });
    s.stub('_histInv', () => s.rec().invoices[0]); await w.downloadInvoice(0); assert.strictEqual(s.pdfs, pdfs, mine + '/' + saved);
  }
});
test('a saved ID of only dashes prints the client’s own', async () => {
  const { w, s } = app({ invoices: [inv(DEC, { medicaidId: '--' })] });
  await w.loadInvoiceForCapture('c1', s.rec().invoices[0], DEC); assert.strictEqual(s.$('medicaidId').value, '1111');
});

// ── nothing about an invoice goes unseen ────────────────────────
function notices() { const a = app(); a.w.showAlert = real.showAlert; a.w.showConfirm = real.showConfirm; const $ = a.s.$;
  return { w: a.w, text: () => $('confirmMessage').textContent, open: () => $('confirmModal').classList.contains('open'), ok: () => $('confirmOkBtn').click() }; }
test('a second notice is added under an open one, and both follow-ups run', () => {
  const n = notices(), ran = [];
  n.w.showAlert('Pat was left out', { onOK: () => ran.push(1) }); n.w.showAlert('Nothing sent to Casey', { onOK: () => ran.push(2) }); n.w.showAlert('Pat was left out');
  assert.match(n.text(), /^Pat was left out[\s\S]*Nothing sent to Casey$/);
  assert.strictEqual(n.w.document.getElementById('confirmTitle').textContent, '2 messages');
  n.ok(); assert.deepStrictEqual([ran, n.open()], [[1, 2], false]);
  n.w.showAlert('Later'); assert.strictEqual(n.text(), 'Later', 'a closed notice does not come back');
  n.w.document.getElementById('confirmModal').classList.remove('open');   // closed without OK
  n.w.showAlert('Next'); assert.strictEqual(n.text(), 'Next');
});
test('a question replaces a notice, is never added to by one, and its answer still works', () => {
  const n = notices(); let yes = 0;
  n.w.showAlert('Old'); n.w.showConfirm('Send?', () => { yes++; }); assert.strictEqual(n.text(), 'Send?');
  n.ok(); assert.strictEqual(yes, 1);
  n.w.showConfirm('Send?', () => {}); n.w.showAlert('News'); assert.strictEqual(n.text(), 'News');
});
test('a draft for a month before service starts shows on Billing, blocked, with a way to fix it', () => {
  const late = { startDate: '2027-01-04' }, { w, s } = app(Object.assign({ invoices: [inv(DEC)] }, late));
  const c = w._sendGroups(DEC)[0].clients[0]; assert.strictEqual(c.state, 'blocked'); assert.match(c.issues[0], /service starts Jan 4, 2027/);
  const row = w._billingRows(DEC)[0]; assert.deepStrictEqual([row.blocker, row.canGen], ['Service starts Jan 4, 2027', false]);
  w.eval("_billPeriod='12/2026';_billTab='review';"); w.renderBillingPage(); const page = s.$('billingBody');
  assert.match(page.querySelector('#billTabBody').textContent, /Pat Doe.*service starts Jan 4, 2027.*Open profile/s);
  assert.deepStrictEqual([...page.querySelectorAll('.dash-n')].map((e) => e.textContent).slice(0, 3), ['0', '0', '1'], 'not counted as a client to bill');
  const none = app(late).w; assert.deepStrictEqual([none._billingRows(DEC).length, none._sendGroups(DEC).length], [0, 0]);
});
test('the Generate box counts the month being typed, and never shows the last one beside it', () => {
  const { w, s } = app({ startDate: '2026-12-01', authorization: auth(20, '12/01/2026') }); w.openGenerateInvoicesModal();
  const box = s.$('genInvPeriod'), btn = s.$('genInvDoBtn'), type = (v) => { box.value = v; w.eval('(function(){' + box.getAttribute('oninput') + '}).call(document.getElementById("genInvPeriod"))'); return [s.$('genInvCount').textContent, btn.textContent, btn.disabled]; };
  const full = type('12/2026'); assert.match(full[0], /1 client will get.*12\/2026/); assert.deepStrictEqual(full.slice(1), ['Generate 1', false]);
  assert.deepStrictEqual(type('12/20'), ['', 'Generate', false]);
  assert.match(type('11/2026')[0], /No clients need invoices for 11\/2026/);
});

// ── what was confirmed is what goes ─────────────────────────────
async function batch(change, when) {
  const { w, s } = app({ authorization: auth(40), invoices: [inv(DEC, when === 'signing' ? { sigId: '' } : {})] }); serverSaved(w);
  let ready = w._sendGroups(DEC)[0].clients, claims = 0;
  if (when === 'button') {   // as the Review email button on the Send tab passes them
    const b = w.document.createElement('div'); let got; w._previewMonthlyInvoicesRender(DEC, b, true);
    s.stub('sendMonthlyEmail', (e, n, c) => { got = c; });
    w.eval([...b.querySelectorAll('button')].find((x) => /^Review email/.test(x.textContent)).getAttribute('onclick')); ready = got;
  }
  const edit = () => { const p = w.getClients(); Object.assign(p.c1.invoices[0].data, change); w.saveClients(p); serverSaved(w); };
  s.stub('_refreshBillingData', async () => { if (when !== 'signing') edit(); return true; });
  s.stub('_pickSignature', async () => { edit(); return 's1'; });
  s.stub('_captureInvoiceFor', async () => { s.pdfs++; return 'QQ=='; }); s.stub('claimInvoiceSend', async () => { claims++; return { ok: false, error: 'stop here' }; });
  assert.strictEqual(ready[0].hasIssues, false);
  await w._doMonthlyEmailSendInner('old@example.com', 'Old Worker', DEC, ready, 0, [], []);
  return { claims, says: s.alerts.join(' | ') };
}
test('hours or rate changed after the confirmation: left out, and named', async () => {
  for (const when of ['refresh', 'signing', 'button']) {
    const r = await batch({ svcHH: '30' }, when); assert.strictEqual(r.claims, 0, when);
    assert.match(r.says, /Pat Doe \(its invoice changed from 20:00, \$540\.00 to 30:00, \$810\.00\)/);
    if (when === 'refresh') assert.match(r.says, /changed since the preview/);
  }
  assert.strictEqual((await batch({ svcMM: '0' }, 'refresh')).claims, 1, 'the same time written another way still goes');
});
