'use strict';
// Design round 1: the billing screens say what will go out, what is blocked and what was sent, and no button
// suggests a choice or sits where it can be hit by mistake.
const fs = require('node:fs'); const path = require('node:path');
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


const NOV = '11/2026';
const draft = (hh, x) => Object.assign({ dbId: 1, billingPeriod: NOV, status: 'draft', savedAt: 'x', data: time(hh, { hourlyRate: '27.00' }) }, x);
const who = (name, id, x) => client(auth(40, '01/01/2026'), Object.assign({ clientName: name, medicaidId: id, startDate: '2025-01-01', invoices: [draft('20', { data: time('20', { hourlyRate: '27.00', medicaidId: id }) })] }, x));
function billing(tab, over) {
  const { w, s } = app();
  w.saveCaseworkersLS([CW, { id: 'cw2', name: 'Avery', email: 'avery@example.com', agency: 'MDHHS - Test', org: 'MDHHS' }, { id: 'cw3', name: 'Noemail', agency: 'MDHHS - Test', org: 'MDHHS' }]);
  const mine = (id, st, x) => ({ invoices: [draft('30', Object.assign({ status: st, data: time('30', { hourlyRate: '27.00', medicaidId: id }) }, x))] });
  w.saveProfilesLS(Object.assign({
    Ann: who('Ann', '1'), Bea: who('Bea', '2'), Cal: who('Cal', '3', { caseworkerId: 'cw2', worker: 'Avery' }),
    Dot: who('Dot', '4', { caseworkerId: '', worker: '' }), Eli: who('Eli', '5', mine('5', 'submitted')), Fay: who('Fay', '6', mine('6', 'draft', { sendState: 'uncertain' })),
    Gus: who('Gus', '7', { caseworkerId: 'cw3', worker: 'Noemail' }), Hal: who('Hal', '8', { invoices: [] }),
  }, over));
  ['page-billing', 'billingBody'].forEach((id) => { if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend', `<div id="${id}"></div>`); });
  stub(w, 'isInvoiceAdmin', () => true); w.localStorage.setItem('lhca_state_rate', '27.00');
  w.eval(`_billPeriod='${NOV}';_billTab='${tab}'`); w.renderBillingPage();
  s.body = w.document.getElementById('billTabBody'); s.all = w.document.getElementById('billingBody');
  return { w, s };
}
const section = (s, title) => { let e = [...s.body.querySelectorAll('.send-h')].find((h) => h.textContent.startsWith(title)), out = ''; while (e && (e = e.nextElementSibling) && !e.classList.contains('send-h')) out += e.textContent + ' '; return out; };

test('Send: going out, blocked and already sent are apart, each client in one of them', () => {
  const { s } = billing('send');
  const out = section(s, 'Going out'), bad = section(s, 'Blocked'), sent = section(s, 'Already sent');
  for (const n of ['Ann', 'Bea', 'Cal']) { assert.match(out, new RegExp(n)); assert.ok(!bad.includes(n) && !sent.includes(n)); }
  for (const n of ['Dot', 'Fay', 'Gus']) { assert.match(bad, new RegExp(n)); assert.ok(!out.includes(n)); }
  assert.match(sent, /Eli.*\$810\.00.*Submitted/); assert.ok(!out.includes('Eli'));
  assert.doesNotMatch(s.body.textContent, /Hal/, 'no invoice: that is the Generate tab');
  assert.match(s.body.querySelector('.send-sum').textContent, /2 emails to send · 3 invoices · \$1,620\.00 · 3 blocked · 1 already sent/);
  assert.doesNotMatch(s.body.innerHTML, /Hal/, 'nor is it handed to the email');
  assert.match(out, /Avery\s*avery@example\.com.*Cal/); assert.match(out, /20:00 hours\s*\$540\.00/);
});
test('a blocked client shows the cause, not what follows from it, and a button to where it is fixed', () => {
  const { w, s } = billing('send'); const row = (n) => [...s.body.querySelectorAll('tr')].find((r) => r.textContent.startsWith(n));
  assert.match(row('Dot').textContent, /No caseworker assigned.*Assign caseworker/); assert.doesNotMatch(row('Dot').textContent, /has no/);
  assert.match(row('Gus').textContent, /Caseworker has no email.*Open caseworker/); assert.match(row('Fay').textContent, /not confirmed/); assert.strictEqual(row('Fay').querySelector('button'), null);
  const js = (...i) => { const m = /onclick="([^"]*)"/.exec(w._billFixBtn('k', NOV, i, CW)); return m ? m[1] : ''; };
  assert.match(js('No caseworker assigned', 'Missing Medicaid ID'), /navDetail\('k','info'\)/); assert.match(js('Caseworker has no email'), /openCwDetail\('cw1'\)/);
  for (const t of ['Billed time (21:00) exceeds the authorized 20:00', 'No DHS-1210 on file', 'No approval on file covers 11/2026.', 'Enter them on the Authorization tab.']) assert.match(js(t), /navDetail\('k','auth'\)/);
  assert.match(js('Total Time hours blank'), /billingOpenInvoice\('k','11\/2026'\)/);
});
test('Send all asks with every address, client, ID and amount, and sends exactly the ones shown', async () => {
  const { w, s } = billing('send'); const sent = [];
  stub(w, '_doMonthlyEmailSend', async (e, n, p, ready) => { sent.push([e, ready.map((c) => c.name).join()]); return { ok: true }; });
  stub(w, 'setTimeout', (f) => { f(); return 0; });
  assert.match(w.document.getElementById('sendAllCwBtn').textContent, /Review 2 emails/);
  await w.sendAllCaseworkerEmails(NOV); assert.strictEqual(sent.length, 0);
  assert.match(s.confirms[0], /2 emails for 11\/2026, 3 invoices, \$1,620\.00.*Avery \(avery@example\.com\)\n   • Cal, ID 3: \$540\.00.*Casey \(casey@example\.com\)\n   • Ann, ID 1: \$540\.00\n   • Bea, ID 2: \$540\.00/s);
  assert.doesNotMatch(s.confirms[0], /Dot|Eli|Fay|Gus|Hal/); assert.strictEqual(s.opt.okText, 'Send 2 emails');
  await s.ok(); assert.deepStrictEqual(sent, [['avery@example.com', 'Cal'], ['casey@example.com', 'Ann,Bea']]);
});
test('one caseworker\'s email is also shown before it goes, and Cancel sends nothing', async () => {
  const { w, s } = billing('send'); const sent = []; stub(w, '_doMonthlyEmailSend', async (e, n, p, ready, already) => { sent.push([e, ready.length, already]); return { ok: true }; });
  const c = (name, x) => Object.assign({ key: name, name, medicaidId: '1', invStatus: 'draft', dollars: 540 }, x);
  await w.sendMonthlyEmail('casey@example.com', 'Casey', [c('Ann'), c('Eli', { invStatus: 'submitted' })], NOV);
  assert.strictEqual(sent.length, 0); assert.match(s.confirms[0], /1 invoice for 11\/2026, \$540\.00.*Casey \(casey@example\.com\).*Ann, ID 1: \$540\.00.*not included: Eli/s);
  s.ok(); assert.deepStrictEqual(sent, [['casey@example.com', 1, 1]]);
  await w.sendMonthlyEmail('casey@example.com', 'Casey', [c('Ann'), c('Dot', { hasIssues: true, issues: ['x'] })], NOV); assert.match(s.confirms[1], /Casey \(casey@example\.com\).*Ann: \$540\.00.*Skipping.*Dot/s);
});
test('a first month offers two equal buttons with nothing suggested', () => {
  const { w, s } = app(client(auth(31, '12/16/2026'))); w.createFirstInvoiceFromAuth();
  assert.deepStrictEqual([s.opt.okText, s.opt.extraText, s.opt.equal], ['Full month, 31:00', 'Prorated, 16:00', true]);
  assert.match(s.confirms[0], /16 of 31 calendar days/); assert.doesNotMatch(s.confirms[0], /actually served/);
  const real2 = real.showConfirm; if (!w.document.getElementById('confirmModal')) w.document.body.insertAdjacentHTML('beforeend', '<div id="confirmModal"><b id="confirmTitle"></b><p id="confirmMessage"></p><button id="confirmCancelBtn"></button><button id="confirmExtraBtn"></button><button id="confirmOkBtn"></button></div>');
  const cls = (o) => { real2('m', () => {}, o); return ['confirmExtraBtn', 'confirmOkBtn'].map((i) => w.document.getElementById(i).className); };
  const e = cls(s.opt); assert.strictEqual(e[0], e[1]); assert.match(cls({ extraText: 'x', danger: false })[1], /btn-primary/); assert.match(cls({})[1], /btn-danger/);
  w.document.getElementById('confirmModal').classList.remove('open');
});
test('Payments: oldest unpaid month first across years, and the button names the month', () => {
  const m = (p, st) => ({ billingPeriod: p, status: st, data: time('20') });
  const { s } = billing('payments', { Ann: who('Ann', '1', { invoices: [m('01/2027', 'submitted'), m(NOV, 'paid'), m('12/2025', 'submitted'), m('11/2026', 'submitted')] }), Eli: who('Eli', '5', { invoices: [] }) });
  assert.deepStrictEqual([...s.body.querySelectorAll('.btn-primary')].map((b) => b.textContent), ['Mark Dec 2025 paid', 'Mark Nov 2026 paid', 'Mark Jan 2027 paid']);
  const { w } = app(); assert.strictEqual(w._billAmount({ data: { svcHH: '37', svcMM: '38', hourlyRate: '27.00' } }), '$1,016.10');
  assert.match(section(s, 'Waiting for payment'), /Dec 2025/); assert.match(section(s, 'Paid for Nov 2026'), /Ann.*Paid/); assert.doesNotMatch(section(s, 'Paid for'), /Mark/);
});
test('the missing count says how many can be made and how many need the owner', () => {
  const need = who('Ivy', '9', { invoices: [], authorization: null });
  let { s } = billing('generate', { Ivy: need }); assert.match(s.all.textContent, /Missing invoices21 ready to generate, 1 needs you/);
  const row = (n) => [...s.body.querySelectorAll('tr')].find((r) => r.textContent.startsWith(n)).textContent;
  assert.match(row('Ivy'), /No authorized hours.*Open authorization.*Create manually/); assert.match(row('Eli'), /Sent.*Submitted/); assert.match(row('Ann'), /Draft made/); assert.match(row('Hal'), /Ready to generate/);
  ({ s } = billing('generate', { Hal: need })); assert.match(s.all.textContent, /Missing invoices11 needs you first/);
  ({ s } = billing('generate', { Hal: who('Hal', '8') })); assert.match(s.all.textContent, /Missing invoices0All made/);
});
test('only a draft offers Delete, and Delete and Clear stand apart from Save', () => {
  const { w } = app(client(null, { invoices: [draft('20'), draft('20', { billingPeriod: '10/2026', status: 'paid' }), draft('20', { billingPeriod: '09/2026', status: 'submitted' })] }));
  if (!w.document.getElementById('invHistoryContent')) w.document.body.insertAdjacentHTML('beforeend', '<div id="invHistoryContent"></div>');
  w.renderInvHistory(); assert.deepStrictEqual([...w.document.querySelectorAll('#invHistoryContent .inv-file-card')].map((c) => /deleteInv/.test(c.innerHTML)), [true, false, false]);
  const read = (f) => fs.readFileSync(path.join(__dirname, '..', f), 'utf8'), html = read('index.html') + read('app.js');
  for (const f of ['deleteClient', 'deleteSupervisorFromDetail', 'deleteCaregiverFromDetail', 'deleteCaseworkerFromDetail', 'clearInvoiceForm', 'deleteCaregiver', 'deleteCaseworker'])
    assert.match(html, new RegExp('<button class="btn [^"]*act-apart"[^>]*onclick="' + f + '\\(\\)"'), f);
  const bar = html.slice(html.indexOf('inv-topbar'), html.indexOf('id="dupWarning"')); assert.ok(bar.indexOf('saveInvoiceBtn') < bar.indexOf('printInvoiceAsPDF') && bar.indexOf('toggleComplex') < bar.indexOf('clearInvoiceForm'));
  assert.match(bar, /btn-primary" id="saveInvoiceBtn"/); assert.match(read('styles.css'), /#confirmMessage\{max-height:60vh;overflow-y:auto;\}/);
});
test('the menu lists people first, then Tasks', () => {
  const html = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
  assert.deepStrictEqual([...html.matchAll(/class="sb-btn" id="sb-(\w+)"/g)].map((m) => m[1]).slice(0, 5), ['dashboard', 'home', 'caregivers', 'caseworkers', 'tasks']);
});
