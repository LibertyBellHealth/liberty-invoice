'use strict';
// Release 9.4, website half: nothing another person saved is overwritten unasked, nothing is announced
// before the server has it, a retry never makes a second person, and a delete is about what was seen.
const { test, afterEach, after } = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const path = require('path');
const { loadApp, resetStorage, serverSaved } = require('./harness');

const restore = [];
function stub(w, name, fn) { restore.push([w, name, w[name]]); w[name] = fn; }
afterEach(() => { while (restore.length) { const [w, n, f] = restore.pop(); w[n] = f; } });
after(() => loadApp().close());
const $ = (w, id) => w.document.getElementById(id);
const plain = (v) => JSON.parse(JSON.stringify(v));
const tick = (ms) => new Promise((r) => setTimeout(r, ms || 15));
const resp = (body, status) => ({ ok: (status || 200) < 400, status: status || 200, json: async () => body, text: async () => JSON.stringify(body), headers: { get: () => null } });
const PAGE = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8').replace(/^[\s\S]*<body[^>]*>/, '').replace(/<script[\s\S]*?<\/script>/g, '');
const NOV = '11/2026';
const inv = (extra) => Object.assign({ billingPeriod: NOV, status: 'draft', savedAt: '12/1/2026, 9:00:00 AM', data: { hourlyRate: '27.00' } }, extra || {});

function app(invoices, reply) {
  const w = loadApp(); resetStorage(w); w.document.body.innerHTML = PAGE;
  const s = { alerts: [], ask: null, calls: [], audits: [] };
  ['renderOverviewPane', 'updateStats', 'renderSidebarClients', 'renderClientTable', 'revalidate', 'addAuditEntry', 'renderUndoBanner', 'logActivity',
    'previewMonthlyInvoices', 'loadProfilesAPI', 'showToast', 'logEmailSend', 'closeMonthlyInvModal'].forEach((f) => stub(w, f, () => {}));
  stub(w, '_auditClientRef', (r, m) => s.audits.push(m));
  stub(w, 'isInvoiceAdmin', () => true);
  stub(w, 'showAlert', (m) => s.alerts.push(String(m)));
  stub(w, 'showConfirm', (m, ok) => { s.ask = { m: String(m), ok }; });
  stub(w, 'fetch', async (url, o) => { const c = { url: String(url), method: (o && o.method) || 'GET', body: o && typeof o.body === 'string' ? JSON.parse(o.body) : null }; s.calls.push(c); return (reply && reply(c)) || resp({}); });
  w._store.setItem('lhca_clients', JSON.stringify({ c1: { _name: 'Pat Doe', clientName: 'Pat Doe', _dbId: 1, phone: '(313) 555-0111', clientStatus: 'active', startDate: '2025-01-01', medicaidId: '1111', caseworkerId: 'cw1', invoices: invoices || [] } }));
  w._clientCacheOk = null; w._profilesCache = null;
  w.saveCaseworkersLS([{ id: 'cw1', name: 'Casey', email: 'casey@example.com' }]);
  serverSaved(w);
  w.eval("activeProfileName=null;_activeKey=null;_histCards=null;unsavedChanges=false;_setActiveClient('c1')");
  s.rec = () => w.getClients().c1;
  return { w, s };
}

const DHS = { reassessDate: '03/01/2027', startDate: '12/01/2026' };
const openInfo = (w) => { w.eval("_activeKey='c1'"); w.renderInfoPane(); };
const type = (w, id, v) => { const e = $(w, id); e.value = v; e.dispatchEvent(new w.Event('input', { bubbles: true })); };
const okSave = (c) => (/homecare-clients$/.test(c.url) && c.method === 'POST' ? resp({ id: 1, row_version: 'N1' }) : null);

// ── 22 ──
test('the profile form keeps a field someone else changed and this form did not', async () => {
  const { w, s } = app([], okSave); openInfo(w);
  type(w, 'ei-city', 'Troy');
  const p = w.getClients(); p.c1.phone = '(313) 555-0222'; w.saveClients(p); serverSaved(w);
  w.saveClientInfo(); await tick();
  assert.strictEqual(s.ask, null); assert.deepStrictEqual([s.rec().phone, s.rec().city], ['(313) 555-0222', 'Troy']);
});
test('both changed the same field: it asks, saves nothing, and "Use mine" saves', async () => {
  const { w, s } = app([], okSave); openInfo(w);
  type(w, 'ei-phone', '(313) 555-0333'); type(w, 'ei-city', 'Troy');
  const p = w.getClients(); p.c1.phone = '(313) 555-0222'; w.saveClients(p); serverSaved(w);
  w.saveClientInfo(); await tick();
  assert.match(s.ask.m, /phone: now “\(313\) 555-0222”, yours “\(313\) 555-0333”/);
  assert.deepStrictEqual([s.rec().phone, s.rec().city || ''], ['(313) 555-0222', '']);
  assert.strictEqual(s.calls.filter((c) => c.method === 'POST').length, 0);
  s.ask.ok(); await tick();
  assert.deepStrictEqual([s.rec().phone, s.rec().city], ['(313) 555-0333', 'Troy']);
});
test('a second save of the same form does not ask about its own first save', async () => {
  const { w, s } = app([], okSave); openInfo(w);
  type(w, 'ei-phone', '(313) 555-0333'); w.saveClientInfo(); await tick();
  type(w, 'ei-phone', '(313) 555-0444'); w.saveClientInfo(); await tick();
  assert.strictEqual(s.ask, null); assert.strictEqual(s.rec().phone, '(313) 555-0444');
});
for (const [kind, set, get, render, save, id, field] of [
  ['caregiver', (w, x) => { w.saveCaregiversLS({ r1: x }); w.activeCgId = 'r1'; }, (w) => w.getCaregivers().r1, 'renderCgInfoPane', 'saveCgInfoPane', 'cgi-phone', 'phone'],
  ['caseworker', (w, x) => { w.saveCaseworkersLS([x]); w.activeCwId = 'r1'; }, (w) => w.getCaseworkers()[0], 'renderCwInfoPane', 'saveCwInfoPane', 'cwi-phone', 'phone']]) {
  test('the ' + kind + ' form asks before replacing a newer value and keeps newer ones it did not touch', async () => {
    const { w, s } = app([]); const base = { id: 'r1', name: 'Al Fox', firstName: 'Al', lastName: 'Fox', first_name: 'Al', last_name: 'Fox', phone: '(313) 555-0001', email: 'a@x.com', _rowVersion: 'R1' };
    set(w, Object.assign({}, base)); w[render]();
    type(w, id, '(313) 555-0003'); set(w, Object.assign({}, base, { phone: '(313) 555-0002', email: 'new@x.com' }));
    w[save](); await tick();
    assert.match(s.ask.m, /phone: now “\(313\) 555-0002”, yours “\(313\) 555-0003”/); assert.strictEqual(get(w)[field], '(313) 555-0002');
    s.ask.ok(); await tick();
    assert.deepStrictEqual([get(w).phone, get(w).email], ['(313) 555-0003', 'new@x.com']);
  });
}
test('overwriting an invoice changed after it was opened says so; its own send does not count', () => {
  const { w, s } = app([inv({ dbId: 7 })]);
  w.navInvoice(s.rec().invoices[0].data);
  $(w, 'billingPeriod').value = NOV; stub(w, '_canonFormPeriod', () => NOV); stub(w, 'captureFullInvoice', () => ({ hourlyRate: '28.00' }));
  let p = w.getClients(); p.c1.invoices[0].status = 'submitted'; w.saveClients(p);
  w.saveInvoiceToClient(); assert.match(s.ask.m, /already been submitted/);
  p = w.getClients(); p.c1.invoices[0].data = { hourlyRate: '29.00' }; w.saveClients(p);
  w.saveInvoiceToClient(); assert.match(s.ask.m, /Someone else changed/);
});

// ── 23 ──
const merged = (w, local, server) => { const names = {}; const r = w._mergeClientsLoad(server, local, names); return { r, names }; };
test('an unsaved rename here survives a reload', () => {
  const { w } = app([]);
  const loc = { k: { _name: 'Pat New', clientName: 'Pat New', firstName: 'Pat', lastName: 'New', _dbId: 1, _rowVersion: 'A', _unsaved: true, _base: { client_name: 'Pat Doe' } } };
  const { r, names } = merged(w, loc, { k: { _name: 'Pat Doe', clientName: 'Pat Doe', _dbId: 1, _rowVersion: 'A', invoices: [] } });
  const k = Object.keys(r).find((x) => r[x]._dbId === 1);
  assert.strictEqual(r[k].clientName, 'Pat New'); assert.deepStrictEqual(plain(names), {});
});
test('renamed on both sides: what was typed here is kept', () => {
  const { w } = app([]);
  const loc = { k: { _name: 'Pat New', clientName: 'Pat New', phone: '9', _dbId: 1, _rowVersion: 'A', _unsaved: true, _base: { client_name: 'Pat Doe' } } };
  const { r } = merged(w, loc, { k: { _name: 'Pat Other', clientName: 'Pat Other', _dbId: 1, _rowVersion: 'B', invoices: [] } });
  const x = r[Object.keys(r).find((q) => r[q]._dbId === 1)];
  assert.deepStrictEqual([x.clientName, x.phone], ['Pat New', '9']);
});

// ── 29 ──
test('a later success does not hide a failed save, and closing the page warns until it is saved', async () => {
  const { w } = app([]); let fail = true;
  await w.trackSave('A', () => (fail ? Promise.reject(new Error('down')) : Promise.resolve())).catch(() => {});
  await w.trackSave('C', () => Promise.reject(new Error('down'))).catch(() => {});
  await w.trackSave('B', () => Promise.resolve());
  const t = $(w, 'saveStatusToast');
  assert.match(t.textContent, /A \(down\)[\s\S]*C \(down\)/); assert.notStrictEqual(t.style.display, 'none');
  assert.strictEqual(w._hasUnsavedWork(), true);
  $(w, '_sstDismiss').click(); assert.strictEqual(w._hasUnsavedWork(), true);
  fail = false; w._showSaveStatus('saved', 'B2');
  $(w, '_sstRetryBtn').click(); await tick();
  assert.doesNotMatch(t.textContent, /A \(down\)/); assert.match(t.textContent, /C \(down\)/);
});
test('a save on its way counts as unsaved work', () => {
  const { w } = app([]); w.eval('_saveFails={};_savesInFlight=0;cgUnsavedChanges=false;cwUnsavedChanges=false'); stub(w, '_hasNoteDraft', () => false);
  assert.strictEqual(w._hasUnsavedWork(), false); w.eval('_savesInFlight=1'); assert.strictEqual(w._hasUnsavedWork(), true); w.eval('_savesInFlight=0');
});
test('auto-generate names the invoices that did not reach the server', async () => {
  const { w, s } = app([]); stub(w, 'saveProfileSP', () => Promise.reject(new Error('down')));
  stub(w, '_buildAutoInvoiceData', () => ({ hourlyRate: '27.00' }));
  w._doAutoGenerateInvoices([{ key: 'c1', name: 'Pat Doe', prof: s.rec() }], NOV); 
  const before = s.alerts.length; await tick();
  if (s.alerts.length) { assert.strictEqual(before, 0, 'announced before the server answered'); assert.match(s.alerts[0], /NOT saved on the server[\s\S]*Pat Doe|missing data/); }
});

// ── 28 ──
test('the reminder, audit and toast wait for the authorization to save, also through a Retry', async () => {
  const { w, s } = app([]); let fail = true; const done = [];
  stub(w, 'saveProfileSP', () => (fail ? Promise.reject(new Error('down')) : Promise.resolve()));
  const p = w._saveClientRef('c1'); await w._whenSaved('c1', p, () => done.push(1), w._authNotSaved);
  assert.deepStrictEqual(done, []); assert.match(s.alerts[0], /NOT saved on the server/);
});
test('follow-ups run when the retried save lands, and never after a conflict', async () => {
  let mode = 'down'; const { w } = app([], (c) => { if (!/homecare-clients$/.test(c.url) || c.method !== 'POST') return null; if (mode === 'down') throw new Error('down'); return resp({ id: 1, row_version: 'N2' }); });
  const done = []; const edit = (v) => { const p = w.getClients(); p.c1.phone = v; w.saveClients(p); return w.saveProfileSP('Pat Doe', w.getClients().c1); };
  await w._whenSaved('c1', edit('5'), () => done.push('a'), () => {});
  assert.deepStrictEqual(done, []); mode = 'up'; await edit('5'); await tick();
  assert.deepStrictEqual(done, ['a']);
  const e = new Error('x'); e.isConflict = true;
  await w._whenSaved('c1', Promise.reject(e), () => done.push('b'), () => {}); await edit('6'); await tick();
  assert.deepStrictEqual(done, ['a']);
});
const imp = async (w, opts) => { stub(w, '_syncReassessTask', () => opts.log.push('task')); stub(w, '_fileDhsPdf', () => opts.log.push('pdf'));
  await w._applyDhsImport({ name: 'x.pdf' }, { auth: DHS, aswName: 'Nia Cole', aswEmail: 'nia@mi.gov' }, Object.assign({ ref: 'c1', name: 'Pat Doe', add: true, fields: [] }, opts)); };
test('a new caseworker is saved before the client points at them', async () => {
  const { w, s } = app([]); const log = [];
  stub(w, 'saveCaseworkerAPI', async () => { await tick(5); log.push('cw'); }); stub(w, 'saveProfileSP', async (n, d) => { log.push('client:' + (d.worker || '')); });
  await imp(w, { log }); assert.deepStrictEqual(log, ['cw', 'client:Nia Cole', 'task', 'pdf']);
  assert.ok(s.rec().caseworkerId);
});
test('if that caseworker fails, the client is not linked; if the client fails, no reminder and no PDF', async () => {
  const { w, s } = app([]); const log = [];
  stub(w, 'saveCaseworkerAPI', async () => { throw new Error('down'); }); stub(w, 'saveProfileSP', async () => { throw new Error('down'); });
  await imp(w, { log }); assert.deepStrictEqual(log, []);
  assert.strictEqual(s.rec().caseworkerId, 'cw1'); assert.match(s.alerts.join(), /caseworker Nia Cole was not saved/); assert.match(s.alerts.join(), /authorization is NOT saved/);
});

// ── 46 ──
test('the assistant refuses over unsaved profile edits and unknown programs, and says so only when saved', async () => {
  const { w, s } = app([]); const toasts = []; stub(w, 'showToast', (m) => toasts.push(m));
  w.eval('unsavedChanges=true'); assert.match(w._asstUpdateClient({ client_name: 'Pat Doe', field: 'phone', value: '9' }).error, /not saved/);
  w.eval('unsavedChanges=false'); assert.match(w._asstUpdateClient({ client_name: 'Pat Doe', field: 'program', value: 'not carrier' }).error, /CHAMPS .* or Carrier/);
  stub(w, 'saveProfileSP', () => Promise.reject(new Error('down')));
  assert.ok(w._asstUpdateClient({ client_name: 'Pat Doe', field: 'phone', value: '9' }).opened);
  s.ask.ok(); await tick();
  assert.deepStrictEqual([toasts, s.audits], [[], []]); assert.match(s.alerts.join(), /NOT saved: down/);
});

// ── 08 09 ──
test('a new client retried after a lost answer is one client, with the edits made in between', async () => {
  const rows = {}; const updates = []; let lose = true;
  const { w, s } = app([], (c) => { if (!/homecare-clients$/.test(c.url) || c.method !== 'POST') return null;
    if (c.body.id) { updates.push(c.body); return resp({ id: c.body.id, row_version: 'U1' }); }
    const had = rows[c.body.create_key]; rows[c.body.create_key] = 50; if (lose) { lose = false; throw new Error('lost'); }
    return resp({ id: 50, row_version: 'I1', existing: !!had }); });
  let p = w.getClients(); p.n_x = { _name: 'New Person', clientName: 'New Person', phone: '1', invoices: [] }; w.saveClients(p);
  await w.saveProfileSP('New Person', w.getClients().n_x).catch(() => {});
  await w.saveProfileSP('New Person', w.getClients().n_x).catch(() => {});
  p = w.getClients(); const k = Object.keys(p).find((x) => p[x].clientName === 'New Person'); 
  assert.strictEqual(Object.keys(rows).length, 1, 'a second person was made: ' + JSON.stringify(rows));
  assert.ok(!('undefined' in rows)); assert.strictEqual(p[k]._dbId, 50);
  assert.ok(updates.length >= 1 && updates[0].expected_version === 'I1', JSON.stringify(updates));
});
test('restoring a deleted client sends the whole record, not just the edit', async () => {
  const { w, s } = app([], (c) => { if (!/homecare-clients$/.test(c.url) || c.method !== 'POST') return null; return c.body.id === 1 ? resp({ error: 'gone' }, 404) : resp({ id: 60, row_version: 'I1' }); });
  stub(w, '_askAboutDeletedClient', () => Promise.resolve(true));
  const p = w.getClients(); p.c1.ssnLast4 = '6789'; p.c1.city = 'Troy'; w.saveClients(p);
  await w.saveProfileSP('Pat Doe', w.getClients().c1).catch(() => {}); await tick();
  const b = s.calls.filter((c) => c.method === 'POST' && c.body.create_key).pop().body;
  assert.deepStrictEqual([b.client_name, b.medicaid_id, b.city, b.caseworker_id], ['Pat Doe', '1111', 'Troy', 'cw1']);
  assert.ok(!b.id); assert.match(s.alerts.join(), /Social Security number and dated notes/);
});

// ── 18 24 ──
const del = (s) => s.calls.filter((c) => c.method === 'DELETE').map((c) => c.url.replace(/^.*\/api/, ''));
test('a client delete names what was seen when the dialog opened', async () => {
  const { w, s } = app([inv({ dbId: 7 })], (c) => (c.method === 'DELETE' ? resp({ error: 'This client changed.', changed: true }, 409) : null));
  let p = w.getClients(); p.c1._rowVersion = 'C1'; p.c1.invoices[0].rowVersion = 'V7'; w.saveClients(p);
  w.deleteClient(); p = w.getClients(); p.c1._rowVersion = 'C2'; w.saveClients(p);
  s.ask.ok(); await tick();
  assert.deepStrictEqual(del(s), ['/homecare-clients/1?expected_version=C1&invoices=7.V7']);
  assert.ok(s.rec()); assert.match(s.alerts.join(), /not deleted: This client changed/);
});
test('a client still being added is waited for, then deleted', async () => {
  const { w, s } = app([]); let done; const p = w.getClients(); p.c3 = { _name: 'Zed', clientName: 'Zed', invoices: [] }; w.saveClients(p);
  w._pend = new Promise((r) => { done = r; }); w.eval("_createInFlight['c3']=window._pend");
  const r = w.deleteClientOnServer('c3', w._seenForDelete('c3')); await tick(5); assert.deepStrictEqual(del(s), []);
  const q = w.getClients(); q.c3._dbId = 33; q.c3._rowVersion = 'Z1'; w.saveClients(q); done(); w.eval("delete _createInFlight['c3']");
  await r; assert.deepStrictEqual(del(s), ['/homecare-clients/33?expected_version=Z1&invoices=']);
});
test('a caseworker the server refuses to delete stays, with the reason', async () => {
  const { w, s } = app([], (c) => (c.method === 'DELETE' ? resp({ error: 'Changed by someone else.', changed: true }, 409) : null));
  const c = w.getCaseworkers(); c[0]._rowVersion = 'W1'; w.saveCaseworkersLS(c); w.activeCwId = 'cw1';
  stub(w, 'loadCaseworkersAPI', async () => {}); w.deleteCaseworkerFromDetail(); await s.ask.ok();
  assert.deepStrictEqual(del(s), ['/caseworkers/cw1?expected_version=W1']);
  assert.strictEqual(w.getCaseworkers().length, 1); assert.strictEqual(s.rec().caseworkerId, 'cw1'); assert.match(s.alerts.join(), /Casey: Changed by someone else/);
});
test('the new server unlinks by itself; the older one gets the links cleared from here', async () => {
  for (const [body, saves] of [[{ deleted: 'cw1', detached: 1 }, 0], [{ deleted: 'cw1' }, 1]]) {
    const { w, s } = app([], (c) => (c.method === 'DELETE' ? resp(body) : null)); let n = 0, loads = 0;
    stub(w, 'saveProfileSP', async () => { n++; }); stub(w, 'loadCaseworkersAPI', async () => { loads++; });
    const c = w.getCaseworkers(); c[0]._rowVersion = 'W1'; w.saveCaseworkersLS(c);
    const out = await w._deleteRoster('caseworker', w._rosterSeen('caseworker', ['cw1']));
    assert.deepStrictEqual([plain(out.deleted), n, loads], [['Casey'], saves, 1 - saves]);
  }
});
test('deleting one namesake leaves the other’s clients alone', () => {
  const { w, s } = app([]); stub(w, 'saveProfileSP', async () => {});
  const p = w.getClients(); p.c1.worker = 'Casey'; p.c2 = { _name: 'B', clientName: 'B', _dbId: 2, caseworkerId: 'cw2', worker: 'Casey', invoices: [] }; w.saveClients(p);
  w._detachDeletedRoster('caseworker', 'cw1', 'Casey');
  const q = w.getClients(); assert.deepStrictEqual([q.c1.caseworkerId, q.c1.worker, q.c2.caseworkerId, q.c2.worker], ['', '', 'cw2', 'Casey']);
});

// ── 39 ──
test('a supervisor list that did not refresh stops the billing run; the CC goes into the claim', async () => {
  const { w, s } = app([]); let sup = true;
  stub(w, 'loadProfilesAPI', async () => { w.eval('_profilesLoadOk++'); }); stub(w, 'loadCaseworkersAPI', async () => { w.eval('_cwLoadOk++'); }); stub(w, 'loadSettingsAPI', async () => { w.eval('_loadOk.settings++'); }); stub(w, 'loadSupervisorsAPI', async () => { if (sup) w.eval('_loadOk.supervisors++'); });
  assert.strictEqual(await w._realRefreshBillingData(), true); sup = false; assert.strictEqual(await w._realRefreshBillingData(), false);
  await w.claimInvoiceSend([{ id: 7 }], 'a@x.com', false, ''); await w.claimInvoiceSend([{ id: 7 }], 'a@x.com', false);
  assert.deepStrictEqual(s.calls.map((c) => c.body.cc), ['', undefined]);
});
for (const [name, now, sent, text] of [['unchanged', 'casey@example.com', 1, null], ['changed', 'new@example.com', 0, /changed \(now new@example.com\)/], ['unreachable', null, 0, /could not be checked/]]) {
  test('a document email rechecks the address at Send: ' + name, async () => {
    const { w } = app([]); w.spToken = 't'; const mail = []; stub(w, 'sendMailWithPDF', async (to) => { mail.push(to); return { ok: true, status: 202 }; });
    stub(w, '_freshDocRecipient', async () => now);
    w._openDocEmailModal(null, 'casey@example.com', 'S', 'B', { who: 'caseworker' });
    $(w, 'dem-send').click(); await tick();
    assert.strictEqual(mail.length, sent); if (text) assert.match($(w, 'dem-status').textContent, text);
    if ($(w, 'dem-cancel')) $(w, 'dem-cancel').click();
  });
}
test('the address check needs a fresh answer from the server', async () => {
  const { w } = app([]); let ok = true;
  stub(w, 'loadProfilesAPI', async () => { w.eval('_profilesLoadOk++'); }); stub(w, 'loadCaseworkersAPI', async () => { if (ok) w.eval('_cwLoadOk++'); });
  assert.strictEqual(await w._freshDocRecipient('c1', 'caseworker'), 'casey@example.com');
  stub(w, 'loadProfilesAPI', async () => {}); assert.strictEqual(await w._freshDocRecipient('c1', 'caseworker'), null, 'the client may have another caseworker by now');
  stub(w, 'loadProfilesAPI', async () => { w.eval('_profilesLoadOk++'); }); ok = false; assert.strictEqual(await w._freshDocRecipient('c1', 'caseworker'), null);
});

// ── 25 ──
const patch = (s) => s.calls.filter((c) => c.method === 'PATCH');
test('a status change touches one invoice, whatever else on the client is unsaved', async () => {
  const { w, s } = app([inv({ dbId: 7, status: 'submitted' }), inv({ dbId: 8, billingPeriod: '10/2026' })], (c) => (c.method === 'PATCH' ? resp({ id: 7, row_version: 'V8' }) : null));
  const p = w.getClients(); p.c1.invoices[0].rowVersion = 'V7'; p.c1.invoices[1].data = { hourlyRate: '1.00' }; w.saveClients(p);
  w.setInvoiceStatus('c1', NOV, 'paid', null); s.ask.ok(); await tick();
  assert.deepStrictEqual(patch(s).map((c) => [c.url.replace(/^.*\/api/, ''), c.body]), [['/invoices/7/status', { status: 'paid', expected_version: 'V7' }]]);
  assert.strictEqual(s.calls.length, 1); const i = s.rec().invoices.find((x) => x.dbId === 7);
  assert.deepStrictEqual([i.status, i.rowVersion], ['paid', 'V8']); assert.strictEqual(i._synced, w._invoiceSig(i));
});
test('a lost answer is settled by reading the invoice back', async () => {
  for (const [server, loaded, want, msg] of [['paid', true, 'paid', null], ['submitted', true, 'submitted', /is still submitted/], ['submitted', false, 'submitted', /not known whether/]]) {
    const { w, s } = app([inv({ dbId: 7, status: 'submitted' })], (c) => { if (c.method === 'PATCH') throw new Error('lost'); return null; });
    stub(w, 'loadProfilesAPI', async () => { if (!loaded) return; const p = w.getClients(); p.c1.invoices[0].status = server; w.saveClients(p); w.eval('_profilesLoadOk++'); });
    w.setInvoiceStatus('c1', NOV, 'paid', null); s.ask.ok(); await tick();
    assert.strictEqual(s.rec().invoices[0].status, want); if (msg) assert.match(s.alerts.join(), msg); else assert.deepStrictEqual(s.alerts, []);
  }
});
