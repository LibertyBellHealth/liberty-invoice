'use strict';
// Release 7.12: invoices and billing work on the client's store key. With two clients of the same
// name, every invoice is created, changed, sent, generated and undone for the person it belongs to,
// and the save's follow-up writes land on that person. The duplicate-name block stays on; these tests
// put duplicates in directly.
const { test, afterEach } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage, serverSaved } = require('./harness');

const restore = [];
function stub(w, name, fn) { restore.push([w, name, w[name]]); w[name] = fn; }
afterEach(() => { while (restore.length) { const [w, n, f] = restore.pop(); w[n] = f; } });
const tick = (ms = 20) => new Promise((r) => setTimeout(r, ms));
const raw = (w) => JSON.parse(w._store.getItem('lhca_clients') || '{}');
const eq = (a, b) => assert.deepStrictEqual(JSON.parse(JSON.stringify(a)), b);
const fire = (w, el, attr) => new w.Function(el.getAttribute(attr || 'onclick')).call(el);
const json = (body, status) => ({ ok: (status || 200) < 400, status: status || 200,
  json: () => Promise.resolve(body), text: () => Promise.resolve(JSON.stringify(body)) });
const P = '11/2026';
const inv = (dbId, extra) => Object.assign({ billingPeriod: P, status: 'draft', dbId, rowVersion: 'r' + dbId, savedAt: '11/30/2026, 9:00:00 AM', data: { svcHH: '10' } }, extra || {});
const per = (w, k) => (raw(w)[k].invoices || []).filter((i) => i.billingPeriod === P);

// Two Jane Does (ids 7 and 8, invoices 70 and 80) and a Bo (9), on one caseworker. Jane Doe's id-map
// entry points at 7, as the old name map would.
function app(extra) {
  const w = loadApp(); resetStorage(w);
  w.eval("activeProfileName=null; _activeKey=null; _savesInFlight=0; activeFormClientName='';");
  const s = { alerts: [], saves: [], audits: [], posts: [], dels: [] };
  stub(w, 'showAlert', (m) => s.alerts.push(String(m)));
  stub(w, 'showToast', () => {}); stub(w, 'logActivity', () => {}); stub(w, 'updateStats', () => {});
  stub(w, 'renderOverviewPane', () => {}); stub(w, 'renderInvHistory', () => {});
  stub(w, 'addAuditEntry', (n, a, id) => s.audits.push({ name: n, action: a, id }));
  stub(w, 'showConfirm', (m, ok, o) => { s.confirm = String(m); s.ok = ok; s.opts = o; });
  stub(w, 'isInvoiceAdmin', () => true);
  const auth = { hours: '10', minutes: '0', effectiveDate: '11/01/2026', reassessDate: '05/01/2027', rate: '27.00', tasks: [] };
  const base = { clientStatus: 'active', startDate: '2025-01-01', caseworkerId: 'cw1', authorization: auth };
  const c = {
    c7: Object.assign({}, base, { _name: 'Jane Doe', clientName: 'Jane Doe', _dbId: 7, medicaidId: '1111', _rowVersion: 'v7', invoices: [inv(70)] }),
    c8: Object.assign({}, base, { _name: 'Jane Doe', clientName: 'Jane Doe', _dbId: 8, medicaidId: '2222', _rowVersion: 'v8', invoices: [inv(80)] }),
    c9: Object.assign({}, base, { _name: 'Bo Ray', clientName: 'Bo Ray', _dbId: 9, medicaidId: '3333', invoices: [] }),
  };
  Object.keys(extra || {}).forEach((k) => Object.assign(c[k], extra[k]));
  w._store.setItem('lhca_clients', JSON.stringify(c));
  w._store.setItem('lhca_id_map', JSON.stringify({ 'Jane Doe': 7, 'Bo Ray': 9 }));
  w.saveCaseworkersLS([{ id: 'cw1', name: 'Casey', email: 'casey@example.com' }]);
  w._profilesCache = null;
  return { w, s };
}
const open = (w, key) => w.eval("activeProfileName=clientNameOf('" + key + "'); _activeKey='" + key + "';");
function serverStub(w, s, handler) {
  stub(w, 'fetch', (url, o) => {
    url = String(url); const body = o && o.body ? JSON.parse(o.body) : null;
    if (o && o.method === 'DELETE') { s.dels.push(url); return Promise.resolve(json({})); }
    if (body) s.posts.push({ url, body });
    const r = handler && handler(url, body, o);
    if (r) return Promise.resolve(r);
    if (/\/invoices$/.test(url)) return Promise.resolve(json({ id: body.id || 81, row_version: 'iv2' }));
    return Promise.resolve(json({ id: body && body.id, row_version: 'v2' }));
  });
}

// ── The save itself ─────────────────────────────────────────────────────────────────────────────
test('a save writes its new row version and sync marks back onto that twin only', async () => {
  const { w, s } = app(); serverStub(w, s);
  const r = w.getClients().c8; r.city = 'Lansing';
  await w.saveProfileSP('Jane Doe', r);
  eq([raw(w).c8._rowVersion, raw(w).c7._rowVersion], ['v2', 'v7']);
  eq(s.posts.filter((p) => /homecare-clients$/.test(p.url)).map((p) => p.body.id), [8]);
});

test('a failed save marks that twin unsaved, not the other', async () => {
  const { w, s } = app(); serverStub(w, s, (url) => (/homecare-clients$/.test(url) ? json({ error: 'down' }, 500) : null));
  const r = w.getClients().c8; r.city = 'Lansing';
  await w.saveProfileSP('Jane Doe', r).catch(() => {});
  await tick();
  eq([!!raw(w).c8._unsaved, !!raw(w).c7._unsaved], [true, false]);
});

test('a twin with no id of its own is never saved onto the other twin\'s row', async () => {
  const { w, s } = app({ c8: { _dbId: undefined, _rowVersion: undefined, invoices: [] } });
  serverStub(w, s, (url, body) => (/homecare-clients$/.test(url) ? json({ id: 99, row_version: 'n1' }) : null));
  await w.saveProfileSP('Jane Doe', w.getClients().c8);
  const sent = s.posts.find((p) => /homecare-clients$/.test(p.url)).body;
  assert.ok(!sent.id, 'created as new, not sent as id 7');
  eq([raw(w).c8._dbId, raw(w).c7._dbId], [99, 7]);
});

test('restoring a deleted twin never adopts the row the other twin holds', async () => {
  const { w, s } = app();
  stub(w, '_askAboutDeletedClient', () => Promise.resolve(true));
  let created = 0;
  serverStub(w, s, (url, body, o) => {
    if (/homecare-clients$/.test(url) && (!o || !o.method)) return json([{ id: 7, client_name: 'Jane Doe' }]);
    if (/homecare-clients$/.test(url) && body && body.id === 8) return json({ error: 'gone' }, 404);
    if (/homecare-clients$/.test(url) && body && !body.id) { created++; return json({ id: 108, row_version: 'n1' }); }
    return null;
  });
  const r = w.getClients().c8; r.city = 'Lansing';
  await w.saveProfileSP('Jane Doe', r).catch(() => {});
  await tick();
  eq([created, raw(w).c8._dbId, raw(w).c7._dbId], [1, 108, 7]);
});

test('leaving a deleted twin deleted drops only that twin', () => {
  const { w } = app(); open(w, 'c8');
  stub(w, 'navHome', () => {});
  w._dropDeletedClient('c8');
  eq(Object.keys(raw(w)).sort(), ['c7', 'c9']);
  eq([w.eval('_activeKey'), w.getIdMap()['Jane Doe']], [null, 7]);
});

test('invoice sync files the twin\'s invoices under its own id and writes their ids back to it', async () => {
  const { w, s } = app({ c8: { invoices: [{ billingPeriod: '12/2026', status: 'draft', savedAt: 'x', data: {} }] } });
  serverStub(w, s);
  await w.syncNewInvoices('Jane Doe', w.getClients().c8);
  eq(s.posts.filter((p) => /\/invoices$/.test(p.url)).map((p) => p.body.homecare_client_id), [8]);
  eq([raw(w).c8.invoices[0].dbId, raw(w).c7.invoices.length], [81, 1]);
});

test('a send result updates a twin hidden from the name view', () => {
  const { w } = app();
  w.applyInvoiceSendRows([{ id: 80, status: 'submitted', send_state: 'sent', row_version: 'z' }]);
  eq([per(w, 'c8')[0].status, per(w, 'c7')[0].status], ['submitted', 'draft']);
});

// ── The invoice page ───────────────────────────────────────────────────────────────────────────
test('saving an invoice on a twin\'s page saves it to that twin, through an overwrite prompt and a rename', async () => {
  const { w, s } = app(); serverStub(w, s); open(w, 'c8');
  w.document.body.insertAdjacentHTML('beforeend', '<input id="billingPeriod"><button id="saveInvoiceBtn"></button><div id="dupWarning"></div>');
  w.document.getElementById('billingPeriod').value = P;
  stub(w, 'captureFullInvoice', () => ({ svcHH: '12' }));
  w.saveInvoiceToClient();
  assert.match(s.confirm, /already exists/);
  const c = raw(w); c.c8._name = 'Jane Q Doe'; c.c8.clientName = 'Jane Q Doe';   // renamed elsewhere meanwhile
  w._store.setItem('lhca_clients', JSON.stringify(c)); w._profilesCache = null;
  s.ok(); await tick();
  eq([per(w, 'c8')[0].data.svcHH, per(w, 'c7')[0].data.svcHH], ['12', '10']);
  eq(s.audits.map((a) => a.id), [8]);
});

test('a status change on a twin\'s history changes that twin\'s invoice', async () => {
  const { w, s } = app(); serverStub(w, s); open(w, 'c8');
  const sel = w.document.createElement('select'); sel.innerHTML = '<option value="paid">p</option>'; sel.dataset.idx = '0'; sel.value = 'paid';
  w.changeInvStatus(sel);
  open(w, 'c7');   // another client opened while the dialog is up
  s.ok(); await tick();
  eq([per(w, 'c8')[0].status, per(w, 'c7')[0].status], ['paid', 'draft']);
});

test('a refused status change is put back on that twin', async () => {
  const { w, s } = app();
  serverStub(w, s, (url) => (/homecare-clients$/.test(url) || /\/invoices$/.test(url) ? json({ error: 'no' }, 500) : null));
  w.setInvoiceStatus('c8', P, 'paid', null);
  s.ok(); await tick(50);
  eq([per(w, 'c8')[0].status, per(w, 'c7')[0].status], ['draft', 'draft']);
});

test('the all-invoices list keeps twins\' invoices apart', async () => {
  const { w, s } = app(); serverStub(w, s);
  w.document.body.insertAdjacentHTML('beforeend', '<div id="allInvoicesModal"><div id="allInvModalTitle"></div><div id="allInvModalSubtitle"></div><div id="allInvModalList"></div></div>');
  w.openAllInvoicesModal('all');
  const sels = Array.from(w.document.querySelectorAll('#allInvModalList select'));
  eq(sels.map((x) => x.getAttribute('data-client')).sort(), ['c7', 'c8']);
  const s8 = sels.find((x) => x.getAttribute('data-client') === 'c8'); s8.value = 'submitted';
  w.changeInvStatusFromList(s8); s.ok(); await tick();
  eq([per(w, 'c8')[0].status, per(w, 'c7')[0].status], ['submitted', 'draft']);
  stub(w, 'navInvoice', () => {});
  w.openInvFromModal('c8', P);
  assert.strictEqual(w.eval('_activeKey'), 'c8');
});

test('an invoice note goes to the invoice it was written for, after the list re-sorts', () => {
  const { w, s } = app(); serverStub(w, s); open(w, 'c8');
  let cb; stub(w, 'showPrompt', (m, cur, fn) => { cb = fn; });
  w.promptInvNote(0);
  const c = raw(w); c.c8.invoices.unshift(inv(82, { billingPeriod: '12/2026' }));
  w._store.setItem('lhca_clients', JSON.stringify(c)); w._profilesCache = null;
  open(w, 'c7');
  cb('called caseworker');
  eq([per(w, 'c8')[0].invoiceNote, raw(w).c8.invoices[0].invoiceNote || '', per(w, 'c7')[0].invoiceNote || ''], ['called caseworker', '', '']);
});

test('deleting an invoice deletes the twin\'s, even if the other twin is opened during the dialog', async () => {
  const { w, s } = app(); serverStub(w, s); open(w, 'c8');
  w.deleteInv(0);
  open(w, 'c7');
  s.ok(); await tick();
  eq([s.dels.map((u) => u.split('/').pop()), per(w, 'c8').length, per(w, 'c7').length], [['80?expected_version=r80'], 0, 1]);
  eq(s.audits.map((a) => a.id), [8]);
});

test('a first invoice from the authorization lands on that twin after the proration question', async () => {
  const { w, s } = app({ c8: { invoices: [], startDate: '2026-11-15', authorization: { hours: '10', minutes: '0', effectiveDate: '11/15/2026', rate: '27.00', tasks: [] } } });
  serverStub(w, s); open(w, 'c8');
  stub(w, 'renderAuthPane', () => {}); stub(w, 'switchTab', () => {});
  w.createFirstInvoiceFromAuth();
  assert.match(s.confirm, /partial/);
  open(w, 'c7');
  s.ok(); await tick();
  eq([per(w, 'c8').length, per(w, 'c7').length], [1, 1]);
  eq(per(w, 'c7')[0].dbId, 70);
});

test('Email Worker on a twin saves, reserves and sends that twin\'s invoice', async () => {
  const { w, s } = app(); open(w, 'c8');
  ['clientName', 'billingPeriod', 'worker'].forEach((id) => {
    if (!w.document.getElementById(id)) w.document.body.insertAdjacentHTML('beforeend', '<input id="' + id + '">');
  });
  if (!w.document.getElementById('sendEmailInvBtn')) w.document.body.insertAdjacentHTML('beforeend', '<button id="sendEmailInvBtn"></button>');
  w.document.getElementById('clientName').value = 'Jane Doe';
  w.document.getElementById('billingPeriod').value = P;
  stub(w, 'validateInvoiceForSend', () => []); stub(w, 'captureFullInvoice', () => ({ svcHH: '10', medicaidId: '2222' }));
  stub(w, 'captureInvoicePDF', async () => 'PDF'); stub(w, 'logEmailSend', () => {});
  w.spToken = 'token';
  serverStub(w, s, (url, body) => {
    if (/graph\.microsoft/.test(url)) return json({}, 202);
    if (/\/send-claim$/.test(url)) { s.claimed = body.invoice_ids; return json({ claimed: body.invoice_ids }); }
    if (/\/send-result$/.test(url)) return json({ updated: s.claimed.map((id) => ({ id, status: 'submitted', send_state: 'sent' })) });
    return null;
  });
  await w.sendEmail();
  eq([s.claimed, per(w, 'c8')[0].status, per(w, 'c7')[0].status], [[80], 'submitted', 'draft']);
});

// ── Billing ─────────────────────────────────────────────────────────────────────────────────────
test('the billing page has a row per twin, each opening and generating its own', () => {
  const { w } = app({ c7: { invoices: [] }, c8: { invoices: [] } });
  const rows = w._billingRows(P);
  eq(rows.map((r) => r.key + ':' + r.name + ':' + r.canGen), ['c9:Bo Ray:true', 'c7:Jane Doe:true', 'c8:Jane Doe:true']);
  stub(w, 'navInvoice', () => {});
  w.billingOpenInvoice('c8', P);
  assert.strictEqual(w.eval('_activeKey'), 'c8');
  let got = null; stub(w, '_doAutoGenerateInvoices', (e) => { got = e; });
  w.eval("_billPeriod='" + P + "'");
  w.billingGenerateOne('c8');
  eq(got.map((e) => e.key), ['c8']);
});

test('auto-generate makes one invoice per twin, and undo removes each from its own twin', async () => {
  const { w, s } = app({ c7: { invoices: [] }, c8: { invoices: [] }, c9: { clientStatus: 'lost' } });
  serverStub(w, s);
  stub(w, 'saveProfileSP', (n, d) => { s.saves.push(d._dbId); return Promise.resolve(); });
  stub(w, 'renderUndoBanner', () => {}); stub(w, 'previewMonthlyInvoices', () => {});
  w._doAutoGenerateInvoices(w.findClientsEligibleForAutoGen(P), P);
  await tick();
  eq([per(w, 'c7').length, per(w, 'c8').length, s.saves.sort()], [1, 1, [7, 8]]);
  const c = raw(w); Object.assign(c.c8.invoices[0], { dbId: 801, rowVersion: 'r801' }); Object.assign(c.c7.invoices[0], { dbId: 701, rowVersion: 'r701' });
  w._store.setItem('lhca_clients', JSON.stringify(c)); w._profilesCache = null;
  const batch = w._getAutoGenUndoStack()[0];
  eq(batch.invoices.map((r) => r.clientId).sort(), [7, 8]);
  w.undoAutoGenBatch(batch.id); s.ok(); await tick();
  eq([s.dels.map((u) => u.split('/').pop()).sort(), per(w, 'c7').length, per(w, 'c8').length], [['701?expected_version=r701', '801?expected_version=r801'], 0, 0]);
});

test('an undo record from before 7.12 (name only) still finds its client', () => {
  const { w } = app({ c8: { _name: 'Ann Lee', clientName: 'Ann Lee' } });
  const st = w._autoGenBatchStatus({ period: P, invoices: [{ clientName: 'Ann Lee', invoiceId: 'x', dataHash: null }] });
  eq(st.ok, 1);
});

test('the monthly send attaches each twin\'s own invoice under a distinct file name', async () => {
  const { w, s } = app();
  w.document.body.insertAdjacentHTML('beforeend', '<div id="page-invoice" class="page"></div>');
  serverSaved(w);
  stub(w, '_refreshBillingData', async () => true);
  stub(w, 'validateInvoiceForSend', () => []); stub(w, 'logEmailSend', () => {}); stub(w, 'closeMonthlyInvModal', () => {});
  const caps = [];
  stub(w, 'loadInvoiceForCapture', async (ref, i) => { caps.push(w._recOf(ref).medicaidId + ':' + i.dbId); });
  stub(w, 'captureInvoicePDF', async () => 'PDF');
  stub(w, 'claimInvoiceSend', async (items) => { s.claimed = items.map((x) => x.id); s.pins = items; return { ok: true, attemptId: 'a1' }; });
  stub(w, 'recordInvoiceSend', async () => s.claimed.map((id) => ({ id, status: 'submitted', send_state: 'sent' })));
  stub(w, 'sendMailWithPDF', async (to, subj, body, atts) => { s.files = atts.map((a) => a.name); return { ok: true }; });
  await w._doMonthlyEmailSendInner('casey@example.com', 'Casey', P, [{ key: 'c7', name: 'Jane Doe' }, { key: 'c8', name: 'Jane Doe' }], 0, [], []);
  eq([caps, s.claimed], [['1111:70', '2222:80'], [70, 80]]);
  eq(s.pins, [{ id: 70, version: 'r70', client_version: 'v7' }, { id: 80, version: 'r80', client_version: 'v8' }]);
  assert.strictEqual(new Set(s.files).size, 2, s.files.join());
  eq([per(w, 'c7')[0].status, per(w, 'c8')[0].status], ['submitted', 'submitted']);
});

test('the send preview and Send All carry each twin\'s key', () => {
  const { w } = app();
  const target = w.document.createElement('div'); stub(w, 'validateInvoiceForSend', () => []);
  w._previewMonthlyInvoicesRender(P, target, true);
  const btn = Array.from(target.querySelectorAll('button')).find((b) => /sendMonthlyEmail/.test(b.getAttribute('onclick') || ''));
  let got = null; stub(w, 'sendMonthlyEmail', (e, n, clients) => { got = clients; });
  w.spToken = 'token'; fire(w, btn);
  eq(got.map((c) => c.key).sort(), ['c7', 'c8']);
});

test('previewing a twin\'s invoice prints that twin', async () => {
  const { w } = app();
  w.document.body.insertAdjacentHTML('beforeend', '<div id="page-invoice" class="page"></div>');
  let got = null; stub(w, 'loadInvoiceForCapture', async (ref, i) => { got = w._recOf(ref).medicaidId + ':' + i.dbId; throw new Error('stop'); });
  await w.previewClientInvoice('c8', P);
  assert.strictEqual(got, '2222:80');
});

// ── State forms ────────────────────────────────────────────────────────────────────────────────
test('the state-form picker lists each twin with its Medicaid ID, and fills from that twin', () => {
  const { w } = app();
  w.document.body.insertAdjacentHTML('beforeend', '<select id="formClientSelect"></select>');
  w.renderFormsClientDropdown();
  const opts = Array.from(w.document.querySelectorAll('#formClientSelect option')).slice(1).map((o) => o.value + '=' + o.textContent);
  eq(opts, ['c9=Bo Ray', 'c7=Jane Doe (1111)', 'c8=Jane Doe (2222)']);
  const d = w._buildFormDataDict('c8');
  assert.ok(JSON.stringify(d).includes('2222') && !JSON.stringify(d).includes('1111'));
});

test('invoice sync for the first twin files under its own id, not the name map\'s', async () => {
  const { w, s } = app({ c7: { invoices: [{ billingPeriod: '12/2026', status: 'draft', savedAt: 'x', data: {} }] } });
  serverStub(w, s);
  await w.syncNewInvoices('Jane Doe', w.getClients().c7);
  eq(s.posts.filter((p) => /\/invoices$/.test(p.url)).map((p) => p.body.homecare_client_id), [7]);
});

test('saving over a twin\'s submitted invoice asks first, even when the other twin has none', () => {
  const { w, s } = app({ c7: { invoices: [] }, c8: { invoices: [inv(80, { status: 'submitted' })] } });
  serverStub(w, s); open(w, 'c8');
  w.document.body.insertAdjacentHTML('beforeend', '<input id="billingPeriod"><button id="saveInvoiceBtn"></button><div id="dupWarning"></div>');
  w.document.getElementById('billingPeriod').value = P;
  stub(w, 'captureFullInvoice', () => ({ svcHH: '12' }));
  w.saveInvoiceToClient();
  assert.match(s.confirm || '', /already been submitted/);
  eq(per(w, 'c8')[0].data.svcHH, '10');
});

test('an undo record finds its client by id after the client\'s key changed', () => {
  const { w } = app();
  const st = w._autoGenBatchStatus({ period: P, invoices: [{ clientName: 'Jane Doe', clientKey: 'n_old', clientId: 8, invoiceId: 'x', dataHash: null }] });
  eq(st.ok, 1);
});
