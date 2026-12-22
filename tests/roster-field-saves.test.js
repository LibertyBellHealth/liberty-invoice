'use strict';
// Caregiver, caseworker and supervisor saves send only the fields that changed. When someone else
// saved the same record meanwhile, the save merges if they changed other fields, and stops (with a
// message) if they changed the same ones. Runs against a fake server that keeps only what it is sent.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

function fakeServer(w, tables) {
  let ver = 0x100; const posts = [];
  const hex = () => (++ver).toString(16).padStart(16, '0');
  Object.values(tables).forEach((t) => Object.values(t).forEach((r) => { r.row_version_hex = hex(); }));
  const reply = (status, body) => Promise.resolve({ ok: status < 300, status, json: () => Promise.resolve(body) });
  w.fetch = (url, opt) => {
    const path = String(url).replace(w.API_BASE, '').split('?')[0].replace(/^\//, '');
    const t = tables[path];
    if (!t) return reply(200, []);
    if (!opt || !opt.method || opt.method === 'GET') return reply(200, Object.values(t).map((r) => ({ ...r })));
    const b = JSON.parse(opt.body); posts.push(b);
    const row = t[b.id];
    if (row && b.expected_version && b.expected_version !== row.row_version_hex) return reply(409, {});
    if (!row && b.expected_version) return reply(404, {});
    const out = row || (t[b.id] = { id: b.id });
    Object.keys(b).forEach((k) => { if (k !== 'expected_version') out[k] = b[k]; });
    out.row_version_hex = hex();
    return reply(200, { id: b.id, row_version: out.row_version_hex });
  };
  return { posts, bump: (path, id, changes) => { Object.assign(tables[path][id], changes); tables[path][id].row_version_hex = hex(); } };
}
function quiet(w) {
  w.showAlert = () => {}; w.showToast = () => {}; w.showConfirm = () => {};
  ['renderCaregiverGrid', 'renderCaseworkerList', 'updateStats', 'renderClientTable', 'refreshSupervisorDropdowns',
    '_restoreRouteAfterLoad'].forEach((f) => { w[f] = () => {}; });
}
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const CG = () => ({ caregivers: { cg1: { id: 'cg1', name: 'Dana Brook', first_name: 'Dana', last_name: 'Brook',
  phone: '313-555-0101', email: 'dana@example.com', status: 'active', pay_rate: '18', notes: 'Mornings only',
  no_birthday_email: false } } });

async function setupCg() {
  const w = loadApp(); resetStorage(w); quiet(w);
  const tables = CG(); const srv = fakeServer(w, tables);
  await w.loadCaregiversAPI();
  return { w, tables, srv };
}

test('a caregiver edit sends only the changed field', async () => {
  const { w, srv } = await setupCg();
  const cgs = w.getCaregivers(); cgs.cg1.phone = '313-555-0202'; w.saveCaregiversLS(cgs);
  await w.saveCaregiverAPI('cg1', w.getCaregivers().cg1, true);
  assert.deepStrictEqual(Object.keys(srv.posts[0]).sort(), ['expected_version', 'id', 'phone']);
});

test('nothing changed: no save is sent', async () => {
  const { w, srv } = await setupCg();
  await w.saveCaregiverAPI('cg1', w.getCaregivers().cg1, true);
  assert.strictEqual(srv.posts.length, 0);
});

test('a brand-new caregiver still sends every field', async () => {
  const w = loadApp(); resetStorage(w); quiet(w);
  const srv = fakeServer(w, { caregivers: {} });
  await w.saveCaregiverAPI('cg9', { name: 'New Person', phone: '313-555-0909', status: 'active' }, true);
  assert.ok(Object.keys(srv.posts[0]).length > 20);
  assert.ok(!('expected_version' in srv.posts[0]));
});

test('two people edit different fields of one caregiver: both edits are kept', async () => {
  const { w, tables, srv } = await setupCg();
  srv.bump('caregivers', 'cg1', { email: 'dana.b@example.com' });          // the other person's save
  const cgs = w.getCaregivers(); cgs.cg1.phone = '313-555-0202'; w.saveCaregiversLS(cgs);
  const res = await w.saveCaregiverAPI('cg1', w.getCaregivers().cg1, true).catch((e) => e);
  assert.ok(!(res instanceof Error), res && res.message);
  assert.strictEqual(tables.caregivers.cg1.phone, '313-555-0202');
  assert.strictEqual(tables.caregivers.cg1.email, 'dana.b@example.com', 'the other person\'s edit was overwritten');
  await wait(150);   // the follow-up reload brings their edit here too
  assert.strictEqual(w.getCaregivers().cg1.email, 'dana.b@example.com');
});

test('two people edit the SAME field: the second is stopped, nothing overwritten', async () => {
  const { w, tables, srv } = await setupCg();
  srv.bump('caregivers', 'cg1', { phone: '313-555-7777' });
  const cgs = w.getCaregivers(); cgs.cg1.phone = '313-555-0202'; w.saveCaregiversLS(cgs);
  const err = await w.saveCaregiverAPI('cg1', w.getCaregivers().cg1, true).then(() => null, (e) => e);
  assert.ok(err && err.isConflict, 'expected a conflict');
  assert.match(err.message, /same fields/);
  assert.strictEqual(tables.caregivers.cg1.phone, '313-555-7777');
});

test('an SSN typed during a clash is never re-sent automatically', async () => {
  const { w, srv } = await setupCg();
  srv.bump('caregivers', 'cg1', { email: 'other@example.com' });
  const cg = w.getCaregivers().cg1; cg.ssn = '900-00-0002';
  const err = await w.saveCaregiverAPI('cg1', cg, true).then(() => null, (e) => e);
  assert.ok(err && err.isConflict);
  assert.strictEqual(srv.posts.length, 1);
});

test('the saved base never holds the SSN or MI Login password', async () => {
  const { w } = await setupCg();
  const cg = w.getCaregivers().cg1; cg.ssn = '900-00-0003'; cg.miloginPassword = 'pw-123';
  await w.saveCaregiverAPI('cg1', cg, true);
  const stored = w._store.getItem('lhca_caregivers');
  assert.ok(stored.includes('Dana Brook'), 'read the wrong store');
  assert.ok(!/900-00-0003|pw-123/.test(stored));
});

test('caseworkers: different fields merge, the same field stops', async () => {
  const w = loadApp(); resetStorage(w); quiet(w);
  const tables = { caseworkers: { cw1: { id: 'cw1', name: 'Ann Leeds', agency: 'MDHHS Wayne', phone: '313-555-1000',
    email: 'ann@michigan.gov', notes: '' } } };
  const srv = fakeServer(w, tables);
  await w.loadCaseworkersAPI();
  srv.bump('caseworkers', 'cw1', { agency: 'MDHHS Oakland' });
  let cw = w.getCaseworkers().find((c) => c.id === 'cw1'); cw.email = 'a.leeds@michigan.gov';
  await w.saveCaseworkerAPI(cw, true);
  assert.deepStrictEqual(Object.keys(srv.posts[0]).sort(), ['email', 'expected_version', 'id']);
  assert.strictEqual(tables.caseworkers.cw1.agency, 'MDHHS Oakland');
  assert.strictEqual(tables.caseworkers.cw1.email, 'a.leeds@michigan.gov');
  await wait(150);
  srv.bump('caseworkers', 'cw1', { phone: '313-555-2000' });
  cw = w.getCaseworkers().find((c) => c.id === 'cw1'); cw.phone = '313-555-3000';
  const err = await w.saveCaseworkerAPI(cw, true).then(() => null, (e) => e);
  assert.ok(err && err.isConflict);
  assert.strictEqual(tables.caseworkers.cw1.phone, '313-555-2000');
});

test('supervisors: the name is always sent, other fields only when changed', async () => {
  const w = loadApp(); resetStorage(w); quiet(w);
  const tables = { supervisors: { s1: { id: 's1', name: 'Pat Reed', title: 'Ms.', phone: '313-555-7000', email: 'pat@michigan.gov', notes: '' } } };
  const srv = fakeServer(w, tables);
  await w.loadSupervisorsAPI();
  srv.bump('supervisors', 's1', { phone: '313-555-7100' });
  const sup = w.getSupervisors().s1; sup.email = 'p.reed@michigan.gov';
  await w.saveSupervisorAPI(sup);
  assert.deepStrictEqual(Object.keys(srv.posts[0]).sort(), ['email', 'expected_version', 'id', 'name']);
  assert.strictEqual(tables.supervisors.s1.phone, '313-555-7100');
  assert.strictEqual(tables.supervisors.s1.email, 'p.reed@michigan.gov');
});

test('the caseworker form saves with the version, so it cannot overwrite a newer edit', async () => {
  const w = loadApp(); resetStorage(w); quiet(w);
  const tables = { caseworkers: { cw1: { id: 'cw1', name: 'Ann Leeds', first_name: 'Ann', last_name: 'Leeds', org: 'MDHHS',
    agency: 'MDHHS Wayne', phone: '313-555-1000', email: 'ann@michigan.gov', fax: '', notes: '' } } };
  const srv = fakeServer(w, tables);
  await w.loadCaseworkersAPI();
  w.hideCaseworkerForm = () => {};
  const IDS = ['cw-editing-id', 'cw-first-name', 'cw-middle-name', 'cw-last-name', 'cw-nickname', 'cw-title',
    'cw-agency', 'cw-org', 'cw-phone', 'cw-fax', 'cw-email', 'cw-street', 'cw-city', 'cw-state', 'cw-zip', 'cw-county', 'cw-notes'];
  IDS.forEach((i) => { const e = w.document.getElementById(i); if (e) e.remove(); });
  {
    w.document.body.insertAdjacentHTML('beforeend', ['cw-editing-id', 'cw-first-name', 'cw-middle-name', 'cw-last-name', 'cw-nickname', 'cw-title',
      'cw-agency', 'cw-org', 'cw-phone', 'cw-fax', 'cw-email', 'cw-street', 'cw-city', 'cw-state', 'cw-zip', 'cw-county', 'cw-notes']
      .map((i) => `<input id="${i}">`).join(''));
  }
  const set = (i, v) => { w.document.getElementById(i).value = v; };
  set('cw-editing-id', 'cw1'); set('cw-first-name', 'Ann'); set('cw-last-name', 'Leeds'); set('cw-org', 'MDHHS'); set('cw-agency', 'MDHHS Wayne');
  set('cw-phone', '313-555-1000'); set('cw-email', 'ann@michigan.gov'); set('cw-fax', '313-555-4444');
  srv.bump('caseworkers', 'cw1', { phone: '313-555-9999' });   // someone else, meanwhile
  w.saveCaseworker();
  await wait(200);
  assert.ok(srv.posts.length >= 1, 'the form did not save');
  assert.ok(srv.posts[0].expected_version, 'the form saved without a version');
  assert.strictEqual(tables.caseworkers.cw1.phone, '313-555-9999', 'the other person\'s phone was overwritten');
  assert.strictEqual(tables.caseworkers.cw1.fax, '313-555-4444');
});
