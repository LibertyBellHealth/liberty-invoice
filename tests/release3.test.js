'use strict';
// Release 3 (ChatGPT code review): client SSN only when needed (M1), document upload retries (L1),
// no client name in lookup URLs (M6).
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const tick = () => new Promise((r) => setTimeout(r, 0));
const settle = async () => { for (let i = 0; i < 8; i++) await tick(); };
const ok = (body) => Promise.resolve({ ok: true, status: 200, json: () => Promise.resolve(body) });
const fail = (status) => Promise.resolve({ ok: false, status, json: () => Promise.resolve({}) });

function app() {
  const w = loadApp();
  resetStorage(w);
  w.eval('_savesInFlight = 0; _docUploadedOnce = Object.create(null);');
  w._showSaveStatus = () => {};
  w.showConfirm = () => {};
  return w;
}

test('the client list keeps only the SSN\'s last 4', async () => {
  const w = app();
  w.eval('spToken = "tok";');
  w.fetch = (url) => (/homecare-clients-with-invoices/.test(String(url))
    ? ok([{ id: 5, client_name: 'Jane Doe', ssn_last4: '6789', client_status: 'active', invoices: [] }]) : ok([]));
  await w.loadProfilesAPI(); await settle();
  const p = w.getProfiles()['Jane Doe'];
  assert.strictEqual(p.ssnLast4, '6789');
  assert.ok(!p.ssn, 'no full SSN should be on the client from a list load');
});

test('opening the SSN field fetches that one client\'s SSN, without making it an edit', async () => {
  const w = app();
  w.saveProfilesLS({ 'Jane Doe': { clientName: 'Jane Doe', _dbId: 5, ssnLast4: '6789', invoices: [] } });
  const urls = [];
  w.fetch = (url) => { urls.push(String(url)); return ok({ ssn: '123-45-6789' }); };
  const inp = w.document.createElement('input'); w.document.body.appendChild(inp);
  w._revealClientSsnField(inp, 'Jane Doe');
  await settle();
  assert.ok(urls.some((u) => /\/homecare-clients\/5\/ssn$/.test(u)), urls.join(' | '));
  assert.strictEqual(inp.value, '123-45-6789');
  assert.ok(!w.getProfiles()['Jane Doe'].ssn, 'revealing must not write the SSN into the profile');
  inp.remove();
});

test('a reveal that lands after the field was replaced writes nothing', async () => {
  const w = app();
  w.saveProfilesLS({ 'Jane Doe': { clientName: 'Jane Doe', _dbId: 5, ssnLast4: '6789', invoices: [] } });
  let release; w.fetch = () => new Promise((r) => { release = () => r({ ok: true, status: 200, json: () => Promise.resolve({ ssn: '123-45-6789' }) }); });
  const inp = w.document.createElement('input'); w.document.body.appendChild(inp);
  w._revealClientSsnField(inp, 'Jane Doe');
  inp.remove();                 // another client opened: the pane re-rendered
  release(); await settle();
  assert.strictEqual(inp.value, '');
});

test('a full backup carries each client\'s fetched SSN; a masked one only the last 4', async () => {
  const w = app();
  w.saveProfilesLS({
    'Jane Doe': { clientName: 'Jane Doe', _dbId: 5, ssnLast4: '6789', invoices: [] },
    'No Ssn': { clientName: 'No Ssn', _dbId: 6, invoices: [] },
    'Edited Here': { clientName: 'Edited Here', _dbId: 7, ssn: '987-65-4321', invoices: [] },
    'Broken': { clientName: 'Broken', _dbId: 8, ssnLast4: '1111', invoices: [] },
  });
  const urls = [];
  w.fetch = (url) => { urls.push(String(url)); return /\/8\/ssn$/.test(url) ? fail(500) : ok({ ssn: '123-45-6789' }); };
  const cs = await w._fetchClientSsnsForBackup();
  assert.deepStrictEqual(urls.map((u) => u.replace(/^.*homecare-clients\//, '')).sort(), ['5/ssn', '8/ssn']);
  const key = (n) => Object.keys(w.getClients()).find((k) => w.clientNameOf(k) === n);   // 7.13: by store key
  assert.strictEqual(cs.ssns[key('Jane Doe')], '123-45-6789');
  assert.strictEqual(cs.ssns[key('Edited Here')], '987-65-4321', 'an SSN edited this session wins');
  assert.deepStrictEqual(JSON.parse(JSON.stringify(cs.failed)), ['Broken']);

  const full = w._buildBackupPayload(true, {}, {}, cs.ssns);
  assert.strictEqual(full.clients[key('Jane Doe')].ssn, '123-45-6789');
  const masked = w._buildBackupPayload(false);
  assert.strictEqual(masked.clients[key('Jane Doe')].ssn, '***-**-6789');
  assert.ok(!JSON.stringify(masked).includes('987-65-4321'));
});

// Three files; the third fails the first time.
function uploadServer(w) {
  const s = { posts: [], failName: 'c.pdf', failOnce: true };
  w.fetch = (url, opt) => {
    if ((opt && opt.method) === 'POST' && /\/documents$/.test(String(url))) {
      const f = opt.body.get('file'); const name = String(f.name).replace(/^.*__/, '');
      s.posts.push(name);
      if (name === s.failName && s.failOnce) { s.failOnce = false; return fail(500); }
      return ok({ uploaded: [{ name }] });
    }
    return ok([]);
  };
  return s;
}
function pick(w, files) {
  const input = w.document.getElementById('hcDocFileInput') ||
    w.document.body.appendChild(Object.assign(w.document.createElement('input'), { id: 'hcDocFileInput', type: 'file' }));
  Object.defineProperty(input, 'files', { configurable: true, get: () => files });
  if (!w.document.getElementById('hcDocStatus')) w.document.body.insertAdjacentHTML('beforeend', '<div id="hcDocStatus"></div>');
  return input;
}

test('retrying a partly failed upload sends only the file that failed', async () => {
  const w = app();
  const s = uploadServer(w);
  const realGet = w.getHcClientId, realLoad = w.loadHcDocs;
  w.getHcClientId = () => '5'; w.loadHcDocs = () => {};
  const files = ['a.pdf', 'b.pdf', 'c.pdf'].map((n) => new w.File(['x' + n], n, { type: 'application/pdf', lastModified: 1 }));
  pick(w, files);
  await w.uploadHcDoc();
  assert.deepStrictEqual(s.posts, ['a.pdf', 'b.pdf', 'c.pdf']);
  assert.match(w.document.getElementById('hcDocStatus').textContent, /c\.pdf/);
  await w.uploadHcDoc();
  assert.deepStrictEqual(s.posts.slice(3), ['c.pdf'], 'the retry re-sent files that were already stored');
  // Everything is in: choosing the same files again is a deliberate new upload.
  await w.uploadHcDoc();
  assert.deepStrictEqual(s.posts.slice(4), ['a.pdf', 'b.pdf', 'c.pdf']);
  w.getHcClientId = realGet; w.loadHcDocs = realLoad;
});

test('the deleted-client lookup never puts the client\'s name in a URL', async () => {
  const w = app();
  w.saveProfilesLS({ 'Jane Doe': { clientName: 'Jane Doe', _dbId: 11, invoices: [] } });
  w._store.setItem('lhca_id_map', JSON.stringify({ 'Jane Doe': 11 }));
  w._askAboutDeletedClient = () => Promise.resolve(true);
  const urls = [];
  w.fetch = (url, opt) => {
    urls.push(String(url));
    if ((opt && opt.method) === 'POST') return JSON.parse(opt.body).id ? fail(404) : ok({ id: 88 });
    return ok([]);
  };
  await Promise.resolve(w.saveProfileSP('Jane Doe', w.getProfiles()['Jane Doe'], true)).catch(() => {});
  await settle();
  assert.ok(urls.some((u) => /homecare-clients$/.test(u)), 'the lookup should still run: ' + urls.join(' | '));
  assert.ok(!urls.some((u) => /Jane/.test(u)), 'a client name went into a URL: ' + urls.join(' | '));
});

test('the signing page takes the token out of the address bar and sends it in the body', () => {
  const src = require('fs').readFileSync(require('path').join(__dirname, '..', 'sign.html'), 'utf8');
  assert.match(src, /history\.replaceState\(null, '', window\.location\.pathname\)/);
  assert.match(src, /fetch\(API_BASE \+ '\/signing\/request', \{ method: 'POST'/);
});
