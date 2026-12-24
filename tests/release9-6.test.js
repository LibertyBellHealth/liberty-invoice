'use strict';
// Release 9.6: the idle lock really locks, one Microsoft account is used for everything, and a signing link
// goes where the server says the caregiver is.
const { test } = require('node:test');
const assert = require('node:assert');
const fs = require('fs'), path = require('path');
const { JSDOM } = require('jsdom');
const { loadApp, resetStorage } = require('./harness');
const tick = (ms) => new Promise((r) => setTimeout(r, ms || 0));
const TOMMY = { homeAccountId: 'h1', username: 'tommy@mybellcare.com' }, PAUL = { homeAccountId: 'h2', username: 'paul@mybellcare.com' }, HOME = { homeAccountId: 'h3', username: 'me@gmail.com' };

let real;
// A page with something on it, and a pretend Microsoft sign-in. accounts: the remembered ones; back: a redirect answer.
function page(accounts, back) {
  const w = loadApp(); resetStorage(w);
  real = real || { load: w.loadProfilesAPI };
  w.eval("clearTimeout(_sessionTimer); clearTimeout(_sessionWarnTimer); clearTimeout(_apiTokenTimer); _acct = null; spToken = null; _apiToken = null; _activeAt = 0; _locking = false;");
  w.document.body.innerHTML = '<div id="loginWall" style="display:flex"><div id="loginWallMsg"></div><button id="loginWallBtn"></button></div>' +
    '<div id="app"><input type="hidden" value="123456789"><input id="x" value="secret"><a title="Ann Lee">Ann Lee</a></div>';
  const s = { calls: [], loads: 0, reloads: 0, silent: async (q) => ({ accessToken: 'tok-' + q.account.homeAccountId }) };
  w.loadProfilesAPI = () => { s.loads++; }; w._reloadPage = () => { s.reloads++; }; w.maybeAutoBackupOneDrive = () => {};
  const log = (n) => async (q) => { s.calls.push([n, q || {}]); };
  s.msal = { initialize: async () => {}, handleRedirectPromise: async () => back || null, getAllAccounts: () => accounts, loginRedirect: log('login'), logoutRedirect: log('logout'),
    acquireTokenRedirect: log('redirect'), logoutPopup: log('popup'), acquireTokenSilent: (q) => { s.calls.push(['silent', q]); return s.silent(q); } };
  w.msal = { PublicClientApplication: function () { return s.msal; } };
  s.named = (n) => s.calls.filter((c) => c[0] === n).map((c) => c[1]);
  s.wall = () => w.document.getElementById('loginWall').style.display;
  s.start = async () => { w.initMSAL(); await tick(5); };
  s.ago = (min) => { w.eval('_activeAt = 0'); w.localStorage.setItem('lhca_active', String(Date.now() - min * 60000)); };
  return { w, s };
}
const locked = (w) => w.localStorage.getItem('lhca_locked');

test('idle past the limit: the page is emptied, the lock survives a reload, and only a new sign-in opens it', async () => {
  const { w, s } = page([TOMMY]); await s.start();
  assert.deepStrictEqual([s.loads, s.wall(), locked(w)], [1, 'none', null]);
  w.saveClients({ k: { _name: 'Ann Lee' } }); w.eval("_asstMessages = [{ role: 'user', content: 'Ann' }]");
  s.ago(46); assert.strictEqual(w._checkIdle(), true);
  assert.deepStrictEqual([s.wall(), locked(w), s.reloads, w.eval('spToken'), w.eval('_apiToken')], ['flex', 'idle', 1, null, null]);
  assert.ok(!w.document.getElementById('app'), 'the page still held client details'); assert.ok(!/Ann|secret|1234/.test(w.document.body.innerHTML));
  assert.strictEqual(w.eval('_asstMessages.length'), 0); assert.strictEqual(w._store.keys().length, 0);
  assert.match(w.document.getElementById('loginWallMsg').textContent, /45 minutes/);
  // The reload: Microsoft still remembers the account, and that is not enough.
  const n = s.calls.length; w.eval('_acct = null'); await s.start();
  assert.deepStrictEqual([s.loads, s.calls.length, s.wall()], [1, n, 'flex']);
  w.signIn(); assert.strictEqual(s.named('login')[0].prompt, 'login');
  s.msal.handleRedirectPromise = async () => ({ accessToken: 'g', scopes: ['Mail.Send'], account: TOMMY }); await s.start();
  assert.deepStrictEqual([s.loads, locked(w), s.wall()], [2, null, 'none']);
});
test('the server token alone starts the clock', async () => {
  const { w, s } = page([TOMMY], { accessToken: 'api', scopes: ['api://x/user_impersonation'], account: TOMMY });
  s.silent = async () => { throw new Error('no mail token'); }; await s.start();
  assert.deepStrictEqual([w.eval('spToken'), w.eval('_apiToken'), s.loads], [null, 'api', 1]);
  s.ago(46); assert.strictEqual(w._checkIdle(), true); assert.strictEqual(w.eval('_apiToken'), null);
});
test('work in another tab keeps this one open; a click after a sleep locks instead of extending', async () => {
  const { w, s } = page([TOMMY]); await s.start();
  s.ago(10); assert.strictEqual(w._checkIdle(), false); assert.strictEqual(locked(w), null);
  s.ago(500); w.document.getElementById('x').dispatchEvent(new w.Event('click', { bubbles: true }));
  assert.strictEqual(locked(w), 'idle');
  const b = page([TOMMY]); await b.s.start(); b.w.document.getElementById('x').dispatchEvent(new w.Event('click', { bubbles: true }));
  assert.strictEqual(locked(b.w), null); assert.ok(Date.now() - Number(b.w.localStorage.getItem('lhca_active')) < 2000);
  b.w.localStorage.clear(); assert.strictEqual(b.w._checkIdle(), false, 'a cleared browser store is not idleness');
  b.w.eval('_activeAt = 0'); assert.strictEqual(b.w._checkIdle(), false, 'no record at all is not idleness either');
  b.w.dispatchEvent(Object.assign(new w.Event('storage'), { key: 'lhca_locked', newValue: 'out' })); assert.deepStrictEqual([b.s.wall(), locked(b.w), b.s.reloads], ['flex', 'out', 1]);
});
test('a token that arrives after the lock is dropped, and does not start a sign-in', async () => {
  for (const ok of [true, false]) {
    const { w, s } = page([TOMMY]); await s.start(); let done;
    s.silent = () => new Promise((a, b) => { done = () => (ok ? a({ accessToken: 'late' }) : b(new Error('x'))); });
    w.refreshApiToken(); w._lockApp('idle'); done(); await tick(5);
    assert.strictEqual(w.eval('_apiToken'), null); assert.strictEqual(s.named('redirect').length, 0);
  }
  const { w, s } = page([TOMMY]); let done; s.silent = () => new Promise((a) => { done = () => a({ accessToken: 'late' }); });
  await s.start(); w._lockApp('out'); done(); await tick(5); assert.deepStrictEqual([w.eval('spToken'), s.loads, s.wall()], [null, 0, 'flex']);
  const c = page([TOMMY]); let n = 0, fin; c.s.silent = async () => (++n === 1 ? { accessToken: 'g' } : new Promise((a) => { fin = () => a({ accessToken: 'late' }); }));
  await c.s.start(); c.w._lockApp('idle'); fin(); await tick(5); assert.deepStrictEqual([c.s.loads, c.s.wall()], [0, 'flex'], 'locked between the two tokens');
});
test('one account for every token: the one that signed in, not the first in the list', async () => {
  let p = page([PAUL, TOMMY], { accessToken: 'g', scopes: ['Mail.Send'], account: TOMMY }); await p.s.start();
  assert.strictEqual(p.w.currentUserEmail(), 'tommy@mybellcare.com'); assert.ok(p.s.named('silent').length && p.s.named('silent').every((q) => q.account === TOMMY));
  const acct = p.w.localStorage.getItem('lhca_acct'); p = page([PAUL, TOMMY]); p.w.localStorage.setItem('lhca_acct', acct); await p.s.start();
  assert.strictEqual(p.w.currentUserEmail(), 'tommy@mybellcare.com', 'remembered after a reload');
  p.w.localStorage.removeItem('lhca_acct'); assert.strictEqual(p.w.currentUserEmail(), 'tommy@mybellcare.com', 'kept while the page is open');
  p = page([PAUL, TOMMY]); await p.s.start(); assert.deepStrictEqual([p.s.loads, p.s.wall()], [0, 'flex'], 'two and none chosen: ask'); p.w.signIn(); assert.strictEqual(p.s.named('login')[0].prompt, 'select_account');
  p = page([HOME, PAUL]); await p.s.start(); assert.strictEqual(p.w.currentUserEmail(), 'paul@mybellcare.com');
  p = page([HOME]); await p.s.start(); assert.deepStrictEqual([p.s.loads, p.s.named('logout')[0].account], [0, HOME]);
});
test('sign-out says when Microsoft did not finish, and the app stays shut either way', async () => {
  const { w, s } = page([TOMMY]); await s.start(); s.msal.logoutPopup = async () => { throw new Error('blocked'); };
  w.signOut(); await tick(5); assert.match(w.document.getElementById('loginWallMsg').textContent, /did not finish/); assert.deepStrictEqual([locked(w), s.reloads, !!w.document.getElementById('app')], ['out', 0, false]);
  const b = page([TOMMY]); await b.s.start(); b.w.signOut(); await tick(5); assert.strictEqual(b.s.reloads, 1); assert.strictEqual(b.s.named('popup')[0].account, TOMMY);
});
test('a locked page does not stop its own reload with "leave this page?"', async () => {
  const { w, s } = page([TOMMY]); await s.start(); const real2 = w._hasUnsavedWork; w._hasUnsavedWork = () => true;
  const ask = () => { const e = new w.Event('beforeunload', { cancelable: true }); w.dispatchEvent(e); return e.defaultPrevented; };
  try { assert.strictEqual(ask(), true); w._lockApp('idle'); assert.strictEqual(ask(), false); } finally { w._hasUnsavedWork = real2; w.eval('_locking = false'); }
});
test('a secret that was only looked at leaves the page when it is masked; a typed one stays', async () => {
  const { w } = page([TOMMY]); const f = w.document.getElementById('x');
  w._showFetched(f, '123-45-6789'); f.type = 'text'; w._maskSecretSoon(f, 1); await tick(10); assert.deepStrictEqual([f.type, f.value, f.dataset.fetched, w._typedSecret(f)], ['password', '', '', '']);
  w._showFetched(f, '123-45-6789'); f.value = '987-65-4321'; w._maskSecretSoon(f, 1); await tick(10); assert.strictEqual(w._typedSecret(f), '987-65-4321');
  w._showFetched(f, 'pw'); f.type = 'text'; w.toggleMask('x', null); assert.strictEqual(f.value, '');
});
test('the assistant drops an answer that comes back after the lock', async () => {
  const { w, s } = page([TOMMY]); await s.start(); let done, asked = 0; w.fetch = () => { asked++; return new Promise((a) => { done = a; }); };
  w.eval('_asstLoads=[-1,-1,-1]'); const run = w._asstSend('who is Ann'); await tick(); w._lockApp('idle'); done({ ok: true, json: async () => ({ message: { role: 'assistant', content: 'Ann Lee', tool_calls: [{ id: '1', function: { name: 'find_client', arguments: '{}' } }] } }) });
  await run; assert.deepStrictEqual([asked, w.eval('_asstMessages.length')], [1, 0]);
});
test('the signing email goes to the address the server made the link for', async () => {
  const { w } = page([TOMMY]); w.spToken = 'x'; const mails = [], alerts = [];
  w.document.body.insertAdjacentHTML('beforeend', '<div id="sendSigModal" data-cg-id="cg1"><button id="sendSigBtn"></button><div id="sendSigError"></div><select id="sendSigTemplate"><option value="7">Doc</option></select><input id="sendSigDob" value="1980-01-02"></div>');
  w.saveCaregiversLS({ cg1: { name: 'Old Name', email: 'a@x.com' } }); w.eval("activeCgId = 'cg1'"); w.stillOn = () => true;
  w.sendMailWithPDF = async (to, sub, body) => { mails.push([to, body]); return { ok: true }; }; w.showAlert = (m) => alerts.push(m); w.logActivity = () => {};
  w.fetch = async () => ({ ok: true, status: 201, json: async () => ({ signUrl: 'https://x/s#t=1', recipientName: 'Ann Lee', recipientEmail: 'A@x.com' }) });
  await w.doSendForSignature(); assert.strictEqual(mails[0][0], 'A@x.com'); assert.match(mails[0][1], /Ann/); assert.match(alerts[0], /A@x\.com/);
});

// ── The signing page, with the old and the new server ───────────────────────────────────────────
async function sign(req, verify) {
  const html = fs.readFileSync(path.join(__dirname, '..', 'sign.html'), 'utf8').replace(/<script[^>]+src=[^>]*><\/script>/g, '').replace(/<link[^>]*>/g, '');
  const calls = [];
  const w = new JSDOM(html, { url: 'https://app.example/sign.html#t=abc', runScripts: 'dangerously', pretendToBeVisual: true, beforeParse(x) {
    x.scrollTo = () => {}; x.HTMLCanvasElement.prototype.getContext = () => ({ clearRect() {}, fillRect() {}, fillText() {} }); x.HTMLCanvasElement.prototype.toDataURL = () => 'data:,';
    x.fetch = async (u, o) => { calls.push(u); const b = /request$/.test(u) ? req : /verify$/.test(u) ? verify : { ok: true, emailed: 'sent', signedUrl: 'https://x/s.pdf' }; return { ok: b.http ? false : true, status: b.http || 200, json: async () => b, clone() { return this; } }; } } }).window;
  await tick(350); return { w, calls, $: (id) => w.document.getElementById(id), shown: (id) => !w.document.getElementById(id).classList.contains('hidden') };
}
const DOC = { ok: true, document: { url: 'https://x/d.pdf?sas', name: 'Agreement', version: 'v1' } };
for (const [name, req, ver] of [['new', { expiresAt: '2027-01-05', attemptsRemaining: 3 }, Object.assign({ recipientName: 'Ann Lee' }, DOC)], ['old', { recipientName: 'Ann Lee', template: { name: 'Agreement' }, expiresAt: '2027-01-05', attemptsRemaining: 3 }, DOC]]) {
  test(`signing works with the ${name} server, and names no one before the date of birth`, async () => {
    const p = await sign(req, ver); assert.ok(p.shown('dobCard')); assert.ok(!/Ann|Agreement/.test(p.$('dobCard').textContent));
    p.$('dobInput').value = '1980-01-02'; await p.w.submitDob(); assert.ok(p.shown('signCard')); assert.match(p.$('docMeta').textContent, /Ann Lee/); assert.strictEqual(p.$('typedName').value, 'Ann Lee');
    assert.strictEqual(p.$('docOpen').href, 'https://x/d.pdf?sas'); p.w.setSigMode('type');
    const set = (id, v) => { p.$(id).checked = v; p.$(id).dispatchEvent(new p.w.Event('change')); };
    set('agreeBox', true); assert.ok(p.$('signBtn').disabled, 'nothing claims it was read for the signer'); set('readBox', true); assert.ok(!p.$('signBtn').disabled);
    assert.strictEqual(p.w.sessionStorage.getItem('lhca_sign_t'), 'abc'); await p.w.submitSignature(); assert.ok(p.shown('successCard'));
    assert.deepStrictEqual([p.w.sessionStorage.getItem('lhca_sign_t'), p.$('dobInput').value, p.$('docFrame').getAttribute('src')], [null, '', 'about:blank']);
  });
}
test('an already-signed link says only that, and the code never goes in an address', async () => {
  let p = await sign({ alreadySigned: true, status: 'signed' }); assert.match(p.$('errorMsg').textContent, /already been signed\. If/); assert.strictEqual(p.w.sessionStorage.getItem('lhca_sign_t'), null);
  p = await sign({ http: 404 }); assert.strictEqual(p.calls.length, 1); assert.ok(!/token=/.test(p.calls.join()));
});
