'use strict';
// Phase 3 new-client intake: step checks, duplicate warning, what's still missing, Preferred Language.
const { test } = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const path = require('path');
const { loadApp, resetStorage } = require('./harness');

// The real intake markup, so the step checks run against the page staff use.
function mountIntake(w) {
  const html = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
  const a = html.indexOf('<div class="page" id="page-new-client">');
  const b = html.indexOf('<!-- CAREGIVERS PAGE -->');
  const old = w.document.getElementById('page-new-client');
  if (old) old.remove();
  const host = w.document.createElement('div');
  host.innerHTML = html.slice(a, b);
  w.document.body.appendChild(host.firstElementChild);
  w.eval('window.__alerts=[];showAlert=function(m){window.__alerts.push(m)};_icStep=1;_ensureLangList();ncProgramToggle();icRender();');
}
const set = (w, id, v) => { w.document.getElementById(id).value = v; };
const shown = (w) => w.document.querySelector('.ic-step.active').dataset.step;

test('step 1 needs first and last name; jumping ahead still checks it', () => {
  const w = loadApp(); resetStorage(w); mountIntake(w);
  w.icGo(4);
  assert.strictEqual(shown(w), '1');
  assert.match(w.__alerts[0], /First Name and Last Name/);
  set(w, 'nc-first', 'Rosa'); set(w, 'nc-last', 'Diaz');
  w.icGo(4);
  assert.strictEqual(shown(w), '1', 'stops on the first step: Program is required');
  assert.match(w.__alerts[1], /choose a Program/);
  set(w, 'nc-program', 'champs');
  w.icGo(5);
  assert.strictEqual(shown(w), '5');
  assert.strictEqual(w.document.getElementById('icCreate').style.display, '');
  assert.strictEqual(w.document.getElementById('icNext').style.display, 'none');
});

test('MDHHS client cannot start Active; upload choice needs a file', () => {
  const w = loadApp(); resetStorage(w); mountIntake(w);
  set(w, 'nc-first', 'Rosa'); set(w, 'nc-last', 'Diaz'); set(w, 'nc-program', 'champs');
  set(w, 'nc-status', 'active');
  w.icGo(4);
  assert.strictEqual(shown(w), '3');
  assert.match(w.__alerts.pop(), /In Progress/);
  set(w, 'nc-status', 'inactive');
  w.document.querySelector('input[name="nc-auth"][value="import"]').checked = true;
  w.icGo(5);
  assert.strictEqual(shown(w), '4');
  assert.match(w.__alerts.pop(), /Choose the DHS-1210 file/);
});

test('carrier clients get no DHS-1210 upload option', () => {
  const w = loadApp(); resetStorage(w); mountIntake(w);
  set(w, 'nc-program', 'carrier'); w.ncProgramToggle();
  assert.strictEqual(w.document.getElementById('nc-auth-import-wrap').style.display, 'none');
  assert.match(w.document.getElementById('nc-auth-manual-label').textContent, /weekly unit schedule/);
  set(w, 'nc-program', 'champs'); w.ncProgramToggle();
  assert.strictEqual(w.document.getElementById('nc-auth-import-wrap').style.display, '');
});

test('duplicate warning: name, Medicaid ID, phone, last name + birth date', () => {
  const w = loadApp();
  const profiles = {
    'Rosa Diaz': {},
    'Ann Lee': { medicaidId: 'ABC123' },
    'Bo Park': { homePhone: '(586) 555-0123' },
    'Cy Diaz': { lastName: 'Diaz', dob: '1950-02-03' },
    'No Match': { medicaidId: 'zzz', phone: '313-555-9999', lastName: 'Diaz', dob: '1960-01-01' },
  };
  const rec = { firstName: 'Rosa', lastName: 'Diaz', medicaidId: 'abc123', phone: '586.555.0123', homePhone: '', dob: '1950-02-03' };
  const d = w.icFindDupes(profiles, rec).map((x) => x.name + ':' + x.why.join('/')).join(',');
  assert.strictEqual(d, 'Rosa Diaz:same name,Ann Lee:same Medicaid ID,Bo Park:same phone,Cy Diaz:same last name and birth date');
  assert.strictEqual(w.icFindDupes(profiles, { firstName: 'X', lastName: 'Y', medicaidId: '', phone: '', homePhone: '', dob: '' }).length, 0,
    'blank fields never match each other');
});

test('outstanding list depends on the program', () => {
  const w = loadApp();
  const base = { dob: '', phone: '', homePhone: '', street: '', zip: '', caregiver: '', caseworker: '', startDate: '', auth: 'later' };
  const champs = w.icOutstanding(Object.assign({ program: 'champs', medicaidId: '' }, base)).join('|');
  assert.match(champs, /Medicaid ID/); assert.match(champs, /DHS-1210/); assert.doesNotMatch(champs, /member/);
  const carrier = w.icOutstanding(Object.assign({ program: 'carrier', carrier: 'Humana', memberId: '' }, base)).join('|');
  assert.match(carrier, /Carrier member #/); assert.match(carrier, /Authorization schedule/); assert.doesNotMatch(carrier, /Medicaid/);
});

test('Preferred Language snaps to the list spelling and keeps anything else as typed', () => {
  const w = loadApp();
  const el = w.document.createElement('input');
  el.value = '  spanish '; assert.strictEqual(w.langNormalize(el), 'Spanish');
  el.value = 'farsi'; assert.strictEqual(w.langNormalize(el), 'Farsi (Persian)');
  el.value = 'Tigrinya'; assert.strictEqual(w.langNormalize(el), 'Tigrinya');
  el.value = ''; assert.strictEqual(w.langNormalize(el), '');
});

test('creating saves the new fields, and a language change counts as an edit', () => {
  const w = loadApp(); resetStorage(w); mountIntake(w);
  w.eval('window.__saved=null;saveProfileSP=function(n,d){window.__saved=d;return Promise.resolve();};navDetail=function(){};logActivity=function(){};if(typeof aiTrack==="undefined")window.aiTrack=function(){};');
  set(w, 'nc-first', 'Rosa'); set(w, 'nc-last', 'Diaz'); set(w, 'nc-program', 'champs');
  set(w, 'nc-dob', '1950-02-03'); set(w, 'nc-gender', 'Female'); set(w, 'nc-hphone', '(586) 555-0123'); set(w, 'nc-lang', 'arabic');
  w.createClient();
  const p = w.getProfiles()['Rosa Diaz'];
  assert.ok(p, 'client created');
  assert.strictEqual(p.clientStatus, 'inactive', 'starts In Progress');
  assert.strictEqual(p.preferredLanguage, 'Arabic');
  assert.strictEqual(p.dob, '1950-02-03');
  assert.strictEqual(p.gender, 'Female');
  assert.strictEqual(p.homePhone, '(586) 555-0123');
  assert.notStrictEqual(w._clientSig(p), w._clientSig(Object.assign({}, p, { preferredLanguage: 'Spanish' })));
});
