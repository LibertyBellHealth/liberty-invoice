'use strict';
// Shared field behaviour (FF): phone/email/ZIP/money/date/name parsing, the MDHHS email shortcut,
// save blocking for edited fields only, and phone search.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp } = require('./harness');

test('phone: US numbers format, +1 and extensions handled, digits never lost', () => {
  const w = loadApp();
  assert.strictEqual(w.ffParsePhone('5865550123').value, '(586) 555-0123');
  assert.strictEqual(w.ffParsePhone('+1 5865550123 ext 42').value, '(586) 555-0123 ext. 42');
  assert.strictEqual(w.ffParsePhone('586.555.0123 x7').value, '(586) 555-0123 ext. 7');
  assert.strictEqual(w.ffParsePhone('1-586-555-0123').value, '(586) 555-0123');
  assert.strictEqual(w.ffParsePhone('').ok, true, 'blank is valid (phone is optional)');
  const short = w.ffParsePhone('555-0123');
  assert.strictEqual(short.ok, false);
  assert.strictEqual(short.value, '555-0123', 'invalid input is kept as typed');
  const extra = w.ffParsePhone('58655501234');
  assert.strictEqual(extra.ok, false, 'an extra digit is flagged, not truncated');
  const intl = w.ffParsePhone('+44 20 7946 0958');
  assert.strictEqual(intl.ok, true);
  assert.strictEqual(intl.value, '+44 20 7946 0958', 'international numbers are kept exactly');
});

test('phone display and search ignore punctuation', () => {
  const w = loadApp();
  assert.strictEqual(w.fmtPhone('586-555-0123'), '(586) 555-0123');
  assert.strictEqual(w.fmtPhone('call office'), 'call office', 'unparseable legacy text shown as-is');
  assert.strictEqual(w._phoneMatch('(586) 555-0123', '5865550'), true);
  assert.strictEqual(w._phoneMatch('(586) 555-0123', '+1 586 555'), false, '+1 query with 7 digits is not stripped');
  assert.strictEqual(w._phoneMatch('(586) 555-0123', '555-01'), true);
  assert.strictEqual(w._phoneMatch('(586) 555-0123', '58'), false, 'needs 3+ digits');
  assert.strictEqual(w._phoneMatch('(586) 555-0123', 'ann 586'), false, 'name searches are not phone searches');
});

test('email: validates, lowercases only the domain, suggests typo fixes without applying them', () => {
  const w = loadApp();
  assert.strictEqual(w.ffParseEmail('  Mary.Smith@Gmail.COM ').value, 'Mary.Smith@gmail.com');
  assert.strictEqual(w.ffParseEmail('mary@gmail.con').suggestion, 'mary@gmail.com');
  assert.strictEqual(w.ffParseEmail('mary@gmail.con').value, 'mary@gmail.con', 'typo is suggested, never auto-applied');
  assert.strictEqual(w.ffParseEmail('a@hotmial.com').suggestion, 'a@hotmail.com');
  assert.strictEqual(w.ffParseEmail('a@mail.com').suggestion, '', 'a real domain gets no suggestion');
  assert.strictEqual(w.ffParseEmail('a@smallbiz.org').suggestion, '', 'unknown domains are left alone');
  assert.strictEqual(w.ffParseEmail('mary@').ok, false);
  assert.strictEqual(w.ffParseEmail('mary smith@gmail.com').ok, false);
  assert.strictEqual(w.ffParseEmail('').ok, true);
});

test('MDHHS shortcut: supervisors always, caseworkers only when Organization is MDHHS', () => {
  const w = loadApp();
  const d = w.document;
  d.body.insertAdjacentHTML('beforeend',
    '<input id="supd-email"><select id="cwi-org"><option>MDHHS</option><option>Humana</option></select><input id="cwi-email">');
  const sup = d.getElementById('supd-email'); sup.value = 'smithj';
  w._autoGovEmail(sup);
  assert.strictEqual(sup.value, 'smithj@michigan.gov');
  const org = d.getElementById('cwi-org'), cw = d.getElementById('cwi-email');
  org.value = 'Humana'; cw.value = 'jdoe';
  w._autoGovEmail(cw);
  assert.strictEqual(cw.value, 'jdoe', 'never guessed for a carrier coordinator');
  org.value = 'MDHHS';
  w._autoGovEmail(cw);
  assert.strictEqual(cw.value, 'jdoe@michigan.gov');
  cw.value = 'jdoe@gmail.com';
  w._autoGovEmail(cw);
  assert.strictEqual(cw.value, 'jdoe@gmail.com', 'a full address is respected');
  [sup, org, cw].forEach(e => e.remove());
});

test('ZIP, money, dates and identifiers', () => {
  const w = loadApp();
  assert.strictEqual(w.ffParseZip('48312').zip5, '48312');
  assert.strictEqual(w.ffParseZip('483121234').value, '48312-1234');
  assert.strictEqual(w.ffParseZip('48312-1234').zip5, '48312');
  assert.strictEqual(w.ffParseZip('4831').ok, false);
  assert.strictEqual(w.ffParseZip('01234').value, '01234', 'leading zero kept');
  assert.strictEqual(w.ffParseMoney('27').value, '27.00');
  assert.strictEqual(w.ffParseMoney('$27.5').value, '27.50');
  assert.strictEqual(w.ffParseMoney('0.1').value, '0.10');
  assert.strictEqual(w.ffParseMoney('27.555').ok, false, 'excess precision is rejected, not rounded');
  assert.strictEqual(w.ffParseDob('2030-01-01', '2026-12-16').ok, false);
  assert.strictEqual(w.ffParseDob('1950-06-01', '2026-12-16').ok, true);
  assert.strictEqual(w.ffParseDob('1850-06-01', '2026-12-16').ok, false);
  // Identifiers are not FF fields at all: Medicaid/member IDs are never reformatted.
  assert.strictEqual(w._FF_BY_ID['ei-medicaid'], undefined);
  assert.strictEqual(w._FF_BY_ID['nc-member'], undefined);
});

test('names, streets and cities: all-lowercase is capitalized automatically; intentional casing kept', () => {
  const w = loadApp();
  assert.strictEqual(w.ffParseName('  mary   ann ').value, 'Mary Ann');
  assert.strictEqual(w.ffParseName('mary-jo').value, 'Mary-Jo');
  assert.strictEqual(w.ffParseName("o'brien").value, "O'Brien");
  assert.strictEqual(w.ffParseName('McDonald').value, 'McDonald', 'intentional casing is left alone');
  assert.strictEqual(w.ffParseName('DE LA CRUZ').value, 'DE LA CRUZ');
  assert.strictEqual(w.ffParseText('123 main st nw apt 4b').value, '123 Main St NW Apt 4b');
  assert.strictEqual(w.ffParseText('po box 12').value, 'PO Box 12');
  assert.strictEqual(w.ffParseText('sterling heights').value, 'Sterling Heights');
  assert.strictEqual(w.ffParseText('123 Main St nw').value, '123 Main St nw', 'mixed case is not touched');
});

test('ffCheck blocks a save only for fields the user edited', () => {
  const w = loadApp();
  const d = w.document;
  d.body.insertAdjacentHTML('beforeend', '<div class="ff"><input id="nc-cemail"></div><div class="ff"><input id="nc-phone"></div>');
  const email = d.getElementById('nc-cemail'), phone = d.getElementById('nc-phone');
  // A legacy bad value set by code (record load) does not block.
  phone.value = '555-0123';
  assert.strictEqual(w.ffCheck('nc-'), true);
  // The user types a bad email → blocked, inline error shown, field focused.
  email.value = 'mary@';
  email.dispatchEvent(new w.Event('input', { bubbles: true }));
  assert.strictEqual(w.ffCheck('nc-'), false);
  assert.ok(email.classList.contains('ff-invalid'));
  assert.ok(d.getElementById('nc-cemail-ffmsg').textContent.includes('full email'));
  assert.strictEqual(d.activeElement, email);
  // Fixing it clears the error and lets the save through.
  email.value = 'mary@gmail.com';
  email.dispatchEvent(new w.Event('input', { bubbles: true }));
  assert.strictEqual(w.ffCheck('nc-'), true);
  assert.ok(!email.classList.contains('ff-invalid'));
  // A typed phone is formatted when checked.
  phone.value = '5865550123';
  phone.dispatchEvent(new w.Event('input', { bubbles: true }));
  assert.strictEqual(w.ffCheck('nc-'), true);
  assert.strictEqual(phone.value, '(586) 555-0123');
  // The same form reloaded with another record's value (set by code) is no longer "edited".
  phone.value = '555';
  assert.strictEqual(w.ffCheck('nc-'), true);
  email.parentNode.remove(); phone.parentNode.remove();
});
