'use strict';
// Release 8.1: the carrier schedule keeps its latest months, Escape/Tab act on the dialog opened last,
// and a restore refuses files no backup of this app could be.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const ymd = (d) => d.toISOString().slice(0, 10);

test('a schedule running more than three years still shows (and bills) this month', () => {
  const w = loadApp(); resetStorage(w);
  const n = new Date(), start = new Date(Date.UTC(n.getFullYear() - 4, 0, 1));
  const months = w._carrierAuthMonths({ startDate: ymd(start), week: [0, 4, 4, 4, 4, 4, 0], rate: '7.46' });
  const nowYm = n.getFullYear() + '-' + ('0' + (n.getMonth() + 1)).slice(-2);
  assert.ok(months.some((m) => m.ym === nowYm), 'this month was cut off');
  assert.strictEqual(months.length, 36);
  assert.ok(months.earlier > 0);
  assert.ok(months[0].from.endsWith('-01'), 'the first shown month starts on the 1st');
});

test('a short schedule is unchanged', () => {
  const w = loadApp(); resetStorage(w);
  const months = w._carrierAuthMonths({ startDate: '2026-01-15', endDate: '2026-03-10', week: [0, 1, 1, 1, 1, 1, 0] });
  assert.strictEqual(JSON.stringify(months.map((m) => m.ym)), JSON.stringify(['2026-01', '2026-02', '2026-03']));
  assert.strictEqual(months[0].from, '2026-01-15');
  assert.ok(!months.earlier);
});

test('Escape closes the dialog opened last, even when it sits earlier in the page', async () => {
  const w = loadApp(); resetStorage(w);
  const d = w.document;
  d.body.insertAdjacentHTML('afterbegin', '<div class="modal-overlay" id="early"><button>a</button></div>');
  d.body.insertAdjacentHTML('beforeend', '<div class="modal-overlay" id="late"><button>b</button></div>');
  d.getElementById('late').classList.add('open'); await wait(10);
  d.getElementById('early').classList.add('open'); await wait(10);
  d.dispatchEvent(new w.KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
  assert.ok(!d.getElementById('early').classList.contains('open'), 'the last-opened dialog should close');
  assert.ok(d.getElementById('late').classList.contains('open'), 'the dialog underneath closed instead');
});

function restoreWith(w, file) {
  const shown = []; w.showConfirm = (msg) => shown.push(msg);
  let asked = false; w._askBackupPassword = () => { asked = true; };
  w.importProfiles({ target: { files: [file], value: 'x' } });
  return { shown, asked: () => asked };
}

// Reading the file takes longer on a busy machine: wait for the answer, not a fixed time.
const until = async (f) => { for (let i = 0; i < 300 && !f(); i++) await wait(10); };
test('a locked file with an absurd round count is refused before asking for a password', async () => {
  const w = loadApp(); resetStorage(w);
  for (const iter of [1e12, 10, 600000.5]) {
    const f = new w.File([JSON.stringify({ _lhcEncryptedBackup: 1, ct: 'AA', iv: 'AA', salt: 'AA', iter })], 'b.json');
    const r = restoreWith(w, f); await until(() => r.shown[0] || r.asked());
    assert.ok(!r.asked(), 'asked for a password for iter ' + iter);
    assert.match(r.shown[0] || '', /wasn.t made by this app/);
  }
  const ok = new w.File([JSON.stringify({ _lhcEncryptedBackup: 1, ct: 'AA', iv: 'AA', salt: 'AA', iter: 600000 })], 'b.json');
  const r = restoreWith(w, ok); await until(() => r.shown[0] || r.asked());
  assert.ok(r.asked(), 'a normal locked backup must still ask for its password');
});

test('a file over 100 MB is refused without reading it', () => {
  const w = loadApp(); resetStorage(w);
  let read = false; w.FileReader = function () { this.readAsText = () => { read = true; }; };
  const r = restoreWith(w, { size: 101 * 1024 * 1024, name: 'big.json' });
  assert.ok(!read);
  assert.match(r.shown[0] || '', /too large/);
});

test('entries that are not records are skipped, in both file layouts', () => {
  const w = loadApp(); resetStorage(w);
  const flat = w._parseBackupFile(JSON.stringify({ 'Ann Leeds': { ssn: '' }, Bad: 5, Also: 'x', List: [1] }));
  assert.strictEqual(JSON.stringify(Object.keys(flat.clients)), JSON.stringify(['Ann Leeds']));
  const wrapped = w._parseBackupFile(JSON.stringify({ clients: { a: { _name: 'Ann' }, b: null, c: 7 } }));
  assert.strictEqual(JSON.stringify(Object.keys(wrapped.clients)), JSON.stringify(['a']));
});
