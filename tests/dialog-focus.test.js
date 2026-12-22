// Pop-ups: focus moves in on open, Tab stays inside, focus returns to the opener on close.
const test = require('node:test');
const assert = require('node:assert');
const { loadApp } = require('./harness');

// Focus moves on a timer after the pop-up opens; 5 ms lost that race on a busy machine.
const tick = () => new Promise((r) => setTimeout(r, 40));
function app() {
  const w = loadApp();
  // jsdom has no layout; treat every element as visible.
  w.Element.prototype.getClientRects = function () { return [{}]; };
  // loadApp shares one window per file: clear pop-ups left by earlier tests.
  w.document.querySelectorAll('.modal-overlay.open').forEach((m) => m.classList.remove('open'));
  return w;
}
function opener(w) {
  const b = w.document.createElement('button'); b.textContent = 'Open'; w.document.body.appendChild(b); b.focus(); return b;
}
function modal(w, inner) {
  const m = w.document.createElement('div'); m.className = 'modal-overlay';
  m.innerHTML = '<div class="modal-box" role="dialog">' + inner + '</div>';
  w.document.body.appendChild(m); return m;
}
function tab(w, shift) {
  const e = new w.KeyboardEvent('keydown', { key: 'Tab', shiftKey: !!shift, bubbles: true, cancelable: true });
  (w.document.activeElement || w.document.body).dispatchEvent(e);
  return e.defaultPrevented;
}

test('opening a pop-up moves focus to its first field', async () => {
  const w = app(); opener(w);
  const m = modal(w, '<button id="x">Cancel</button><input id="f"><button id="ok">OK</button>');
  m.classList.add('open'); await tick();
  assert.strictEqual(w.document.activeElement.id, 'f');
});

test('Tab wraps from the last control to the first, Shift+Tab the other way', async () => {
  const w = app(); opener(w);
  const m = modal(w, '<button id="a">A</button><button id="b">B</button>');
  m.classList.add('open'); await tick();
  w.document.getElementById('b').focus();
  assert.ok(tab(w)); assert.strictEqual(w.document.activeElement.id, 'a');
  assert.ok(tab(w, true)); assert.strictEqual(w.document.activeElement.id, 'b');
});

test('Tab from outside the pop-up is pulled back in', async () => {
  const w = app(); const btn = opener(w);
  const m = modal(w, '<button id="a">A</button><button id="b">B</button>');
  m.classList.add('open'); await tick();
  btn.focus();
  assert.ok(tab(w)); assert.ok(m.contains(w.document.activeElement));
});

test('closing a pop-up returns focus to the button that opened it', async () => {
  const w = app(); const btn = opener(w);
  const m = modal(w, '<button id="a">A</button>');
  m.classList.add('open'); await tick();
  assert.strictEqual(w.document.activeElement.id, 'a');
  m.classList.remove('open'); await tick();
  assert.strictEqual(w.document.activeElement, btn);
});

test('a pop-up that removes itself also returns focus', async () => {
  const w = app(); const btn = opener(w);
  const m = modal(w, '<button id="a">A</button>'); m.classList.add('open'); await tick();
  m.remove(); await tick();
  assert.strictEqual(w.document.activeElement, btn);
});

test('Escape closes the top pop-up and focus goes back', async () => {
  const w = app(); const btn = opener(w);
  const m = modal(w, '<input id="f">'); m.classList.add('open'); await tick();
  w.document.activeElement.dispatchEvent(new w.KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
  await tick();
  assert.ok(!m.classList.contains('open'));
  assert.strictEqual(w.document.activeElement, btn);
});

test('Tab is left alone when no pop-up is open', async () => {
  const w = app(); opener(w); await tick();
  assert.strictEqual(tab(w), false);
});
