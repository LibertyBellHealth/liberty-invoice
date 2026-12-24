'use strict';
// What the Assistant sends to the AI. Every request body is captured and searched for the details of made-up
// people: names, dates of birth, IDs, addresses, phones and emails must never be in one.
const { test } = require('node:test');
const assert = require('node:assert');
const { loadApp, resetStorage } = require('./harness');

const P = {
  c1: { _name: 'Zelda Quimby', clientName: 'Zelda Quimby', firstName: 'Zelda', lastName: 'Quimby', dob: '1941-07-19', medicaidId: '7700112233', medicareId: '1EG4TE5MK73',
    phone: '313-555-0142', email: 'zelda@quimbymail.example', address: '482 Larkspur Ave', city: 'Hamtramck', state: 'MI', zip: '48212', county: 'Wayne',
    clientStatus: 'active', program: 'champs', startDate: '2026-03-04', caregiverId: 'g1', caseworkerId: 'w1', _dbId: 1, invoices: [{ billingPeriod: '11/2026', status: 'paid' }] },
  c2: { _name: 'Orrin Vasquez-Pell', clientName: 'Orrin Vasquez-Pell', firstName: 'Orrin', lastName: 'Vasquez-Pell', dob: '1950-01-02', medicaidId: '8800445566', county: 'Oakland',
    clientStatus: 'active', program: 'champs', startDate: '2026-05-01', _dbId: 2, invoices: [] },
  c3: { _name: 'Zelda Quimby', clientName: 'Zelda Quimby', firstName: 'Zelda', lastName: 'Quimby', dob: '1977-11-30', medicaidId: '9900778899', clientStatus: 'inactive', program: 'champs', _dbId: 3, invoices: [] },
  c4: { _name: 'Mark Grant', clientName: 'Mark Grant', firstName: 'Mark', lastName: 'Grant', clientStatus: 'active', program: 'carrier', carrier: 'Molina', _dbId: 4, invoices: [] },
};
const SECRET = /zelda|quimby|orrin|vasquez|pell\b|ingrid|holloway|barnaby|thistle|1941|07\/19|7700112233|8800445566|9900778899|1eg4te5mk73|555.?01|@|larkspur|48212/i;

function app(replies) {
  const w = loadApp(); resetStorage(w);
  const s = { sent: [], said: [], cards: [], emails: [], confirms: [], logs: [] };
  w.saveClients(JSON.parse(JSON.stringify(P)));
  w.saveCaregiversLS({ g1: { name: 'Ingrid Holloway', firstName: 'Ingrid', lastName: 'Holloway', email: 'ingrid@hollow.example', phone: '313-555-0177' } });
  w.saveCaseworkersLS([{ id: 'w1', name: 'Barnaby Thistle', email: 'barnaby@state.example', phone: '313-555-0188' }]);
  w.spToken = 'x'; w.eval('_asstMessages=[]; _asstRefs=[]; _asstBusy=false; _asstConfirmPending=false; unsavedChanges=false; _asstLoads=[-1,-1,-1];');
  const keep = {};
  const stub = (n, f) => { keep[n] = w[n]; w[n] = f; };
  stub('_asstRenderMsg', (r, t) => { s.said.push(r + ': ' + t); });
  stub('_asstCard', (t, rows) => { s.cards.push(t + ' | ' + (rows || []).map((x) => [x.key, x.text, x.sub].filter(Boolean).join(' ')).join(' | ')); });
  stub('_asstToolNote', () => {}); stub('_asstSetTyping', () => {});
  stub('_openDocEmailModal', (d, to, subject, body) => { s.emails.push({ to, subject, body }); });
  stub('showConfirm', (msg, ok, opts) => { s.confirms.push({ msg, ok, opts }); });
  stub('showTaskEditModal', (t) => { s.task = t; });
  stub('logActivity', (a, b) => { s.logs.push(a + ': ' + b); });
  stub('buildStateFormBytes', async () => new Uint8Array([1]));
  stub('apiRequest', async () => ({ ok: true, status: 200, data: [] }));
  stub('_asstTriggerDownload', (blob, name) => { s.file = { blob, name }; });
  replies = (replies || []).slice();
  w.fetch = async (url, o) => {
    if (!/ai-chat/.test(url)) return { ok: true, status: 200, json: async () => [] };
    s.sent.push(o.body);
    const r = replies.shift() || 'Done.';
    const message = typeof r === 'string' ? { role: 'assistant', content: r }
      : { role: 'assistant', content: null, tool_calls: [].concat(r).map((c, i) => ({ id: 'call' + s.sent.length + i, type: 'function', function: { name: c.tool, arguments: JSON.stringify(c.args || {}) } })) };
    return { ok: true, status: 200, json: async () => ({ message }) };
  };
  s.done = () => { Object.keys(keep).forEach((n) => { w[n] = keep[n]; }); };
  s.results = () => s.sent.flatMap((b) => JSON.parse(b).messages).filter((m) => m.role === 'tool').map((m) => JSON.parse(m.content));
  return { w, s };
}
const clean = (s) => s.sent.forEach((b) => { const m = SECRET.exec(b); assert.ok(!m, 'sent "' + (m && b.slice(Math.max(0, m.index - 60), m.index + 40)) + '"'); });

const CALLS = [
  { tool: 'find_client', args: { name: '[name 1]' } }, { tool: 'find_client', args: { name: 'orrin' } }, { tool: 'find_client', args: { name: 'nobody' } }, { tool: 'find_client', args: {} },
  { tool: 'query_roster', args: { action: 'list' } }, { tool: 'query_roster', args: { action: 'count' } },
  ...['caregiver', 'caseworker', 'county', 'medicaid_id', 'dob', 'email', 'client', 'address', 'nonsense'].map((g) => ({ tool: 'query_roster', args: { action: 'group', group_by: g } })),
  { tool: 'query_roster', args: { action: 'count', filters: [{ field: 'ssn', op: 'missing' }] } },
  { tool: 'roster_digest' }, { tool: 'find_caregiver', args: { name: 'ingrid' } }, { tool: 'find_caregiver', args: {} },
  { tool: 'find_caseworker', args: { name: 'barnaby' } }, { tool: 'find_caseworker', args: { name: '' } },
  { tool: 'query_billing', args: { what: 'unbilled' } }, { tool: 'query_billing', args: { what: 'invoices', period: '11/2026' } },
  { tool: 'query_billing', args: { what: 'client', client_name: 'Orrin Vasquez-Pell' } }, { tool: 'query_billing', args: { what: 'client', client_name: 'Zelda Quimby' } },
  { tool: 'query_billing', args: { what: 'client', client_name: 'Mark Grant' } }, { tool: 'query_billing', args: { what: 'invoices', period: 'Zelda Quimby' } },
  { tool: 'onboarding_status', args: { client_name: 'orrin' } }, { tool: 'onboarding_status', args: { client_name: 'zelda' } },
  { tool: 'open_email', args: { client_name: 'Zelda Quimby (Medicaid ID 7700112233)', recipient: 'caseworker', subject: 'Hi', body: 'Hello [recipient first name]' } },
  { tool: 'open_email', args: { client_name: 'Orrin Vasquez-Pell', recipient: 'caregiver', body: 'x' } },
  { tool: 'open_email', args: { client_name: 'Orrin Vasquez-Pell', recipient: 'someone@else.example', body: 'x' } },
  { tool: 'update_client', args: { client_name: 'Orrin Vasquez-Pell', field: 'dob', value: '07/19/1941x' } }, { tool: 'update_client', args: { client_name: 'Orrin Vasquez-Pell', field: 'phone', value: '313-555-0199' } },
  { tool: 'create_task', args: { task: 'Call [name 1]', client_name: 'Orrin Vasquez-Pell' } }, { tool: 'made_up_tool', args: { name: 'Zelda Quimby' } },
];

test('no tool, error included, returns a name, ID, contact detail or date of birth to the AI', async () => {
  for (const c of CALLS) {
    // The arguments a fake model writes here may hold real names (a real one never saw them), so only the results are searched.
    const { w, s } = app([]);
    w.eval("_asstMask('Zelda Quimby')");
    const text = JSON.stringify(await w._asstRunTool(c.tool, c.args));
    assert.ok(!SECRET.test(text), c.tool + ' ' + JSON.stringify(c.args) + ' returned ' + text);
    s.done();
  }
});

test('a tool result holds only counts, yes/no, months, short codes and stand-ins', async () => {
  const ok = (v) => typeof v === 'boolean' || Number.isInteger(v) || (typeof v === 'string' && /^(\[(client|caregiver|caseworker) \d+\]|[a-z0-9_]{1,40}|\d\d\/\d{4})$/.test(v)) ||
    (Array.isArray(v) ? v.every(ok) : !!v && typeof v === 'object' && Object.values(v).every(ok));
  for (const c of CALLS) { const { w, s } = app([]); const r = await w._asstRunTool(c.tool, c.args); assert.ok(ok(r), c.tool + ': ' + JSON.stringify(r)); s.done(); }
});

test('the lists and details are on the screen instead', async () => {
  const { w, s } = app([]);
  await w._asstRunTool('find_client', { name: 'orrin' });
  await w._asstRunTool('query_roster', { action: 'group', group_by: 'caregiver' });
  await w._asstRunTool('roster_digest', {});
  const all = s.cards.join('\n'); s.done();
  assert.match(all, /c2 Orrin Vasquez-Pell .*8800445566/); assert.match(all, /Ingrid Holloway: 1/); assert.match(all, /No caregiver \(2\).*Orrin/);
});

test('a whole conversation: what is typed is masked, and what is shown is not', async () => {
  const { w, s } = app([{ tool: 'find_client', args: { name: '[name 1]' } }, 'I found [client 1].', 'Done.']);
  await w._asstSend("What is quimby's caregiver's email? Zelda, born 07/19/1941, ID 7700112233, 313-555-0142, zelda@quimbymail.example, 482 Larkspur Ave");
  await w._asstSend('And Vasquez-Pell, Orrin with Ingrid Holloway?');
  s.done(); clean(s);
  assert.strictEqual(s.sent.length, 3);
  assert.match(s.said[1], /Zelda Quimby/);
  assert.match(s.said[0], /quimby's caregiver's email/, 'the user still sees their own words');
});

test('an unrelated new question carries no earlier lookup', async () => {
  const { w, s } = app([{ tool: 'find_client', args: { name: 'orrin' } }, 'Found.', 'Two.']);
  await w._asstSend('Look someone up'); await w._asstSend('How many active clients do I have?'); s.done();
  const last = JSON.parse(s.sent[2]);
  assert.strictEqual(last.v, 2);
  assert.deepStrictEqual(last.messages.map((m) => m.role), ['user', 'assistant', 'user']);
  for (let i = 0; i < 6; i++) await w._asstSend('Question ' + i);
  assert.ok(JSON.parse(s.sent.at(-1)).messages.length <= 5);
});

test('ordinary words, places and months are not mistaken for people', () => {
  const { w, s } = app([]); const m = (t) => w._asstMask(t); s.done();
  for (const t of ['How many active clients are in Wayne county?', 'Who is unbilled for 11/2026?', 'mark it done and bill them, grant or not', 'Clients started after 05/15/2026', 'Which Molina clients have no caregiver?', 'Who started in May?'])
    assert.strictEqual(m(t), t);
  assert.match(m('Call Mark Grant today'), /^Call \[name \d+\] today$/);
  assert.match(m('email Mark about it'), /^email \[name \d+\] about it$/);
  assert.strictEqual(m('Zelda and zelda'), '[name ' + /\d+/.exec(m('zelda'))[0] + '] and [name ' + /\d+/.exec(m('zelda'))[0] + ']', 'one person keeps one stand-in');
});

test('the email is filled in here: real names in, stand-ins out, never another client', async () => {
  const { w, s } = app([]);
  await w._asstRunTool('find_client', { name: 'orrin' });
  const z = 'Zelda Quimby (Medicaid ID 7700112233)';
  const r = await w._asstRunTool('open_email', { client_name: z, recipient: 'caseworker', subject: 'x', body: 'Good morning [recipient first name],\n\nThis is about [client name].' });
  assert.deepStrictEqual(JSON.parse(JSON.stringify(r)), { opened: true, recipient: 'caseworker', attached: false, unsigned_form_to_caregiver: false });
  assert.strictEqual(s.emails[0].to, 'barnaby@state.example');
  assert.strictEqual(s.emails[0].body, 'Good morning Barnaby,\n\nThis is about Zelda Quimby.');
  for (const body of ['About [client 1]', 'Dear [name 99]', 'Hi [Your Name]']) assert.strictEqual((await w._asstRunTool('open_email', { client_name: z, recipient: 'caseworker', body })).error, 'bad_placeholder', body);
  assert.strictEqual((await w._asstRunTool('open_email', { client_name: z, recipient: 'made@up.example', body: 'x' })).error, 'say_recipient');
  assert.strictEqual(s.emails.length, 1); s.done();
});

test('an address the user typed still works, as a stand-in', async () => {
  const { w, s } = app([]);
  const tag = /\[value \d+\]/.exec(w._asstMask('send it to nurse@clinic.example'))[0];
  const r = await w._asstRunTool('open_email', { client_name: 'Orrin Vasquez-Pell', recipient: tag, body: 'Hello' }); s.done();
  assert.strictEqual(s.emails[0].to, 'nurse@clinic.example'); assert.strictEqual(r.recipient, 'other');
});

test('a stand-in picks exactly one of two clients with the same name', async () => {
  const { w, s } = app([]);
  const e = await w._asstRunTool('update_client', { client_name: 'Zelda Quimby', field: 'phone', value: '999' });
  assert.strictEqual(e.error, 'more_than_one'); assert.strictEqual(e.clients.length, 2); assert.match(s.cards[0], /Which one/);
  const r = await w._asstRunTool('find_client', { name: e.clients[1] });
  assert.deepStrictEqual([r.count, r.matches[0].client], [1, e.clients[1]]);
  assert.ok((await w._asstRunTool('update_client', { client_name: e.clients[1], field: 'phone', value: '999' })).opened);
  s.confirms[0].ok(); s.done();
  assert.deepStrictEqual(['c1', 'c3'].map((k) => w.getClients()[k].phone === '999').sort(), [false, true]);
});

test('part of a name that fits several people asks which, instead of taking the first', () => {
  const { w, s } = app([]); w.saveClients({ a: { _name: 'Ann Lee', _dbId: 1 }, b: { _name: 'Ann Roe', _dbId: 2 } }); s.done();
  const r = w._asstResolveClient('ann'); assert.strictEqual(r.code, 'more_than_one'); assert.match(r.error, /matches "ann"/);
  assert.strictEqual(w._asstResolveClient('ann r').key, 'b');
});

test('a blank name matches nobody, and only approved fields can break clients down', async () => {
  const { w, s } = app([]);
  for (const t of ['find_client', 'find_caregiver', 'find_caseworker']) for (const name of ['', '  ', undefined]) assert.deepStrictEqual(JSON.parse(JSON.stringify(await w._asstRunTool(t, { name }))), { error: 'say_who' }, t);
  for (const g of ['medicaid_id', 'dob', 'email', 'phone', 'client', '', 'constructor']) assert.strictEqual((await w._asstRunTool('query_roster', { action: 'group', group_by: g })).error, 'field_not_allowed', g);
  s.done();
});

test('an unknown filter is refused, not treated as matching everyone', async () => {
  const { w, s } = app([]);
  assert.strictEqual((await w._asstRunTool('query_roster', { action: 'count', filters: [{ field: 'nonsense', op: 'missing' }] })).error, 'field_not_allowed');
  assert.strictEqual((await w._asstRunTool('query_roster', { action: 'count', filters: [{ field: 'caregiver', op: 'missing' }] })).count, 3); s.done();
});

test('an export is logged, leaves Medicaid IDs out unless asked, and names its columns first', async () => {
  const { w, s } = app([]);
  const run = async (args) => { const p = w._asstRunTool('export_data', Object.assign({ source: 'clients', format: 'csv' }, args)); await new Promise((r) => setTimeout(r, 0)); s.confirms.at(-1).ok(); return p; };
  const text = (b) => new Promise((ok) => { const f = new w.FileReader(); f.onload = () => ok(f.result); f.readAsText(b); });
  assert.deepStrictEqual(JSON.parse(JSON.stringify(await run({}))), { exported: true, format: 'csv', count: 4 });
  let csv = await text(s.file.blob);
  assert.ok(!/7700112233|9900778899|Medicaid/.test(csv), csv); assert.match(csv, /Zelda Quimby \(client no\. 3\)/);
  assert.match(s.confirms[0].msg, /Columns: Name, Status/); assert.match(s.logs[0], /^export: Assistant clients list \(csv\) downloaded \(4 rows\)/);
  await run({ include_medicaid_id: true }); csv = await text(s.file.blob);
  assert.match(csv, /7700112233/); assert.match(s.confirms[1].msg, /Medicaid ID/); assert.match(s.logs[1], /with Medicaid IDs/);
  const p = w._asstRunTool('export_data', { source: 'clients', format: 'csv' }); await new Promise((r) => setTimeout(r, 0)); s.confirms.at(-1).opts.onCancel();
  assert.deepStrictEqual(JSON.parse(JSON.stringify(await p)), { cancelled: true }); assert.strictEqual(s.logs.length, 2); s.done();
});

test('Escape on the update question lets the next change through', async () => {
  const { w, s } = app([]);
  w.document.body.insertAdjacentHTML('beforeend', '<div id="confirmModal" class="open"></div>'); const m = w.document.getElementById('confirmModal');
  m.classList.add('open');
  assert.ok((await w._asstRunTool('update_client', { client_name: 'Orrin Vasquez-Pell', field: 'phone', value: '1' })).opened);
  assert.strictEqual((await w._asstRunTool('update_client', { client_name: 'Orrin Vasquez-Pell', field: 'phone', value: '2' })).error, 'question_already_open');
  m.classList.remove('open'); await new Promise((r) => setTimeout(r, 20));
  assert.ok((await w._asstRunTool('update_client', { client_name: 'Orrin Vasquez-Pell', field: 'phone', value: '2' })).opened); m.remove(); s.done();
});

test('a failure inside a tool is reported without its message', async () => {
  const { w, s } = app([]); const was = w._asstRosterDigest; w._asstRosterDigest = () => { throw new Error('Zelda Quimby broke'); };
  const r = await w._asstRunTool('roster_digest', {}); w._asstRosterDigest = was; s.done();
  assert.deepStrictEqual(JSON.parse(JSON.stringify(r)), { error: 'could_not_finish' });
});

test('locking the app forgets who the stand-ins were', () => {
  const { w, s } = app([]); w._asstMask('Zelda Quimby'); assert.ok(w.eval('_asstRefs.length')); w.clearPHIFromStorage(); s.done();
  assert.strictEqual(w.eval('_asstRefs.length'), 0);
});

// ── Found by an independent review, 2026-12-23 ──
const person = (id, first, last, more) => Object.assign({ _name: first + ' ' + last, clientName: first + ' ' + last, firstName: first, lastName: last, clientStatus: 'active', program: 'champs', _dbId: id, invoices: [] }, more);
function many() {
  const { w, s } = app([]);
  w.saveClients({
    a: person(1, 'Sean', "O'Brien", { county: 'Wayne' }), b: person(2, 'José', 'Núñez'), c: person(3, 'Ruth', 'Taylor', { city: 'Taylor', county: 'St. Clair' }), d: person(4, 'Grace', 'Wu', { memberId: 'H12-345' }),
    e: person(5, 'April', 'Smith Jones', { city: 'Taylor' }), f: person(6, 'Mark', 'Grant', { medicaidId: '7700112233', medicare: '1EG4TE5MK73', phone: '313-555-0142', dob: '1941-07-19', street: '482 Larkspur Ave', zip: '48212', caregiverId: 'g1', caseworkerId: 'w1' }),
    g: person(7, 'Orrin', 'Vasquez-Pell'), h: person(8, 'Zelda', 'Quimby', { caregiverId: 'g3', caseworkerId: 'w1' }),
  });
  w.saveCaregiversLS({ g1: { name: 'Ingrid Holloway', firstName: 'Ingrid', lastName: 'Holloway', nickname: 'Inky', email: 'ingrid@hollow.example' }, g2: { name: 'Casey Moore', email: 'casey@moore.example' }, g3: { name: 'Zelda Moore', firstName: 'Zelda', email: 'zmoore@moore.example' } });
  w.saveCaseworkersLS([{ id: 'w1', name: 'Barnaby Thistle', nickname: 'Barney', email: 'barnaby@state.example' }, null]);
  return { w, s };
}
const tags = (t) => (t.match(/\[\w+ \d+\]/g) || []).length;

test('names are caught however they are typed', () => {
  const { w, s } = many(); s.done();
  for (const [t, left] of [['O’Brien’s phone?', /brien/i], ["O'BRIEN", /brien/i], ['Jose Nunez', /jose|nunez/i], ['Jose\u0301 Nu\u0301n\u0303ez', /jose|ez/i], ["What is Taylor's phone number?", /taylor/i], ['Grace needs a new caregiver', /grace/i],
    ['Call April about it', /april/i], ['EMAIL MARK ABOUT IT', /mark/i], ['update mark grant please', /mark|grant/i], ['the Quimbys', /quimby/i], ['call wu', /wu/i], ['Smith-Jones', /smith|jones/i], ['VasquezPell', /pell/i],
    ['vasquez pell', /pell/i], ['Email Inky', /inky/i], ['Email Barney', /barney/i], ['Quimby, Zelda R.', /zelda|quimby/i], ["send April's form", /april/i]]) {
    const m = w._asstMask(t); assert.ok(!left.test(m) && tags(m) >= 1, t + ' -> ' + m);
  }
});

test('numbers and dates are caught however they are typed', () => {
  const { w, s } = many(); s.done();
  for (const t of ['ID 7700 112 233', '77-0011-2233', '1EG4 TE5 MK73', '1eg4te5mk73', 'SSN 123 45 6789', '123-45-6789', '313–555–0142', '(313) 555-0142', '555 0142', 'member H12-345', 'h12345', 'Mr 07/19/1941', 'turned 85, 7/19/1941', 'd.o.b. 07/19/1941', 'dob 19 July 1941',
    'dob 7 19 1941', 'July 19, 1941', '7/19/41', '07.19.1941', 'at 482 Larkspur', '482 larkspur ave', 'PO Box 771', 'zip 48212', '1941-07-19']) {
    const m = w._asstMask(t), left = m.replace(/\[\w+ \d+\]/g, ''); assert.ok(tags(m) >= 1 && !/\d{2}|larkspur|july/i.test(left.replace('85', '')), t + ' -> ' + m);
  }
});

test('ordinary questions go out word for word', () => {
  const { w, s } = many(); s.done();
  for (const t of ['How many clients started in 2026 in St. Clair county?', 'Which 5 clients have no Dr visit', 'Active clients in Wayne county', 'Who is unbilled for November 2026?', 'Who is unbilled for April 2026?', "What about April's invoices?", 'Started after 05/15/2026 and before 2026-06-01',
    'Compare 2025 2026', 'How many started in April?', 'Clients in Taylor', 'mark it done', 'List invoices for 10/2026 and 11/2026'])
    assert.strictEqual(w._asstMask(t), t);
});

test('a role word is not a name, even when a record is called that', () => {
  const { w, s } = many(); w.saveCaregiversLS({ g1: { name: 'Demo Caregiver Status' } }); s.done();
  assert.match(w._asstMask("What is Zelda Quimby's caregiver's phone number?"), /^What is \[name \d+\]'s caregiver's phone number\?$/);
  assert.match(w._asstMask('Call Demo Caregiver'), /^Call \[name \d+\]$/);
});

test('two people next to each other stay two people', () => {
  const { w, s } = many(); s.done();
  for (const t of ['Compare Zelda Quimby, Orrin', 'Remind Barnaby Zelda needs a form', "Zelda's Ingrid"]) assert.strictEqual(tags(w._asstMask(t)), 2, t + ' -> ' + w._asstMask(t));
});

test('an email goes only to this client’s own caregiver or caseworker, whichever was named', async () => {
  const { w, s } = many(); const tag = (t) => /\[name \d+\]/.exec(w._asstMask(t))[0];
  const cw = (await w._asstRunTool('find_caseworker', { name: 'barnaby' })).matches[0].caseworker, casey = (await w._asstRunTool('find_caregiver', { name: 'casey' })).matches[0].caregiver;
  const run = (recipient) => w._asstRunTool('open_email', { client_name: 'Mark Grant', recipient, subject: 'Hi', body: 'Hello [recipient first name]' });
  for (const [r, to] of [[cw, 'barnaby@state.example'], [tag('Barnaby Thistle'), 'barnaby@state.example'], [tag('Ingrid'), 'ingrid@hollow.example'], ['caregiver', 'ingrid@hollow.example'], ['their care coordinator', 'barnaby@state.example']]) {
    s.emails.length = 0; const out = await run(r); assert.ok(out.opened, r); assert.strictEqual(s.emails[0].to, to, r);
  }
  s.emails.length = 0;
  for (const r of [casey, tag('Casey Moore'), tag('Orrin'), '[caregiver 99]', 'the nurse', 'daughter']) assert.strictEqual((await run(r)).error, 'say_recipient', r);
  assert.strictEqual(s.emails.length, 0); s.done();
});

test('another client cannot be named in an email, and a caregiver keeps their own name', async () => {
  const { w, s } = many(); w._asstMask('Orrin Vasquez-Pell'); const orrin = '[name 1]', moore = /\[name \d+\]/.exec(w._asstMask('Zelda Moore'))[0];
  const run = (o) => w._asstRunTool('open_email', Object.assign({ client_name: 'Zelda Quimby', recipient: 'caseworker', subject: 'Hi', body: 'Hi' }, o));
  assert.strictEqual((await run({ subject: 'About ' + orrin })).error, 'bad_placeholder'); assert.strictEqual((await run({ body: 'About ' + orrin })).error, 'bad_placeholder'); assert.strictEqual(s.emails.length, 0);
  await run({ body: moore + ' will be off Monday' }); s.done();
  assert.strictEqual(s.emails[0].body, 'Zelda Moore will be off Monday');
});

test('a year is not a billing month, and an unusual status still gets an answer', async () => {
  const { w, s } = many(); w.getClients().a.clientStatus = 'archived'; w.saveClients(w.getClients());
  for (const what of ['unbilled', 'invoices']) for (const period of ['2026', 'Q4 2026', 'Zelda']) assert.strictEqual((await w._asstRunTool('query_billing', { what, period })).error, 'bad_period', what + period);
  assert.strictEqual((await w._asstRunTool('query_billing', { what: 'unbilled', period: 'November 2026' })).period, '11/2026');
  assert.strictEqual((await w._asstRunTool('find_client', { name: 'sean' })).matches[0].status, 'archived'); s.done();
});

test('a stand-in works as a filter and picks one of two caregivers with the same name', async () => {
  const { w, s } = many(); const g = w.getCaregivers(); g.g4 = { name: 'Ingrid Holloway' }; w.saveCaregiversLS(g);
  const two = (await w._asstRunTool('find_caregiver', { name: 'ingrid' })).matches, n = [];
  for (const m of two) { assert.strictEqual((await w._asstRunTool('find_caregiver', { name: m.caregiver })).count, 1); n.push((await w._asstRunTool('query_roster', { action: 'count', filters: [{ field: 'caregiver', op: 'eq', value: m.caregiver }] })).count); }
  assert.deepStrictEqual(n.sort(), [0, 1]);
  const c = (await w._asstRunTool('find_client', { name: 'orrin' })).matches[0].client, q = async (op, value) => w._asstRunTool('query_roster', { action: 'count', filters: [{ field: 'client', op, value }] });
  assert.deepStrictEqual([(await q('eq', c)).count, (await q('ne', c)).count, (await q('eq', '[client 99]')).error], [1, 7, 'not_found']); s.done();
});

test('a birth date typed any way is stored as a real date', async () => {
  const { w, s } = many(); let i = 0;
  for (const t of ['7-19-1951', '7/19/51', '07.19.1951', 'July 19, 1951', '19 July 1951']) {
    const tag = /\[value \d+\]/.exec(w._asstMask('Set the date of birth to ' + t))[0];
    assert.ok((await w._asstRunTool('update_client', { client_name: 'Zelda Quimby', field: 'dob', value: tag })).opened, t); assert.match(s.confirms[i++].msg, /1951-07-19/); s.confirms[i - 1].opts.onCancel();
  }
  const tag = /\[value \d+\]/.exec(w._asstMask('dob 7/19/26'))[0];
  assert.strictEqual((await w._asstRunTool('update_client', { client_name: 'Zelda Quimby', field: 'dob', value: tag })).error, 'bad_date', '26 could be 1926 or 2026'); s.done();
});

test('if masking itself breaks, nothing is sent', async () => {
  const { w, s } = app([]); const was = w._asstMask; w._asstMask = () => { throw new Error('x'); };
  await w._asstSend('Zelda?'); w._asstMask = was; s.done(); assert.strictEqual(s.sent.length, 0); assert.match(s.said[0], /not sent/);
});

test('nothing is asked until clients, caregivers and caseworkers have all loaded since sign-in', async () => {
  const { w, s } = app([]);
  w.eval('_profilesLoadOk=5; _cwLoadOk=5; _loadOk.caregivers=5;'); w.clearPHIFromStorage();   // a lock: the lists are gone, whatever loaded before
  const ask = async () => { await w._asstSend('Zelda Quimby?'); return s.sent.length; };
  assert.strictEqual(await ask(), 0); assert.match(s.said[0], /still loading/);
  w.eval('_profilesLoadOk++'); assert.strictEqual(await ask(), 0); w.eval('_cwLoadOk++'); assert.strictEqual(await ask(), 0);
  w.eval('_loadOk.caregivers++'); assert.strictEqual(await ask(), 1); s.done();
});

test('the agency has a name even when settings hold none', () => {
  const { w, s } = app([]); const was = w.getAgencyInfo; w.getAgencyInfo = () => ({ agency_provider_name: 'T' }); const c = w._asstContext(); w.getAgencyInfo = was; s.done();
  assert.strictEqual(c.agency.agency_name, 'Liberty Home Care');
});
