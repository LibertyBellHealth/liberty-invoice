# Stability master plan

Approved by the owner on 2026-12-19, after ChatGPT code review round 2. The goal is to remove the causes
of recurring bugs, not just the individual bugs. Every production deploy still needs the owner's OK.
Rules: `ENGINEERING-RULES.md`. Business decisions: `DECISIONS.md`.

Status legend: ⬜ not started · 🔨 in progress · ✅ live in production

## Owner decisions (2026-12-19)

- Clients with submitted or paid invoices are **archived, never deleted**, not even by the owner.
- Duplicate client names are **blocked** until clients are keyed by database id (Release 7).
- Multiple caregivers per client and coverage history: on the roadmap, **after** the stability work.
- Business data moves from `localStorage` to memory; Azure SQL is authoritative; saves send only
  changed fields.
- Shared mechanisms and a permanent automated regression suite.
- Release 5 ships as small, independently tested PRs.

## Root causes being removed

1. The browser copy acts as an authority (stale copies overwrite newer data). → Releases 4–5.
2. Rules enforced only in the screen. → Release 4.
3. Clients keyed by name. → Release 7.

## Release 4: billing and privacy ✅ live 2026-12-19
- **4.1 backend**
  - staff edit drafts only; owner-only submit, paid, unlock and delete; paid content locked on the
    server
  - archive instead of delete for clients with invoice history; invoices foreign key changed to
    NO ACTION
  - status and pay-rate validation
  - `'homecare'` scope on every Home Care endpoint
  - invoice send claim (claim → send → record sent / failed / uncertain)
  - `Cache-Control: no-store` on secrets
- **4.2 front end**
  - billing re-reads each client and invoice from the server before sending
  - claim → send → record
  - uncertain sends shown to the owner
  - Archive button
  - shared escaping helpers and an escaping sweep
  - messages reflect confirmed writes only
- **4.3 tooling**
  - tests run on every PR (GitHub Actions, both repos)
  - backend `deploy.sh` refuses to deploy when tests fail
  - guard tests: scope, html
- **Migration:** `migrate-release4.sql`: invoice send-tracking columns, foreign key → NO ACTION,
  preflight report of stored status values.

## Release 5: data foundation (small PRs, riskiest release) ✅ live 2026-12-20

- 5.1 ✅ live: idempotent create; duplicate-name block; SSN present/unreadable flags. No separate
  PATCH endpoint: the existing save already writes only the fields sent. "Version required" moves to
  5.4, after restore stopped sending unversioned full records.
- 5.2 ✅ live: restore through the server (insert missing, fill empty fields only, never overwrite);
  the browser no longer merges backups itself (this also covers most of 5.6).
- 5.3 ✅ live, front end: in-memory store behind the existing get/save functions; preferences stay in
  `localStorage`. 5.3b: invoice day-grid pattern saved to the server (new column).
- 5.4 ✅ live, front end: forms capture their version on open and send only changed fields; the browser copy
  is updated from the server response.
- 5.5 ✅ live, front end: SSN sent only when typed; secret caches cleared on version change; sign-out checks on
  late responses; task delete sends its version.
- 5.6 ✅ shipped inside 5.2.
- Not yet: caregivers, caseworkers and supervisors still save whole records (5.4 covered clients).
- **Migration:** create key and normalized-name unique index (preflight: duplicate-name query must
  return 0); column for the day-grid pattern.

## Release 6: reliable automation ✅

- 6.1 ✅ live 2026-12-21, birthdays:
  - recheck the person before claiming
  - no name in the subject
  - retry only confirmed failures; stuck/uncertain flagged
  - emails stay off until this ships
- 6.2 ✅ live 2026-12-21, carrier renewal tasks keyed by id; signing resend in one transaction; signing token in the URL
  fragment (legacy lookup removed after 14 days); idempotent uploads. Built: DHS-1210 reassessment
  tasks are keyed too. Follow-up once every `?t=` link has expired (14 days after 6.2 ships): drop
  `?t=` from sign.html and the GET `?token=` lookup from the backend.
- 6.3 ✅ live 2026-12-21, owner "Needs attention" rows on the dashboard: uncertain invoice sends, failed or stuck
  birthdays, backup failures, restore failures. Built: the weekly OneDrive backup and restores now record
  their result on the server (they were kept only in the browser that ran them), so the rows show
  from any computer. A backup that never ran is not flagged; one 14+ days old is.
- **Migration:** none needed. The planned one-open-link-per-chain index was replaced by the resend
  transaction, which locks the chain's first request and revokes every other open link in it.

## Release 7: ids and data model 🔨

Owner decision 2026-12-21: do the full client-id migration now, in small independently tested PRs,
after measuring it (~400 name-keyed references in app.js). Keep the duplicate-name block until the whole
migration is verified; it is a temporary limit, not a business rule.

- 7.1 ✅ live 2026-12-21, rename safety (front end): a save sends the name only when it changed; the edit form saves only
  the fields this person changed; a reload follows a rename made elsewhere (open page, unsaved edits,
  tasks). Tested with two browsers on dev.
- 7.2 ✅ live 2026-12-21, audit history and tasks linked by client id (backend columns + migration that links old rows only
  when the match is certain; ambiguous rows are left unlinked and reported). Built: AuditLog gets
  `homecare_client_id`; a client's Audit tab finds rows by id plus unlinked rows under the current name;
  tasks carry the client id and show the current name; a rename writes one audit entry and re-saves
  only unlinked tasks. **Migration:** `migrate-release7-2.sql`, before the backend deploy.
- 7.3 ✅ live 2026-12-21, dated client notes: append-only entries with author and time; existing notes kept as the first
  entry. Built: `ClientNotes` table; the notes box is a draft until Add note (kept per client, warns on
  leaving the page); a retry never adds a note twice; notes are in the backup file and come back on
  restore with who wrote them; they stay when a client is deleted. **Migration:** `migrate-release7-3.sql`
  before the backend deploy, and once more after the front end is live.
- 7.4–7.7 front end keyed by client id, one area at a time: store, lists/detail, invoices/billing,
  tasks/documents.
  - 7.4 ✅ live 2026-12-21, store: clients are stored under a fixed key (`c<id>`, or `n<random>` before the server
    has them); `getProfiles()` still gives the name view, so no screen changes. A rename no longer moves
    the SSN or the sync signature, and `getClientById` is there for the next steps.
  - 7.5 ✅ live 2026-12-21, lists and client page: the open client is tracked by key (`_activeKey`, `curClient()`),
    so a rename here or in another tab moves the page to the new name. List rows, search, reports and
    task links open by key (`openClient`); a client that's gone shows a message. Links and the router
    use the record's id, and "recently viewed" stores `c<id>` only, never a name.
  - 7.6 ✅ live 2026-12-21, invoices and billing: whatever waits on a dialog or the server holds the client's key
    (`_clientRef`) and looks the name up when it acts (`_nameNow`): status changes, overwrite, delete,
    conflict prompts, and new invoice ids written back after a save. Invoice saves use the record's own
    id. List and billing buttons carry the key; a client that's gone shows a message. Invoice math,
    billing rules and the monthly email send are unchanged (the send already works by invoice id).
  - 7.7 ✅ live 2026-12-21, tasks and documents: a task linked to a client stays with that id (the name is a
    label), so someone taking the old name can't pick it up. Task dialogs and the Tasks quick-add list
    clients by key and save the id with the name. The client page's task list and overview match by
    id. Deleting a client detaches its tasks by id. Documents use the open client's id via its key.
  - 7.8 check (2026-12-21): not yet safe to lift the block. Screens still read a name-keyed view
    (getProfiles, ~160 callers), which shows one of two same-name clients and could drop the other; the
    server load and the name→id map collapse by name; backend restore matches by name; audit rows
    linked only by name would show for both. Owner chose to convert the rest first (2026-12-21).
- Full conversion, one area per PR, each tested like 7.4–7.7. The duplicate-name block stays on until
  7.15, after the whole conversion is verified independently:
  - 7.8 foundation ✅ LIVE 2026-12-21 (invoice#223). Built: `getClients()` / `saveClients()` keyed by store key, sharing record objects
    with the name view; the server load and its merge go by database id (`_mergeClientsLoad`), so two
    same-name clients load as two; saving the name view never drops a client it couldn't show; the
    id map takes ids from the records; the open page follows its key first.
  - 7.9 ✅ LIVE 2026-12-21 (backend#46/#47, invoice#224; prod migration run) backend restore and audit: restore by id; old backups with no ids handled explicitly (never
    matched to an existing client by name alone); audit rows linked only by name shown only when
    exactly one client has that name. Built: the server restores into a client by id only
    (the owner's choice, or the backup's id for a backup of this database, which new backups mark);
    a same-name client it can't match by id comes back as candidates and the owner is asked, one at
    a time, "same person?" (yes fills by id, no skips). Name-only audit rows also must not predate
    the client. Home Care document audit rows carry the id; migrate-release7-9.sql links the older
    ones by the id in their own text (owner runs it on prod).
  - 7.10 ✅ LIVE 2026-12-21 (invoice#225) client page: every tab, saving, archive/delete, SSN reveal, by key. Built: the page reads the open client by key
    (`curClient()`, `_curRef()`), finding a twin hidden from the name view too. Dialogs and imports
    hold the key across the wait (remove authorization, delete, archive, DHS-1210 and card imports,
    notes, history tab, document emails), and saves, audit entries, tasks and the SSN fetch go by
    that client's id. Invoice actions on the page stay for 7.12; workflows for 7.13.
  - 7.11 ✅ LIVE 2026-12-21 (invoice#226) lists: dashboard, search, reports, exports, caregiver/caseworker pages, sidebar. Built: every list walks all
    clients by store key, so a same-name pair is two rows that each open, count, select and export
    as their own person: client table and bulk status/delete, dashboard cards and attention panel,
    search, birthdays, recently viewed, caregiver/caseworker/supervisor pages, activity feed, reports,
    roster spreadsheet, invoice-PDF folders (namesakes get their Medicaid ID). Opening a client
    (`openClient`/`navDetail`) now goes by key end to end.
  - 7.12 ✅ LIVE 2026-12-21 (invoice#227) invoices and billing: invoice page, history, auto-generate, monthly send, forms. Built: every invoice action
    goes by the client's key: save, overwrite, status, note, delete, Email Worker, first invoice from
    the authorization, all-invoices list, Billing page tabs, auto-generate and its undo (by id, older
    records by name), the monthly caseworker send (each namesake's own PDF, with the Medicaid ID in the
    file name), preview and state forms (picker shows the Medicaid ID for namesakes). The save path
    writes row versions, ids and unsaved marks back by key; a deleted client is restored only onto a
    server row no other client holds.
  - 7.13 ✅ LIVE 2026-12-21 (invoice#228) tasks, documents, assistant, workflows, backup export/import. Built: backups and JSON
    exports key clients by store key with the name inside (`_clientsKeyedBy:'store'`), so a same-name
    pair is two clients in the file, each with its own SSN and notes. Restore reads both formats, sends
    each client by its own name and id, and says when an older name-keyed file can hold only one of a
    same-name pair. Tasks, workflows and renewal reminders link by id; a task, renewal or history entry
    that carries only a name goes to a client only while one client has that name. The assistant sees
    namesakes labelled with their Medicaid ID and refuses to act on a shared name until told which one
    (no backend change). Deleting a caregiver or caseworker detaches every client, namesakes too.
  - 7.14 ✅ LIVE 2026-12-21 (invoice#229) retire the name view and the name→id map; end-to-end identical-name tests across every
    area (block bypassed only in tests and dev); independent review. Built: the app has no
    name-keyed view (getProfiles/saveProfilesLS) and no name→id map. A name finds a client only when one
    client has it; ids live on the records, and an older browser's map is folded into them once and
    removed. New clients are created under their own key. A reload after a rename elsewhere keeps the
    open client by key (before, renaming one of two same-name clients moved the other's open page to
    it). Old tests get the name helpers from tests/harness.js, never the app. End-to-end tests load two
    same-name clients from a simulated server through rename, edit, invoice, task, backup and restore.
    Independent review (fresh agent, code only) found 12; all fixed with tests: the open page turned into
    a namesake when its client was deleted elsewhere (now it closes); "Restore" of a deleted client
    adopted any row with the same name (now needs name + Medicaid ID + birth date); invoice PDFs from an
    export and a send could capture each other's form (one capture at a time; Email Worker stops if the
    form changed); tasks linked to a client not loaded here were relinked by name; a DHS-1210 import
    bound to whoever was open when the read finished; History searched the server by name for a client
    with no id; plus labels, automatic-task keys, activity-feed links and the monthly email list.
    Left: caseworkers are still matched by name on invoices/state forms (two caseworkers with one name).
  - 7.15 lift the block: migration drops UX_HC_Name, front and back checks removed. Owner approves
    and runs the migration. Built: `migrate-release7-15.sql` (backend) swaps the unique index for a plain
    one (dev done); no backend deploy. Creating a client, or renaming one, onto a name in use now asks
    "a different person?" and lists the existing clients' Medicaid ID, birth date and city; the intake's
    Review step still flags possible duplicates. Order: migration on prod, then merge the frontend.
- 7.8 remove the duplicate-name block, after the migration is verified.
- Later, after stability: multiple caregivers and coverage history.

## Release 8: cleanup ✅

- 8.1 ✅ Escape/Tab act on the dialog opened last; restore refuses oversized files, absurd round counts
  and non-record entries; the carrier schedule keeps its latest 36 months (this month was cut off after 3 years).
- Single connection-pool promise: already done (db.js keeps one promise, cleared on failure).
- 8.2 ✅ Save buttons say "Saving…" until the server confirms (client info, invoice, caregiver, caseworker,
  agency); a repeat data load joins the one in flight unless a save or sign-in happened since.
- 8.3 ✅ Measured with 100/300/400 made-up clients × 24 invoices: screens render in 1–16 ms; the cost was
  saving. A client save blocked ~0.9 s at 400 clients (store re-read on every write; 3 write-backs per
  save). Now ~0.5 s: saves reuse the stored names, and a confirmed save writes the store once.
- 8.4 ✅ Comment trim: 27 blocks of 4+ comment lines shortened (115 → 60 lines); no code changed.

## Release 9: third outside review (2026-12-22) 🔨

72 findings checked against the code: 48 real, 22 partly, 2 owner choices, none false.

- 9.1 ✅ Leaving an edited client asks before the open client changes, and Save refuses a form opened for
  someone else; Email Worker always uses the client's own caseworker and shows the recipient first; a
  refused or unconfirmed form email is never reported as sent; changing a field back after a save is
  saved; an SSN needs all nine digits; a shared office phone never overrides the caseworker's name.
- 9.2 ✅ Billing: a draft is held on a wrong Medicaid ID, month, rate or unsaved copy; each month bills the
  approval in force then; "5/2026" and "05/2026" are one month; Create manually keeps the chosen month;
  history cards act on the invoice they show; Paid questions name the client by ID, month and amount.
- 9.3 🔨 Server guards: every invoice change, delete and send names the version it is about; a send also pins
  the client and the caseworker's email; only drafts can be deleted; signing templates come only from the
  template storage; SSNs are whole or refused; only the owner sets the rate. Website first, then the server.
- 9.4 🔨 Saves: forms ask before replacing someone else's newer value, every failed save stays listed, nothing
  is announced before the server has it, a retried create is one client, and a delete is about what was seen.
- 9.5 🔨 Backup and restore: both backups hold the dated notes and say when something could not be read; a
  restore matches people only on proof, can add a separate same-name client, never changes a record that is
  here, and reports every failure to the owner; the weekly backup is the owner's only.
- 9.6 🔨 Screen lock and signing: an idle screen locks fully, survives a reload and needs a new sign-in; one
  Microsoft account for everything; a signing link follows the caregiver on file, one at a time, and names no
  one before the date of birth is right.
- 9.7 🔨 Tasks, history and smaller items: a retried task is one task and a follow-up keeps its first step;
  history is written only for what was saved, and a staff member's by their id; only Active MDHHS clients are
  invoiced; the signature is chosen and kept on the invoice; uploads and backups are confirmed whole; email
  subjects name no one; telemetry sends only listed values. The exact PDF that was sent is still not stored.

## Risks raised during the work

- **Dev backend uses the production encryption key** (found 2026-12-19). Dev runs with sign-in off
  and no key override, so it encrypts and decrypts with the production SSN key. Dev holds only
  fictional data, so nothing real is exposed, but untested code on dev runs with the real key.
  Proposed fix: a separate dev-only key (owner approval needed). Not yet scheduled.
- **Project notes were public** (found 2026-12-19). The site serves every root file, so
  `DECISIONS.md` was readable without signing in. Release 4 blocks all root `.md` files and `.github/`,
  and a test fails if a new notes file is added without a block.
- **Health CRM backend branch.** The Health CRM runs its own app from a separate backend branch.
  Release 4 touches shared files (`db.js`, endpoint files), so that branch will need a merge.
