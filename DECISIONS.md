# Why the code is the way it is

Context a reviewer needs that does not belong in the source. Code comments state the *rule*;
this file holds the *history* — what went wrong, when, and why the fix took the shape it did.

Referenced from `app.js` as `see DECISIONS.md#<anchor>`.

---

## invoiceable-status

**Rule:** only an **Active** client is invoiced. "In Progress" (stored as `inactive`), Lost and
Terminated are excluded from every invoicing surface — generation, the missing-invoice report, the
monthly preview and the batch send.

**Why one predicate:** those four surfaces each carried their own inline status test and had
drifted. `updateMissingReport` relied on `clientDueForInvoice`, which never checked status at all,
so it nagged about clients who were not being served yet. Owner decision, 2026-08-21.

Note `inactive` is **displayed** as "In Progress" everywhere. Exports that wrote the raw value
reported mid-onboarding clients as dropped (fixed 2026-09-03).

## missing-invoice-start-date

A client is only "missing an invoice" for a period if their service start date is on or before that
period. No start date means we cannot say they were active — do not nag. Clients with no start
date, or one after the period, were being flagged.

## carrier-clients

Managed-care (carrier) clients are billed through the carrier's own software and never receive a
CRM invoice, so they are excluded from every invoicing surface. A CHAMPS client assigned to a
carrier caseworker is a separate hazard: the invoice would email Medicaid PHI to a private insurer,
so the caseworker's organisation is checked at send time too.

## authorization-gates

`hasAuthorization` is true on hours, tasks **or** an effective date — enough to make the agency the
client's provider, which is what gates Active status.

`hasBillableAuthorization` is stricter: it requires approved **hours**, because an authorization
carrying only an effective date (a partial OCR read) generated a blank-total invoice, and that
invoice then satisfied the "already has an invoice for this period" check — so the client silently
stopped showing as missing one.

Release 10.1: sending needs approved hours above zero too. A failed read of the form used to pass, so an
invoice could go out that nothing had been compared with. The owner types the hours in once.

## current-record-across-async

**The most important entry here.** The app names the record being worked on in a global —
`activeProfileName`, `activeCgId`, `activeCwId`. Reading it synchronously is safe. Reading it
**after an async gap** — a fetch, or a confirm dialog waiting on a click — is not: the owner can
navigate away in between, and the write lands on whoever is current *then*.

Because the DOM is reused rather than rebuilt (`cg-milogin-pass` is one static element cleared
between caregivers), a late write goes into a **live** field belonging to someone else.

This single mistake produced, among others:

| What happened | Fix |
|---|---|
| One client's documents rendered under another client's name; the extract, email and delete buttons then acted on the wrong client | #159 |
| A caregiver's MI Login password written into another caregiver's form, and saved onto their record | #179 |
| An invoice marked Paid on the wrong client, or the wrong month | #167 |
| An authorization cleared from the wrong client | #176 |
| Invoice save overwriting a different month's submitted invoice | #152 |
| Auto-generate duplicating an invoice | #153 |
| Roster deletes reverting concurrent edits | #156 |
| Assistant confirmations replacing one another | #157 |
| A deleted task returning on the next sync | #161 |

**The rule now:** capture the record id *before* the gap, then `whenStillOn(kind, id, fn)`.
`stillOn` fails closed — an unrecognised kind returns false, because defaulting to true writes to
whatever happens to be on screen. `tests/no-stale-record-writes.test.js` fails the build if a new
instance appears.

## invoice-immutability

An invoice is a certified statement, not a live view. Anything re-derived at print time can rewrite
a document that was already sent, so the invoice stores its own values and replays them:

- **Rate** — re-deriving today's state rate showed the current rate on a prior-year invoice, and
  saving wrote that rate over the original.
- **Bill To** — re-derived from the caseworker's *current* agency, so reassigning a caseworker
  rewrote the Bill To line on every historic invoice the moment it was opened. Generated invoices
  did not store one at all until 2026-09-03, so they always took the fallback.
- **Signature** — `sigId` records which signature certified the invoice. Reopening one used to
  clear the signature and not restore it, so a reprint fell back to the first signature in the
  library — a different named person — and the blank was written back over the record.

## billing-rounding

Two documents round in **opposite directions**, deliberately (owner, 2026-09-01):

- **The invoice bills the authorization exactly.** "The number should be exact on the invoice. We
  can't over bill." Billing over the authorization is what triggers a recoupment.
- **The caregiver task sheet is padded slightly over** — up to the next half hour, minimum 15
  minutes of headroom. The agency must never deliver less time than was authorized.

A test pins the invoice as unpadded. Do not "fix" them into agreement.

### Per-visit totals on the task sheet (2026-09-10)

Caregivers had no number to clock against. The sheet groups the rows by how often each task runs —
every day / N days a week / N days a month — totals each group, and tells the caregiver to add up
whichever lines apply to the day in front of them.

A single flat average (the padded month divided by 28) was built first and then **removed**. The
"average day" does not exist: with everyday tasks at 55m and a laundry day at 2h 35m, an average of
2h 15m was wrong on all seven days, and sitting next to the everyday total it read as a
contradiction. Dropping it also removed a real payroll cost — covering a whole month from one
number meant dividing by 28 rather than 30, which at ~5 unbillable hours a month per client was the
price of never being under. Group totals carry no such cost: they come from the authorized per-task
times directly and round up only to the next 5 minutes.

Owner, 2026-09-10: *"7 days a week should be this much time per day. Per 3 days. Per 2 days. Per 1
day."* and *"Its okay if they go over but not under."*

Frequencies come from `_dhsFreqSpec`, the same reading the invoice day grid uses — deliberately not
a second parser, because two readings of that column is how "Twice per month" was dropped once
already. An unrecognised frequency is shown labelled as written rather than silently omitted.

Do not round group totals down, and do not reintroduce a single blended daily figure.

## approval-by-month

Release 9.2, 2026-12. A client had one authorization, so importing a January renewal of 40 hours made a
missing November bill 40 hours too, and the over-billing check compared it with the same 40. An import
that starts in a later month now keeps the approval it replaces in `authorization.prior` (inside the same
stored record, so no migration), and `authForPeriod` picks the one in force for the month being billed.
With none, the month is not generated and its draft is held. Changing the date by hand asks whether it is
a renewal or a correction, because a corrected typo must not leave a false approval behind. Renewals
imported before 9.2 have no earlier approval on file.

Drafts are also held when the Medicaid ID they print is not the client's, and when their rate is not the
one in Settings, unless the owner accepts that rate for that month. Only drafts are checked; a Submitted
or Paid invoice still prints exactly what was sent.

Release 10.1: importing an older form files it for its own months and leaves the newer approval current
(it used to replace it, so re-importing December erased January).

## partial-first-month

Release 10.1. The import suggests the 1st as the service start even when the approval starts mid-month, and
bulk generation looked only at the start date, so a client approved on the 16th was billed the whole month.
`_partialFirstDay` is now the one rule: in the client's first month, the later of the service start and the
approval's date. The owner picks full or prorated; the app never does. A mid-month approval for someone
already in service (an earlier start date, approval or invoice) is a renewal and is billed as a whole month
on the new approval.

## billed-time

Release 10.1. An invoice's time is what the printed form certifies (`_billedMins`): page 1, or the
billing-period total when page 2 is included. That total stays filled in while page 2 is hidden, so
Billing, the export and the approval check used to read a number the form did not print.

## authorization-totals-disagree

A DHS-1210-A packet can state the approved monthly total twice and the figures can differ. One real
packet reads "62 Hours and 20 Minutes" in the cover letter while its MDHHS-6064 task table prints
"Total per month 62:21", and the task rows sum to 62:21 exactly.

**The task table wins:** it is the provider billing form, its own rows add up to it, and MDHHS has
paid against it. Taking the letter's figure billed a minute less than authorized on every invoice
for that client. Where the two disagree the import says so rather than choosing silently.

## day-grid-derivation

The MSA-1904 day grid is built from the **Number of Days** column, not by dividing Time-per-Month by
Time-per-Day. "2 days per week" in a 31-day month is 9 visits; dividing the times gave 8.

Tasks are anchored to weekdays so the sheet reads like a real schedule, one weekday pattern per task
group, walking forward a day per month. Travel time rides with the task it serves.

**Open issue:** the grid is *generated* from the authorization, and the owner's signature certifies
it. MDHHS describes the MSA-1904 as "an accurate record of the authorized Home Help services that
were provided on each day of the billing period". The sound fix is capturing actual caregiver visit
days. Raised 2026-09-01 and 2026-09-03; the owner is aware and has deferred it.

## email-subjects

No client identifier in any email subject, ever. A subject line sits unencrypted in server logs,
backups and phone notification previews.

- Invoices send the bare literal `INVOICE` from both the bulk and single paths.
- Document emails name the **form** — the app's own category, or "Document". Not the filename
  (files are routinely named after the client) and not a typed category (free text, and people type
  the client's name into it).

## roster-merge

What survives a background roster load: the server is authoritative for rows it returns; a **failed**
local save wins over it; a never-synced local addition is kept; a previously-synced row the server
no longer returns was deleted elsewhere and is dropped.

**Known consequence:** only unsynced rows survive an *empty* server response, so a transient empty
response empties the visible roster until the next load. The rows are safe on the server. Left
unchanged deliberately — altering sync semantics is how new bugs get made — but pinned by a test so
it is a decision rather than a surprise.

## backup-and-restore

Restore drops the concurrency token (`_rowVersion`) every record was backed up with. `expected_version`
means "the row I last read"; a restore has read nothing — it is a deliberate overwrite. Replaying the
backup's token made every record that still existed on the server reject the write, so a restore over
live rows wrote **nothing**, reported "NOT FULLY RESTORED — check your connection", and could never
succeed on retry. Restoring onto deleted rows always worked, which is why it hid.

Backups are also tagged by environment (`_staging`, `_local`). Every environment writes to the same
OneDrive folder and the automatic backup is named by date alone, so a staging session took
production's slot for the day — it happened on 2026-09-01.

Since Release 2 (2026-12), restore fills gaps instead of overwriting. A client already here keeps
its details and invoices; the backup only fills empty fields and adds billing months that are
missing. An old backup used to turn a Submitted invoice back into its Draft. A client restored in
full is still a deliberate overwrite.

Since Release 5.2 the server makes that comparison (`POST /homecare-clients/restore`), against the
real record instead of this browser's copy, which could be stale. It creates missing clients, fills
only empty text fields (never status or yes/no flags), adds missing months, and rolls a client back
whole if anything fails. Sent or paid invoices come back only for the owner. The browser no longer
merges a backup itself; it reloads from the server afterwards. A save that finds its client deleted
on the server always asks before recreating it.

Only the account owner can make a backup with full SSNs and MI Login passwords; staff get the masked one.
The check is in the screens. The server still gives signed-in staff one number at a time, because the work
needs it, but only once the view is logged: no log row, no number.

## archive-not-delete

Owner decision, 2026-12-19. Financial history is never deleted. A client with any Submitted or Paid
invoice cannot be deleted by anyone, the owner included; it is **archived** instead (status
`archived`). Archived clients are hidden from the client list (choose Archived in the status filter
to see them), never billed, and come back by changing their status. A client with only Draft
invoices can still be deleted, and its drafts go with it.

The server enforces this (409 on delete) and so does the database: the Invoices foreign key no longer
cascades, so a client row with invoices cannot be removed by any route.

## invoice-sends

An email cannot be unsent, so every invoice send is recorded on the server in three steps: the
invoices are **claimed** before Outlook is asked to send, then the outcome is recorded as **sent**
(the server marks them Submitted), **failed** (Outlook refused; safe to send again) or
**uncertain** (no answer, so nobody knows). An uncertain send is never retried automatically: the
Billing page lists it, the owner checks Outlook's Sent Items, and marks it "It was sent" or "It
wasn't sent". A claim that never reports back counts as uncertain after 15 minutes. Re-sending an
invoice that is already Submitted stays possible from the invoice screen, as a deliberate choice.

One invoice is held to the same checks as the monthly run (Release 10.1). The owner may confirm past a
missing agency, signature or a different rate; never a wrong recipient, ID, total or approval. A Submitted
invoice re-sent for the same time skips the approval check, since its approval may have been replaced.

The email history keeps the same three answers. A lost answer reads Unconfirmed there and in its CSV, never
Failed, and the owner's later check of Sent Items is its own entry.

Staff may create and edit Draft invoices only. Submitting, marking Paid, unlocking and deleting are
the owner's, and a Paid invoice's content cannot change, even by the owner, until it is unlocked
back to Draft. The server enforces all of this.

## sent-version

Release 10.2, 2026-12. Saving a change to a Submitted invoice used to replace the only record of what the
caseworker received, even when the new email was refused. The sent content now stays inside the invoice's
data as `lastSent` until a later send is accepted (told by the send state and claim time, so no second write
has to succeed). Until then Billing, the export and the PDF archive use the sent version, and the invoice
says the change has not been emailed. Setting an invoice back to Draft is still a deliberate "this was not
sent" and keeps no copy.

## memory-store

Release 5.3, 2026-12. Clients, invoices, rosters, tasks, signatures and the activity and email logs
live only in the open page's memory (`_store`, same calls as localStorage). The server is the only
real copy. Before this they sat in localStorage, wiped on tab close, idle timeout and sign-out, but a
crash or force-quit left them on the computer, and a full store made saves fail. Preferences (column
widths, page sizes, state rate, agency, PDF mode) and non-personal flags stay in localStorage. On load,
any business data an older version left in localStorage is deleted. `BIZ_KEY` lists the keys.

## changed-fields

Release 5.4, 2026-12. Each client keeps `_base`: the record as the server last confirmed it (no id,
no SSN). A save sends only the fields that differ from it, plus the version it started from. The
server requires that version on every update and refuses a stale one (409). On a 409 the app fetches
the current record: if the other person changed none of the same fields, it re-sends its fields once
on their version and reloads to show their change; otherwise it asks the user to reload. A save that
includes an SSN is never re-sent automatically, since the stored SSN can't be compared.

## renewal-task-keys

Release 6.2, 2026-12. A renewal task (carrier authorization ending, DHS-1210 reassessment) is found by
`renew-carrier:<client id>` / `renew-dhs:<client id>`, not by client name and wording, so a rename
never makes a second one. The server keeps one open task per key. A task made before keys existed is
matched by name and wording once and given the key. A completed reassessment for the same date is left
alone; a new date gets a new task.

## signing-links

Release 6.2, 2026-12. The code in a signing link goes after `#` (never sent to any server) and the page
removes it from the address bar. A resend is one database transaction: it refuses if the document is
already signed, creates the new link and revokes every other open link sent to that person for that
document. The page allows one resend at a time per request.

## upload-retries

Release 6.2, 2026-12. Each file keeps an upload id until the server confirms it. The stored name comes
from that id and the server never overwrites, so a retry after a lost answer is recognized
(`existing: true`) instead of stored twice.

## owner-attention

Release 6.3, 2026-12. The owner's dashboard lists what went wrong unattended: invoice and birthday
emails whose outcome is unknown, birthday emails Microsoft kept refusing, a weekly backup that failed or
is 14+ days old, and a restore where some records failed. Staff never see or request it. The browser
that runs a backup or restore records the result on the server (settings keys `backup_last_ok`,
`backup_last_fail`, `restore_last`). An incomplete restore stays listed until the owner dismisses it;
the others clear themselves when fixed.

## rename-safety

Release 7.1, 2026-12. A client save sends the name only when the name changed, so a save from a page
that still shows the old name can't undo someone else's rename. The edit form remembers what each field
showed when it opened and saves only the fields this person changed; a field another person changed
meanwhile keeps their value. When a reload finds a client under a new name with the same id, the open
page, any unsaved edits and the client's tasks follow the new name, with a message.

## client-ids-in-history

Release 7.2, 2026-12. Audit rows and tasks about a client carry the client's database id; the name is
kept too, as what the client was called at the time. Old rows were linked only when the match was
certain (see migrate-release7-2.sql); the rest stay unlinked and are still found by the client's current
name, as before. AuditLog's column is `homecare_client_id`, not `client_id`, because the table also holds
caregiver and caseworker rows.

## client-notes

Release 7.3, 2026-12. Client notes are separate entries with the author (from the sign-in) and the time,
newest first. They can't be edited or deleted; a correction is a new note. The old notes box became each
client's first entry, labelled "Earlier notes", and its column is left in place. Notes stay when a client
is deleted, like documents. Typing in the box is a draft until Add note, so a half-written note is never
saved by itself.

## client-store-by-key

Release 7.4, 2026-12. The browser's client store (`lhca_clients`) is keyed by a fixed key per client:
`c<database id>`, or `n<random>` for a client the server hasn't confirmed yet; the key never changes, even
when the id arrives. `getProfiles()` builds the name-keyed view the screens still use, and
`saveProfilesLS()` maps it back by key, then id, then name. The memory-only SSN and sync signature are
kept by the same key, so they can't follow a name to the wrong person. The duplicate-name block is still
needed until the screens read by id (7.5–7.7).

## open-client-by-key

Release 7.5, 2026-12. The page that's open follows its client's store key, not its name: `saveProfilesLS`
moves `activeProfileName` when that key's name changes, so every caller that still reads
`getProfiles()[activeProfileName]` gets the same person after a rename. Lists open with `openClient(key)`,
which looks the name up at click time. "Recently viewed" lives in localStorage, so it holds only `c<id>`.

## invoice-actions-by-key

Release 7.6, 2026-12. Billing code that captures a client and acts later (after a confirm, or when the
server answers) captures `_clientRef(name)` and resolves it with `_nameNow(ref)` at that moment. A rename
in between lands the change on the same person; a client deleted in between means nothing is written.
`syncNewInvoices` sends the record's own `_dbId`, not the name-keyed id map. The monthly send was left
alone: it reserves and records invoices by invoice id and works from one snapshot.

## task-link-id-first

Release 7.7, 2026-12. `_linkTaskClient` trusts a task's client id over its name: if the linked client
still exists the name is refreshed from it, and a name lookup only links tasks that have no id. Changing
a task's client goes through `_taskClientFields(key)`, which sets name and id together (or clears both).
`_forgetDeletedClient` clears the id with the name and does so before removing the record, or the save
would relink the task to the client being deleted.

## load-by-id

Release 7.8, 2026-12. The store has two views over one set of record objects built once per tick:
`getClients()` by store key (every client) and `getProfiles()` by name (the first client of each name).
The server load builds its copy under `c<id>` and `_mergeClientsLoad` matches local records by `_dbId`,
so a same-name pair never collapses and a rename elsewhere keeps the local key. `saveProfilesLS` treats a
client missing from the name view because another client has its name as hidden, not removed. The open
page follows `_activeKey` before its name; with no key it adopts the key of its name. `_mergeProfilesLoad`
stays as a names-in/names-out wrapper for older callers and tests.

## restore-by-id

Release 7.9, extended in 9.5, 2026-12. A restore never decides that two records are one person because
the names match. A client id means something only in the database it came from, and a rebuilt database
hands the same numbers to other people, so the database has a name of its own (settings key
`database_id`, made once by the server) and a backup records it. The server matches in this order: the
owner's answer; a client restored earlier from the same record (`restore_key`, kept as the client's
create key, so repeating a restore into a rebuilt database adds nobody twice); the backup's id, if the
database is the same and the Medicaid ID and birth date don't both say otherwise; one client with the
same name and Medicaid ID. Anything else with a name that is already here is put to the owner: same
person, a separate client, or skip. Two records of one name in a file are two people: what one became is
never offered to the next. A file from before 9.5 has no database name; its address stands in for it.

A restore only adds. Supervisors and caregivers go first, then caseworkers, then clients, each with
`only_if_missing`, so a worker who is already here is not changed, whatever this browser believed.
Notes are restored with their author and time, and each note here accounts for one in the file ("No
answer" on Monday and on Tuesday are two). Uploaded files are not in a backup. They are stored under
the client's id, so a rebuilt database must start with its own storage container, or a client given an
old number would show someone else's files.

## backup-contents

Release 9.5, 2026-12. The OneDrive backup and the downloaded one are the same file, made by
`_buildBackupPayload`: everything, dated notes included, with `_manifest` counts. A full backup that
could not read an SSN or MI Login password it knows is stored is marked: in the file (`_incomplete`), its
name, the dialog, and again when someone restores it. The weekly backup runs only for the owner, into
the owner's OneDrive; it is masked but still names clients, and the app does not encrypt it. Encrypting
it would need a key kept somewhere it can be recovered from, which is not decided.

## audit-name-rows

Release 7.9, 2026-12. Audit rows written before the client id was recorded carry only a name. A client's
history shows such a row only if exactly one client has that name now and the row is not older than the
client (a day's slack for a client created in the browser before its first save). That keeps a deleted
client's or a namesake's history off someone else's page; the rows stay in the log. Caregiver,
caseworker and Health histories are unchanged. Home Care document rows now record the id, and the older
ones were linked by the `[homecare:N]` id in their own text, never by name.

## client-page-by-key

Release 7.10, 2026-12. The client page works on a client reference: the store key (`c25`, `n…`), or a name
from older callers. `_recOf(ref)` and `_nameOfRef(ref)` resolve one; `_curRef()` is the open client's,
`_isCurClient(ref)` asks whether it is still open, `_saveClientRef(ref)` saves by key, and
`_auditClientRef(ref, action)` logs with the client's id. `curClient()` looks the key up among all clients,
so a twin hidden from the name view is found. If code sets only the name, `_syncActiveKey` takes that
name's key, since the two always change together otherwise. The name→id map answers only for a name one
client has. Anything that waits (a dialog, a scan, a fetch) captures the reference first and checks it
afterwards; the no-stale-record-writes sweep now counts `curClient()` and `_curRef()` as reads of the
open client.

## lists-by-key

Release 7.11, 2026-12. Lists read `getClients()` (every client by store key), not the name view, and
carry the key to whatever the row opens. Names are looked up when shown (`clientNameOf`), and
`_byClientName` sorts keys by name. `navDetail` and `_setActiveClient` take a key or, from older
callers, a name. Where only free text names a client (the activity feed), a link is made only when
one client has that name. Exported invoice-PDF folders add the Medicaid ID when two clients share a
name, so neither overwrites the other.

## billing-by-key

Release 7.12, 2026-12. Invoices and billing carry the client's store key from the row or page that
starts them to the save. `saveProfileSP` takes the key from the record (`data._key`) and writes its
results (row version, id, sync marks, unsaved flag) back through `_recOf`, so a namesake never gets
another client's. When a client's server row is gone, a row with the same name is adopted only if it
is the only one and no other client already holds it; otherwise a new row is made. Dialogs remember
the invoice itself (id, else period and save time), not its position in the list. Auto-generate undo
records store the client's id and key; records from before keep working by name. Billing rows, send
groups and form pickers list every client; namesakes are told apart by Medicaid ID.

## backup-by-key

Release 7.13, 2026-12. Backups and JSON exports key clients by store key, each record carrying its
name in `_name`, and mark the file `_clientsKeyedBy:'store'`. A name-keyed file could hold only one of
two clients with the same name. Restore uses the file key only as an index: the name it sends is the
record's, and ids are trusted only from the same database (restore-by-id). A file without the marker
is an older name-keyed one; it is restored as before, and the summary says it may be missing one of a
same-name pair.

## name-only-records

Release 7.13, 2026-12. Tasks, renewal reminders and history entries written before ids carry only a
client name. One is given to a client only while no other client has that name (`_nameIsUnique`):
shown on its page, matched as its renewal, moved by a rename. Otherwise it stays as it is, visible in
the task list, linked to no one, so nothing about one person is shown or acted on as another's. The
assistant labels namesakes "Name (Medicaid ID n)" and acts on a shared name only with that label.

## name-view-retired

Release 7.14, 2026-12. The app no longer keeps a name-keyed view of clients or a name→id map. Every
client is read by store key (`getClients`), and its id is the record's `_dbId`. Where a name is all
there is (an older caller, a link, a label), it finds a client only when exactly one client has that
name (`_clientKeyFor`); with two, it finds none, and the action stops rather than guess. `lhca_id_map`
from an older version is folded into the records once (a name one client has, no id yet, id not taken)
and deleted. The open client follows its key through a reload; a rename elsewhere is reported, never
used to move the page. Tests that set clients up by name use helpers in tests/harness.js.
A page that has a key is never moved to another client by name: if its client is deleted elsewhere the
page closes. Invoice PDFs are made one at a time (`_captureInvoiceFor`), since every capture fills the
same form. A task linked by id keeps that id even when the client is not loaded here.

## same-name-clients

Release 7.15, 2026-12. Two Home Care clients may share a name. The database's unique name index is gone
(a plain index replaces it), and the app no longer refuses a name in use: creating or renaming onto one
shows the existing clients (Medicaid ID, birth date, city) and asks whether this is a different person,
because a repeat name is more often the same person entered twice. Everything else already identifies
clients by key and id (Releases 7.8–7.14).

## caseworker-by-id

2026-12. A client's caseworker is found by the linked id (`_clientCaseworker`). The stored name is used
only for an older client with no working link, and only when exactly one caseworker has that name; two
caseworkers may share a name. A client linked to a caseworker who was deleted has none (9.4): the stored
name is not used, since it may now match a namesake. The old `id===X || name===Y` search could return an earlier caseworker
whose name matched over the linked one. `migrate-link-caseworkers.sql` (backend) links name-only clients
whose name matches one caseworker and lists the rest for a person to pick.

## invoice-delete-drafts-only

Release 9.3, 2026-12. Nobody, the owner included, can delete a Submitted or Paid invoice: it is the billing
record. One marked by mistake goes back to Draft first, which leaves both steps in the history. The server
checks the version, refuses while a send is open, and writes the history line itself.

## form-opened-with

Release 9.4, 2026-12. A profile form remembers the record it was filled from. On save, a field this form did
not change keeps the newer value; a field both people changed is asked about, with both values shown, and
nothing is saved until the person chooses. The invoice editor does the same with the invoice's contents.
Its status is left out: sending an invoice changes that, and is no one else's edit.

## create-key

Release 9.4, 2026-12. A new client carries a key made and stored here before the request. A retry after a
lost answer sends the same key and gets the first row back, so one person is never two. Restoring a client
someone deleted works the same way and sends the whole record; the old look-up by name is gone.

## screen-lock

Release 9.6, 2026-12. After 45 minutes without a click or key in any tab, the app locks: its data and its
whole page are removed, and `lhca_locked` stays in the browser so a reload cannot reopen it. Microsoft must
then ask for the password again (`prompt: login`). The clock is read, not only a timer, so a computer that
slept past the limit locks on waking. A lock or sign-out in one tab ends the others. Every token comes from
one remembered account (`_account`), never from whichever account is listed first.

## signing-links

Release 9.6, 2026-12. A signing link goes to the caregiver as they are on file; the server reads the name,
address and birth date itself and allows one live link per caregiver and document. Correcting the address or
birth date cancels open links. Before the birth date is right the page names no one and no document. The page
cannot see whether a document inside its frame was read, so the signer says so, and can open it in a new tab.

## history-after-save

Release 9.7, 2026-12. A history line used to be written when Save was pressed, so a refused or failed save
still read as done. It now waits with the record and travels inside the save; the server writes it after the
change is stored and answers `audited`. A server without that field leaves it to the page. A failed save keeps
its line for the retry; a conflict or a save that changed nothing drops it.
Adding a client, staff member or invoice records a line the same way. The server does not write lines for a new
client or for supervisors, so the page does.

## email-subjects

Release 9.7, 2026-12. A subject shows on a locked phone and in mail logs, so it never holds a client's or
caregiver's name, Medicaid ID or birth date, nor a document's title in a signing invitation. The app writes the
MSA-4676 subjects itself, and the composer refuses one that names somebody. The message body may.

## signature-on-invoice

Release 9.7, 2026-12. An invoice records which signature certified it before its PDF is made, so a reprint shows
the same one. With one signature on file it is used; with more, the owner is asked once per visit. A missing
choice is never filled in with the first signature on the list.
Signatures are private to the account that made them: a staff member's copy of an invoice the owner signed
prints without the signature and says so.

## reassessments-off

2026-12-22, owner. MDHHS reassessment dates were our own guess (effective date plus six months), they were not
right, and nothing was being done with them. `REASSESS_ON` in app.js hides them everywhere: Home, the client's
Overview and Authorization tabs, the import summary, the caregiver task sheet and email, and the automatic tasks.
Saved dates and tasks are kept, not deleted, and the date is still filled in on save. Before turning it back on,
decide how the date should be worked out and correct the saved ones. Carrier authorization end dates are real
dates from the carrier and stay on.

## invoice-form-fixed

2026-12-22, owner. The state invoice form, its checkboxes and its printed page stay as they are: that layout is how
Home Help wants it. Design work may change the screens around it, not the form. tests/design2.test.js fails if the
form's markup, styling or print rules change; update its sums only for a change the owner asked for.

## screen-dates

2026-12-22. Screens show "Jan 5, 2026" and "Nov 2026" (`showDate`, `showWhen`, `_monthShort`). Saved values, exports,
printed forms, emails and text typed into fields keep MM/DD/YYYY and MM/YYYY.

## assistant-privacy

2026-12. The AI model gets no client details. What is typed has names, emails, phones, IDs, street
addresses and birth dates swapped for stand-ins ([name 1], [value 2]) before it leaves the browser; tool
results are only counts, yes/no, months, codes and stand-ins ([client 1]), built field by field in
`_asstForModel`, and the details are drawn on screen by `_asstCard`. The real names go back in on this
computer: in the reply shown, and in the email box (`_asstLetter`, which refuses another client's
stand-in). A new question carries the last two questions and answers, never their lookups. The server
checks all of it again (`src/aiPrivacy.js`) and refuses pages older than this. A new tool or field must
be added in both places. Known gap: a misspelled name, or one not in the CRM, is not recognized.

## tasks-one-list

2026-12. Tasks is one list by day (Overdue, Today, Coming up, No date, Finished), the same design as the
Health CRM; no tabs. A waiting task sits under its follow-up day and says who it waits on. The add line
reads a day and a client out of the words and shows how it read them. A time of day stays in the words,
since the server keeps only the day. A client is filled in only when one matches; a first name shared with
another client, a caregiver or a caseworker asks which. The task window saves only the boxes that were
changed, so someone else's change to another box is not undone.

## settings-menu

2026-12. Settings is a menu beside one section at a time, the same design as the Health CRM; on a phone the
menu comes first. Sections are hidden, not rebuilt, so typing survives a look at another section or a
reload of the data. "Clear All Drafts" is gone: nothing has written those drafts for a long time.

## reports-layout

2026-12. Missing invoices first, then invoices by client with month and status filters, then by month. The
missing check still uses clientDueForInvoice, but opens on last month, as Home and Billing do; it used to open
on the newest month with any invoice, which moved ahead as soon as one was made early. Clients with no start
date can't be checked, so they are named instead of silently left out. The export is always every invoice.

## shared-page-details

2026-12. Every page has one h1 title (28px, 22px on a phone) at the same height, the same margins, and two
button sizes, .btn and .btn-sm, with no one-off sizes in the markup. Client pages, New client and an open
invoice keep Clients highlighted in the menu. The invoice and state form pages keep their old button size on a
computer, so nothing on those pages moves.
