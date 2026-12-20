# Engineering rules

Technical rules every change to the Home Care CRM must follow. They exist because the same kinds of
bugs kept coming back (two code reviews, December 2026). `DECISIONS.md` records **business**
decisions; this file records **how the code must be built**. Changing a rule here needs the owner's
approval, the same as a business decision.

Where a rule is checked by an automated "guard" test, the test is named. A guard test fails the build
when the pattern it forbids comes back.

---

## Data and authority

1. **Azure SQL is the source of truth.** The browser keeps a working copy for display only. A save is
   done when the server confirms it, and the copy is then updated **from the server's response**.
   A browser copy never overrides newer server data.
2. **Records are identified by database id**, never by display name. Names are labels. (Clients are
   still name-keyed in the front end until Release 7; new code must not add more name-keyed lookups.)
3. **Business data is not written to `localStorage`.** Only non-sensitive preferences are (column
   widths, page sizes, PDF mode, last-backup time, state rate, agency info). *Guard:
   `guard-storage`* (from Release 5).
4. **Decisions that matter read fresh server data**: billing recipients, restore, duplicate checks and
   permissions never rely on the browser copy.

## Permissions and validation

5. **Every permission and business rule is enforced on the server.** Hiding a button is a courtesy,
   not a control.
6. **Every Home Care endpoint checks the `'homecare'` scope.** *Guard: `guard-scope`.*
7. **The server validates every value it stores**: statuses against a fixed list, numbers as numbers,
   lengths against column sizes. Unknown values are rejected, not stored.
8. **Billing is the owner's.** Staff may create and edit **draft** invoices. Only the owner may
   submit, mark paid, unlock or delete an invoice. A paid invoice's content cannot change until the
   owner unlocks it.
9. **Financial history is never deleted.** A client with any submitted or paid invoice is archived,
   not deleted, by anyone, the owner included. The database enforces this too (no cascading delete
   of invoices).

## Saving and concurrency

10. **Every update to an existing record carries the version it was based on.** The server rejects a
    stale version with 409 and the user chooses what to do. No silent merges.
11. **A save sends only what the user changed** (from Release 5). Unchanged sensitive values (SSN,
    MI Login) are never in a routine save.
12. **"Saved" means the server confirmed it.** Success messages, toasts and indicators reflect
    confirmed writes only. A partial success says exactly what failed.

## Email, money and retries

13. **Any operation that sends email or moves money handles retries and uncertain outcomes.** It
    claims the work on the server first, then sends, then records one of: sent, failed, or
    uncertain. An uncertain outcome is never retried automatically; it is shown to the owner.
14. **Every network call has a timeout.**

## Sensitive data

15. **Sensitive values (SSN, MI Login) are fetched only when needed**, are not kept after sign-out,
    and a response that arrives after sign-out is discarded.
16. **Data rendered into the page is escaped**, including attributes, class names and URLs. Use the
    shared escaping helpers; never concatenate raw data into HTML. *Guard: `guard-html`.*
17. **No client identifier in any email subject** (see `DECISIONS.md#email-subjects`).
18. **Real client information is never used in development or testing.** Dev and tests use fictional
    data only.

## Errors

19. **Errors are visible and actionable.** No silent catch on a save, send or delete. The user is told
    what failed and what to do.

## Shared mechanisms

20. **New code uses the shared mechanisms** instead of writing its own: API requests, saving and
    loading, permission checks, validation, escaping, auditing, automatic tasks, email sending and
    sensitive-field retrieval. If a mechanism is missing, add it to the shared layer, not to one feature.

## Testing

21. **Every confirmed bug gets a regression test** where practical. Important safeguards are
    mutation-tested: remove the safeguard and confirm a test fails.
22. **Tests run automatically** on every pull request and before every backend deploy. A failing
    test blocks the release.
23. **Each release has a migration preflight, a rollback plan, and keeps the front end and backend
    compatible during deployment** (migration → backend that accepts old and new requests → front end).

## Scope

24. **No unnecessary functionality, dependencies, infrastructure or cost.** Plain JavaScript, no build
    step, no framework.
25. **Existing business decisions are not changed without the owner's approval.**
