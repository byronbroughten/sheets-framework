# Naming

Style fragment. The one-line rules live in [`docs/code-style.md`](../code-style.md), "Casing"; this file holds the reasoning and the worked examples. The general naming reasoning, collaborator names included, is in `@byronbroughten/code-style`'s `docs/code-style/naming.md`.

Grep `^## ` for the rule you're applying and read that section.

## A sheet is unmarked, a row takes `Row`

`const occupancy = ss.table("occupancy")` is the sheet and `occupancyRow` is one of its rows, so the same identifier never means a sheet in one endpoint and a row in another (#22). Sheet locals outnumber row locals, which is the count "Give the common case the unmarked name" asks for before deciding which case goes unmarked, and a spelled-out `Row` reads to someone who has never opened the codebase where a coined abbreviation does not.

## Google's API names stay at the wire

Anything that spells a Google API object, request or field keeps Google's spelling: `GoogleProtectedRange`, the queued request kinds `"addProtectedRange"` and `"deleteProtectedRange"`, the fields `protectedRangeId` and `unprotectedRanges`. Everything above that takes the glossary term, so the framework type is `EditProtection` and the sheet reads `editProtections()` (#70). Before #70 the framework used both, and `removeEditProtection(protection: ProtectedRange)` put the two names for one thing in a single signature. The general rule that an outside API's enum strings keep its spelling is the same boundary.

## A multi-row delete is `SHOUTING_SNAKE_CASE`

`TableIdentified.DELETE_ALL_DATA_ROWS` and the `TableNamed` method that delegates to it are the instances. Nothing else in the codebase is spelled that way, so the shout is the warning: a caller can't reach one by reflex and wipe rows it meant to keep. It stays shouty even once a guard makes the operation safe; the point is that the reader stops, not that the operation is unguarded.

## The controlled verb list

This is the list's one home. **It reserves each listed verb for its meaning, and each listed meaning for its verb**: a framework method never uses a listed verb for anything else, nor a new verb for a meaning already on it. A collaborator's role is the agent noun of its verb, so the list names collaborators too: `SpreadsheetFlusherRaw` is named for `flush`, not `update`, because `update` means a local change and the flusher sends the batch. A verb the list doesn't name is free in its everyday sense, as `build` in `IdNameMapBuilderOperator` and `rewrite` in `SpreadsheetRefusalRewriterRaw` are, so the list grows only when a meaning needs reserving, not with each new job (#347). A closed list made every new job claim another bare English word:
- `fetch`: actually hits the live Sheets API
- `integrate`: merges a fetched snapshot into local state; no API call, so it is never `fetch`
- `prep`/`gather`: queue state locally before a fetch (`prepFetchX` queues only; `gatherFetchX` queues *and* fetches); `gather*Operation` also builds a queued write into its operation at flush, as `TableColumnTypeGathererRaw` does
- `update`: writes a local/queued change, not yet flushed
- `queue`: stages a write on a sheet's or row's write queue; the flusher gathers it into an operation. Internal to the queue layer, which never says `update`
- `append`: adds a new row
- `create`: builds something new on the sheet, a tab or a Table, with the IDs it needs
- `ensure`: idempotent guard: make this true, no-op if it already is
- `validate`: asserts an invariant, throws on failure
- `init`: factory setup
- `sync`/`flush`: coordinate multiple operators / send a batched write
- `discard`: drop queued changes without sending them; the counterpart to `flush`
- `classify`: sort a flush's requests into held and free
- `judge`: decide one request's cells against the run's reads
- `track`: follow cells across a flush's shifts

The list governs framework methods.
