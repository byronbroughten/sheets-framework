# Comments: reasoning and examples

Disclosed from [`docs/code-style.md`](../code-style.md). The comment rules, the navigation block's included, are in `@byronbroughten/code-style`'s `docs/code-style.md`, "Comments", with their reasoning in its `docs/code-style/comments.md`.

## The framework's navigation blocks

A navigation block is at most 10 lines, and most files have none. These five framework files are the only ones allowed one:

- `src/02_SpreadsheetRaw/SpreadsheetRaw.ts`
- `src/02_SpreadsheetRaw/TableRaw.ts`
- `src/04_SpreadsheetNamed/TableNamed.ts`
- `src/05_Operators/SyncCoordinator.ts`
- `src/06_API/EndpointRun.ts`

Copy one of them for the shape. The set is small on purpose: a new block is the exception, not the pattern, and every other comment stays one line.
