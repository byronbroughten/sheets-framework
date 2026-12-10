# Class shape

Style fragment. The one-line rules live in [`docs/code-style.md`](../code-style.md); this file holds the reasoning and the worked examples. The general class-shape reasoning (splitting a class, behaviour on the class owning its data, props as identity) is in `@byronbroughten/code-style`'s `docs/code-style/class-shape.md`, and the no-inheritance rule in its ADR 0001.

Grep `^## ` for the rule you're applying and read that section. The tiers' classes still extend their Base classes; they move to the shape below as the general no-inheritance rule's migration reaches them.

## Coordinator classes

When code coordinates other stateful objects (other Operators, a Spreadsheet), write it as a **coordinator class**: callers build it with `init`, it extends nothing, and it holds the shared state as one plain container with no methods.

This was mined from the framework tiers. It does **not** govern business endpoints: an endpoint is a plain entry with module-private helpers, matching the endpoints already in the registry. Reach for a class only once a file is unwieldy. What unwieldy meant, the one time it was crossed: an app's ledger endpoint held eighteen free functions, and almost every one existed to thread a collaborator through: the spreadsheet appeared in six of their signatures, the occupancy id in three. What made it unwieldy was the threading, not the line count, and the win was signatures rather than lines.

- **`init`** is how a caller outside the class builds one; **`new`** is how a class builds its own collaborators. `init` takes whatever the caller already holds, nothing at all for an entry point that starts a run, or a live collaborator whose state must be shared, and assembles the state itself. The real constructor takes `{ state }`.
- **Collaborators are lazy getters**, each built with `new` from the same `{ state }`, so every collaborator reads one copy of the state and a getter never caches a copy that could go stale.

```ts
export class SyncCoordinator {
  constructor(private readonly props: { state: SyncState }) {}
  static init(): SyncCoordinator {
    return new SyncCoordinator({ state: initSyncState() });
  }
  get tableConfigOperator(): TableConfigsOperator {
    return new TableConfigsOperator({ state: this.props.state });
  }
}
```

## A coordinator's collaborators

When, how and why a class splits into collaborators is the general rule. `SpreadsheetRaw` is the framework's instance: 26 private helpers in three groups, finishing a gathered fetch, checking that each sheet's Table is where the layout requires, and turning queued changes into a batch update and sending it (#67). What the framework adds:

- **Collaborators get no tests of their own**: the coordinator keeps each public method as a one-line delegation, so its tests already cover them.
- **A collaborator reads `state` directly.** A getter that is only a path into the data, such as one returning `this.state.sheets[gid]`, is a second name for something the state already names.

## Behaviour on the class owning its data: a framework instance

`ColumnConfigsOperator` used to reach through `sheet.headRow("columnId").workingValueArr` and `.hasValue(columnId)` directly; that logic moved onto the Table profile as `get columnIds()` (`TableProfileRaw`) and onto the Table's column resolver as `hasColumnId(columnId)`, so the composition isn't re-inlined at every call site.

`SheetBaseRaw.columnValidationValues(colIndex: number)` was deleted: its one caller always already had its own `colIndex`, so the query moved onto the column as `get valueValidationStrings()`, now on its profile (`ColumnProfileRaw.ts`).
