# The chore and its dry run

What a chore is, how one is written and where it lives: [Chores](../architecture/chores.md).

## Running a chore, and its send's snapshot

```
sheets-framework chore                   # list the chores
sheets-framework chore <name>            # dry run: read the sheet, print what it would write
sheets-framework chore <name> --json     # the same, as raw request JSON
sheets-framework chore <name> --send     # apply it
sheets-framework chore <name> --send --confirm <token>   # apply it, held items included
```

**A chore's `--send` is gated on entered data as `sync`'s is** ([sync's gate](./sync.md#syncs-entered-data-gate-and---confirm)): a flush that could lose entered data is held until `--confirm` gives the token its dry run printed. Its held list goes to the package's `.probe/chore-held.json`, and a held send prints `STOPPED` and the dry run to rerun, then exits 1.

**Every `--send` writes one snapshot file before each of its flushes, so no flush goes out without its undo, and once the run ends adds the plan as the run printed it and prints `undo: npm run <script> -- <snapshot>  (restorable for 30 days, until <date>)`** (`SnapshotFolder` and `SendSnapshotFile` in `scripts/`, which chore and `sync` both call; `NodeHost`'s `keepSnapshot` calls the write). A write that fails throws, and the flush it came before isn't sent. The snapshot keys each held cell by its row ID and column ID, with what it held before the send and what the send wrote, both from the gate's reads and the flush's requests; it reads with one `values:batchGet` only the cells those reads don't cover. A cell whose row ID or column ID is blank can't be keyed; a cell a flush both writes and fills the row ID of is keyed on that ID. The caller names the folder with `--snapshots` and the script with `--restore-script`, the path shown from where npm was invoked; with none named the file goes under the package's `.probe/snapshots/`, which git ignores, and the line names `restore`. Held items the snapshot can't hold are named beside the line as undone only by the spreadsheet's version history, and the dry run's held list has already named the same ones, by the snapshot's own rule. Before writing, the send removes the folder's `snapshot-*` files whose file time is over 30 days old. A dry run writes no snapshot.

## Restoring a snapshot

**`sheets-framework restore <snapshot>` puts each saved column back by its column ID, each cell onto the row its row ID is on now, found through the Table's ID column by that column's column ID; a column the send deleted is first recreated at its saved position, head rows and column ID included** (`SendSnapshotRestorer` in `src/nodeHost/`). Rows matching only by row ID, a restore after rows were added, removed or reordered puts each value on its row. A recreated column comes back with its head rows, column ID and values but not its column type, data validation or number format, and restore lists each such column as left to version history; it doesn't rebuild the type, since resending `columnProperties` turns arrow dropdowns to chips and clears chip option colours ([Creating and updating Tables](../sheets-behaviour.md#creating-and-updating-tables)). When two or more of a Table's rows hold a row ID a saved cell names, it writes nothing, names each such row ID with its rows, and exits 1. It lists a saved cell whose row ID no row holds now as left to version history. It finds a recreated column's Table by the `tableId` the snapshot recorded, and lists a saved column whose tab or Table is gone as not restored; it never inserts a row, writes no snapshot of its own, and sends past the gate, since it undoes a gated send. It refuses a snapshot file from before cells were keyed by row ID, and names version history as that send's undo (`readSnapshotFile` in `scripts/SnapshotFolder.ts`).

## Dry-run enforcement and the preview

**Dry-run mode is enforced at the adapter, not at the runner and not at the chore's handle**: a dry run records each request and returns an empty response, whoever calls the flush. Why there: [ADR 0032](../adr/0032-enforce-a-chores-dry-run-at-the-node-hosts-adapter.md). Reads are not gated: a dry run fetches from the live sheet normally, and only sends are suppressed.

The preview is a rendered summary, one line per request, naming the sheet, the range and what changes (`UpdateRequestSummary`). Each capability the framework grows owes the renderer a line format — an accepted recurring cost, because a preview nobody reads converts a decision into a formality. The compiler collects it: `ModeledRequestVerb` in `GoogleSheetsAPI.ts` lists the request kinds the builders may produce, `UpdateRequestSummary` must format each one, and the entered-data gate's `FlushClassifier` must classify each one as held or free, or `tsc` fails. `--json` is the escape hatch for when a line looks wrong.
