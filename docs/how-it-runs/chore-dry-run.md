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

**A chore's send fills the blank row IDs of every API-access Table on the sheet in its first flush, ahead of the chore's own requests, and never writes over an ID** (`NodeHost` with `fillsBlankRowIds`, and `fillBlankRowIds` in `src/nodeHost/`). The IDs are minted from each Table's prefix, the fill's writes pass the gate as writes to blank cells, and later flushes fill nothing; a send that makes no flush fills nothing. A dry run reads the ID columns the fill would and writes no ID, since that read names a held row by its row ID, and the send's held list must match the dry run's. A Table missing from the tab, or missing its ID column, is skipped. Before that flush goes out it runs `sync`'s duplicate row ID check over the ID columns the fill read: where rows share an ID on a Table the flush writes to, it sends nothing, prints a `STOP` block naming the Table, each shared ID and its sheet rows, then exits 1. A request naming no tab, as an all-sheets find-and-replace, counts as writing to every Table.

**A `--confirm` send writes one snapshot file, with the send's plan as the run printed it, and prints `undo: npm run <script> -- <snapshot>` once the send lands** (`SnapshotFolder` in `scripts/`, which chore and `sync` both call). The caller names the folder with `--snapshots` and the script with `--restore-script`, the path shown from where npm was invoked; with none named the file goes under the package's `.probe/snapshots/` and the line names `restore`. Held items the snapshot can't hold are named beside the line as undone only by the spreadsheet's version history, and the dry run's held list has already named the same ones, by the snapshot's own rule. Before writing, the send removes the folder's `snapshot-*` files whose file time is over 30 days old. Which `sync` sends do the same: [sync's gate](./sync.md#syncs-entered-data-gate-and---confirm). A dry run and an unconfirmed chore send write no snapshot.

## Restoring a snapshot

**`sheets-framework restore <snapshot>` puts each saved column back by its column ID, each saved row onto the row that holds its row ID now, wherever rows were added, removed or reordered since the send; a column the send deleted is first recreated at its saved position, head rows and column ID included** (`SendSnapshotRestorer` in `src/nodeHost/`). A recreated column comes back with its head rows, column ID and values but not its column type, data validation or number format, and restore lists each such column as left to version history; it doesn't rebuild the type, since resending `columnProperties` turns arrow dropdowns to chips and clears chip option colours ([Creating and updating Tables](../sheets-behaviour.md#creating-and-updating-tables)). It lists a saved row with no row to land on as left to version history and writes it nowhere: one whose row ID no row holds now is named by that row ID, and one with no row ID, on a Table without an ID column or a row whose ID was blank, by its sheet row. So where the send deleted a Table's ID column, none of that Table's saved values land, the recreated ID column's own included, as no row holds their IDs. It finds a recreated column's Table by the `tableId` the snapshot recorded, and lists a saved column whose tab or Table is gone as not restored; it never inserts a row, writes no snapshot of its own, and sends past the gate, since it undoes a gated send. It refuses a snapshot file whose saved columns don't each carry a `tableId`, one written before the snapshot recorded them, and names version history as that send's undo (`readSnapshotFile` in `scripts/SnapshotFolder.ts`).

## Dry-run enforcement and the preview

**Dry-run mode is enforced at the adapter, not at the runner and not at the chore's handle**: a dry run records each request and returns an empty response, whoever calls the flush. Why there: [ADR 0032](../adr/0032-enforce-a-chores-dry-run-at-the-node-hosts-adapter.md). Reads are not gated: a dry run fetches from the live sheet normally, and only sends are suppressed.

The preview is a rendered summary, one line per request, naming the sheet, the range and what changes (`UpdateRequestSummary`). Each capability the framework grows owes the renderer a line format — an accepted recurring cost, because a preview nobody reads converts a decision into a formality. The compiler collects it: `ModeledRequestVerb` in `GoogleSheetsAPI.ts` lists the request kinds the builders may produce, `UpdateRequestSummary` must format each one, and the entered-data gate's `FlushClassifier` must classify each one as held or free, or `tsc` fails. `--json` is the escape hatch for when a line looks wrong.