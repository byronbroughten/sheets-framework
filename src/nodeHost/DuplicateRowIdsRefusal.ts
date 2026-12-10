import {
  sharedRowIdText,
  type SyncDuplicateRowIds,
} from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";

// A send's first flush writes to an API-access Table whose rows share a row ID, so no flush went out; see docs/how-it-runs/chore-dry-run.md.
export class DuplicateRowIdsRefusal extends Error {
  declare readonly duplicates: SyncDuplicateRowIds[];

  constructor(duplicates: SyncDuplicateRowIds[]) {
    super(
      `Rows share a row ID on a Table the send writes to: ${duplicates
        .map(
          ({ table, shared }) =>
            `${table}: ${shared.map(sharedRowIdText).join("; ")}`,
        )
        .join(" | ")}. No flush went out.`,
    );
    this.duplicates = duplicates;
  }
}
