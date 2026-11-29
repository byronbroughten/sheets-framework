// One row ID that two or more rows hold, by their sheet row numbers.
export interface DuplicateRowId {
  rowId: string;
  rowNumbers: number[];
}

// A Table by its codebase name, with each row ID it holds more than once.
export interface TableDuplicateRowIds {
  table: string;
  rowIds: DuplicateRowId[];
}

const ownRowIdText = "Give each of those rows its own row ID";

export const duplicateRowIds = {
  // The one phrase for a Table's duplicates, in sync's stop and notice and a chore's refusal.
  lines({ table, rowIds }: TableDuplicateRowIds): string[] {
    return rowIds.map(
      ({ rowId, rowNumbers }) =>
        `${table}: rows ${listed(rowNumbers)} share the row ID ${rowId}.`,
    );
  },
  // The one fix for them, in sync's stop, a chore's refusal and a restore's stop; only a send fills a cleared copy.
  fixLine(rerun: string): string {
    return `${ownRowIdText}, or clear the copies so the send fills them, then ${rerun}.`;
  },
  restoreFixLine(rerun: string): string {
    return `${ownRowIdText}, then ${rerun}.`;
  },
  // Each value held at two or more of the given row numbers, in the order first met; a blank is no row ID.
  of(rowIds: { rowId: string; rowNumber: number }[]): DuplicateRowId[] {
    const byRowId = rowIds.reduce((rowNumbersOf, { rowId, rowNumber }) => {
      if (rowId === "") return rowNumbersOf;
      const rowNumbers = rowNumbersOf.get(rowId) ?? [];
      rowNumbers.push(rowNumber);
      rowNumbersOf.set(rowId, rowNumbers);
      return rowNumbersOf;
    }, new Map<string, number[]>());
    return [...byRowId].flatMap(([rowId, rowNumbers]) => {
      if (rowNumbers.length < 2) return [];
      return [{ rowId, rowNumbers }];
    });
  },
};

function listed(rowNumbers: number[]): string {
  const last = rowNumbers[rowNumbers.length - 1];
  const rest = rowNumbers.slice(0, -1);
  return `${rest.join(", ")} and ${last}`;
}
