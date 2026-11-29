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

// A row's number, or index where the caller counts from zero, with the row ID it holds.
export interface RowWithId {
  rowId: string;
  rowNumber: number;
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
  // Each value held at two or more of the given row numbers, in the order first met.
  of(rowIds: RowWithId[]): DuplicateRowId[] {
    return [...duplicateRowIds.rowNumbersById(rowIds)].flatMap(
      ([rowId, rowNumbers]) => {
        if (rowNumbers.length < 2) return [];
        return [{ rowId, rowNumbers }];
      },
    );
  },
  // Every row number holding each value; a blank is no row ID.
  rowNumbersById(rowIds: RowWithId[]): Map<string, number[]> {
    return rowIds.reduce((rowNumbersOf, { rowId, rowNumber }) => {
      if (rowId === "") return rowNumbersOf;
      const rowNumbers = rowNumbersOf.get(rowId) ?? [];
      rowNumbers.push(rowNumber);
      rowNumbersOf.set(rowId, rowNumbers);
      return rowNumbersOf;
    }, new Map<string, number[]>());
  },
  // The Tables among those given that hold any.
  held(tables: TableDuplicateRowIds[]): TableDuplicateRowIds[] {
    return tables.filter(({ rowIds }) => rowIds.length > 0);
  },
};

function listed(rowNumbers: number[]): string {
  const last = rowNumbers[rowNumbers.length - 1];
  const rest = rowNumbers.slice(0, -1);
  return `${rest.join(", ")} and ${last}`;
}
