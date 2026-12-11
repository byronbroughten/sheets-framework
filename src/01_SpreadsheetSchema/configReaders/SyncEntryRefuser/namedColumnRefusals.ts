import type { SyncRefusal } from "../syncRunResult.ts";
import type { RenamedColumnNames } from "./RenamedColumnNames.ts";

export interface ColumnNamedAt {
  table: string;
  path: string;
  column: string;
}

// What a Table entry lets a rule or brace name: its columns, the ones its `newColumns` create, and its renames.
export interface NameableColumns {
  names: string[] | undefined;
  renamedColumns: RenamedColumnNames | undefined;
}

// Only an unknown name is checked against the run's renames before `unknown` refuses it.
export function namedColumnRefusals({
  at,
  columns,
  unknown,
}: {
  at: ColumnNamedAt;
  columns: NameableColumns;
  unknown: () => SyncRefusal;
}): SyncRefusal[] {
  if (columns.names?.includes(at.column)) return [];
  const renamed = columns.renamedColumns?.refusals(at) ?? [];
  if (renamed.length > 0) return renamed;
  return [unknown()];
}
