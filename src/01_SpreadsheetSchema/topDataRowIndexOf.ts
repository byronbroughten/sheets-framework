import { tableLayout } from "./tableLayout.ts";

// Save and restore both start a column's body cells here.
export function topDataRowIndexOf(columnIdRowIndex: number): number {
  return columnIdRowIndex + tableLayout.headerZoneDepth;
}
