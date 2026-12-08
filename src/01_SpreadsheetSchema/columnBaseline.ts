import type { TableColumnValidationRule } from "../00_Source/RawSource/RawSource.ts";

export type ColumnValidationRule = TableColumnValidationRule;
export interface ColumnTypeBaseline {
  // null: the column is left on Automatic.
  type: string | null;
  rule: ColumnValidationRule | null;
}
export type ActionRowCellBaseline =
  | { kind: "checkbox" }
  | { kind: "groupHeading2"; text: string };

// Blank for an empty cell, and `true` for a checkbox, so no heading's text can match one and a send over it stops.
export function groupHeading2Of(
  actionRowCell: ActionRowCellBaseline | null | undefined,
): string | true {
  if (actionRowCell === null || actionRowCell === undefined) return "";
  if (actionRowCell.kind === "checkbox") return true;
  return actionRowCell.text;
}
