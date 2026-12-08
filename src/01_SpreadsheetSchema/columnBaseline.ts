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

// Blank for an empty cell, and a checkbox named in parentheses, as an absent value is, so a stop line says what the cell holds and a send over one stops.
export function groupHeading2Of(
  actionRowCell: ActionRowCellBaseline | null | undefined,
): string {
  if (actionRowCell === null || actionRowCell === undefined) return "";
  if (actionRowCell.kind === "checkbox") return checkboxText;
  return actionRowCell.text;
}

const checkboxText = "(checkbox)";
