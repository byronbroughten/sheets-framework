import type { SheetValue } from "../../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type { CellWrite } from "../flushClassifierTypes.ts";

// The written value as a FORMULA read gives it. Assumes a write the plan can't tell records none, leaving the cell to its before value.
export function writtenValueOf({
  after,
  isValueUntold,
}: CellWrite): SheetValue | undefined {
  if (isValueUntold) return undefined;
  if (after.kind === "cleared") return "";
  if (after.kind !== "value") return undefined;
  const { stringValue, numberValue, formulaValue } = after.value;
  return formulaValue ?? stringValue ?? numberValue ?? after.value.boolValue;
}
