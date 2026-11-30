import type { SheetValue } from "../../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type { CellWrite } from "../flushClassifierTypes.ts";

// The written value as a FORMULA read gives it. Assumes a write the plan can't tell records none, leaving the cell to its before value.
export function writtenValueOf({
  after,
  isCopied,
}: CellWrite): SheetValue | undefined {
  if (after.kind === "cleared") return "";
  if (after.kind !== "value") return undefined;
  const { stringValue, numberValue, boolValue, formulaValue } = after.value;
  // A copy shifts a formula's relative references, or pastes its result.
  if (isCopied && formulaValue !== undefined) return undefined;
  return formulaValue ?? stringValue ?? numberValue ?? boolValue;
}
