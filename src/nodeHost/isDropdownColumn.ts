// A column's properties as the gate and restore judge them, read off the wire or about to be written.
export interface DropdownJudgedColumn {
  columnType?: string | undefined;
  dataValidationRule?: object | undefined;
}

// A columnProperties write resets the style of each column this holds for, so the gate holds it and restore refuses it under "ask".
export function isDropdownColumn(column: DropdownJudgedColumn): boolean {
  return (
    column.columnType === "DROPDOWN" || column.dataValidationRule !== undefined
  );
}
