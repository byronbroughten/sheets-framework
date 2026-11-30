import type { CellAfter, GoogleCellData } from "../flushClassifierTypes.ts";

export const cellAfter = {
  written(cell: GoogleCellData | undefined): CellAfter {
    const value = cell?.userEnteredValue;
    if (value === undefined || Object.keys(value).length === 0) {
      return { kind: "cleared" };
    }
    return { kind: "value", value };
  },
  // Google parses pasted text as typed into a cell: a leading "=" is a formula, a numeral a number.
  pasted(field: string): CellAfter {
    if (field === "") return { kind: "cleared" };
    if (field.startsWith("=")) {
      return { kind: "value", value: { formulaValue: field } };
    }
    if (/^-?\d+(\.\d+)?$/.test(field)) {
      return { kind: "value", value: { numberValue: Number(field) } };
    }
    const upper = field.toUpperCase();
    if (upper === "TRUE" || upper === "FALSE") {
      return { kind: "value", value: { boolValue: upper === "TRUE" } };
    }
    return { kind: "value", value: { stringValue: field } };
  },
  // Text pasted() leaves as a string that Google may parse as a date, percent, currency or the like, by the sheet's locale.
  mayParsePasted(field: string): boolean {
    const after = cellAfter.pasted(field);
    return (
      after.kind === "value" &&
      after.value.stringValue !== undefined &&
      (/\d/.test(field) || !/^\p{L}/u.test(field))
    );
  },
  isFormula(after: CellAfter): boolean {
    return after.kind === "value" && after.value.formulaValue !== undefined;
  },
};
