// The scripts project installs no configs, and valueTypesTableSheet reads them as it loads; each test imports them first too.
import "../dev/installDevConfigs.ts";

import { expect } from "vitest";

import { tableLayout } from "../src/01_SpreadsheetSchema/tableLayout.ts";
import type { FakeSheetsService } from "../src/testSupport/fakeSheetsService.ts";
import {
  type ValueTypesColumnName,
  valueTypesColumnNames,
  valueTypesGid,
} from "../src/testSupport/valueTypesTableSheet.ts";
import type { ConfirmedSend } from "./choreFixture.ts";

export const topDataRowIndex = tableLayout.headerZoneDepth;

// The Value Types Table's columns, with its ID column or without.
export interface TableCase {
  columnNames: ValueTypesColumnName[];
}

export const withRowIds: TableCase = { columnNames: valueTypesColumnNames() };
export const withoutRowIds: TableCase = {
  columnNames: valueTypesColumnNames().filter((name) => name !== "id"),
};

export function colOf(
  { columnNames }: TableCase,
  name: ValueTypesColumnName,
): number {
  return columnNames.indexOf(name);
}

// One column's values on the Table's data rows, as the fake's grid holds them now.
export function columnValues(
  fake: FakeSheetsService,
  tableCase: TableCase,
  name: ValueTypesColumnName,
): unknown[] {
  return fake.grid
    .sheet(valueTypesGid)
    .values()
    .slice(topDataRowIndex)
    .map((row) => row[colOf(tableCase, name)]);
}

// A confirmed send over the fake, its run, and the restore its undo line names.
export interface SentCase {
  fake: FakeSheetsService;
  sent: ConfirmedSend["sent"];
  restore: ConfirmedSend["restore"];
}

// The send's undo lines name the cell as one only version history undoes.
export function expectLeftToVersionHistory(
  { output }: SentCase["sent"],
  cell: string,
): void {
  const undoLines = output.slice(output.indexOf("undo: "));
  expect(undoLines).toContain(
    "undone only by the spreadsheet's version history:",
  );
  expect(undoLines).toContain(cell);
}
