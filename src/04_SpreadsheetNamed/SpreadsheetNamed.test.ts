import { SerialDate } from "@byronbroughten/utils/serial-date";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import {
  type ColumnIsFormula,
  getColumnTraitByName,
} from "../01_SpreadsheetSchema/configReaders/columnConfigsTypes.ts";
import {
  getTableTraitByName,
  type TableName,
} from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import { SheetRaw } from "../02_SpreadsheetRaw/SheetRaw.ts";
import { placedTableSheet } from "../02_SpreadsheetRaw/spreadsheetRawTestSupport.ts";
import { CellIdentified } from "../03_SpreadsheetIdentified/CellIdentified.ts";
import { HeadRowIdentified } from "../03_SpreadsheetIdentified/HeadRowIdentified.ts";
import { expectedSheetLayout } from "../testSupport/expectedSheetLayout.ts";
import { stubLogger } from "../testSupport/fakeAppsScriptGlobals.ts";
import {
  buildGridRows,
  type FakeCellValue,
  type FakeSheetProperties,
  type FakeSheetsService,
  stubSheetsService,
} from "../testSupport/fakeSheetsService.ts";
import {
  assertNotType,
  assertType,
  type IsExactly,
} from "../testSupport/typeAssertions.ts";
import {
  blankValueTypesRow,
  filledValueTypesRow,
  stubValueTypesTable,
  valueTypesColumnNames,
  valueTypesGid,
  valueTypesTableSheet,
} from "../testSupport/valueTypesTableSheet.ts";
import type { SpreadsheetNamedProps } from "./ClassBases/SpreadsheetBaseNamed.ts";
import { ColumnNamed } from "./ColumnNamed.ts";
import { RowNamed } from "./RowNamed.ts";
import { SheetNamed } from "./SheetNamed.ts";
import { SpreadsheetNamed } from "./SpreadsheetNamed.ts";
import { TableNamed } from "./TableNamed.ts";

describe("SpreadsheetNamed props", () => {
  it("have no Named-state member", () => {
    type HasNamedState = "namedState" extends keyof SpreadsheetNamedProps
      ? true
      : false;
    assertType<IsExactly<HasNamedState, false>>(true);
  });
});

// A mis-wired accessor still type-checks; the instance checks catch it.
describe("SpreadsheetNamed dates", () => {
  const march14 = SerialDate.fromYmd({ year: 2024, month: 3, day: 14 });
  const march15 = SerialDate.fromYmd({ year: 2024, month: 3, day: 15 });

  beforeEach(() => {
    stubLogger();
    vi.useFakeTimers();
    vi.setSystemTime(new Date("2024-03-15T02:30:00Z"));
  });
  afterEach(() => {
    vi.useRealTimers();
  });

  it("dates today in the fixture's default zone", () => {
    stubSheetsService();

    expect(SpreadsheetNamed.init().today()).toBe(march14);
  });

  it("dates today, now and serialDate.today in the spreadsheet's own zone", () => {
    stubSheetsService({ timeZone: "Asia/Tokyo" });
    const ss = SpreadsheetNamed.init();

    expect(ss.today()).toBe(march15);
    expect(ss.now()).toBe("2024-03-15 11:30:00");
    expect(ss.serialDate.today()).toBe(march15);
  });

  it("keeps the static date operations on serialDate", () => {
    stubSheetsService({ timeZone: "Asia/Tokyo" });

    expect(SpreadsheetNamed.init().serialDate.addDays(march14, 1)).toBe(
      march15,
    );
  });
});

describe("SpreadsheetNamed navigation", () => {
  it("gives each accessor the class its return type names", () => {
    stubSheetsService({ sheets: [itemSheet()] });
    const ss = SpreadsheetNamed.init();
    const table = ss.table("item");
    const sheet = ss.sheet(itemSheetTitle);
    const column = table.column("id");
    const headRow = table.headRow("action");
    const headCell = column.headCell("groupHeading2");

    assertType<IsExactly<typeof table, TableNamed<"item">>>(true);
    assertType<IsExactly<typeof sheet, SheetNamed>>(true);
    assertType<IsExactly<typeof table.sheet, SheetNamed>>(true);
    assertType<IsExactly<typeof sheet.raw, SheetRaw>>(true);
    assertType<IsExactly<typeof column, ColumnNamed<"item", "id">>>(true);
    assertType<IsExactly<typeof column.table, TableNamed<"item">>>(true);
    assertType<IsExactly<ReturnType<typeof table.row>, RowNamed<"item">>>(true);
    assertType<IsExactly<typeof headRow, HeadRowIdentified<"action">>>(true);
    assertType<
      IsExactly<typeof headCell, CellIdentified<"boolean" | "string">>
    >(true);

    expect(table).toBeInstanceOf(TableNamed);
    expect(sheet).toBeInstanceOf(SheetNamed);
    expect(table.sheet).toBeInstanceOf(SheetNamed);
    expect(sheet.raw).toBeInstanceOf(SheetRaw);
    expect(column).toBeInstanceOf(ColumnNamed);
    expect(column.table).toBeInstanceOf(TableNamed);
    expect(table.row(0)).toBeInstanceOf(RowNamed);
    expect(headRow).toBeInstanceOf(HeadRowIdentified);
    expect(headCell).toBeInstanceOf(CellIdentified);
  });

  it("offers no profile: descriptive facts stay at Raw", () => {
    assertType<
      IsExactly<
        Extract<
          "profile",
          keyof TableNamed<"item"> | keyof ColumnNamed<"item", "id">
        >,
        never
      >
    >(true);
  });

  it("offers no Meta view", () => {
    assertType<
      IsExactly<
        Extract<
          "meta" | "sheetMeta",
          | keyof SpreadsheetNamed
          | keyof TableNamed<"item">
          | keyof ColumnNamed<"item", "id">
        >,
        never
      >
    >(true);
  });

  it("reaches the Table through ss.tables and back through each row's and column's table getter", () => {
    stubSheetsService();
    const ss = SpreadsheetNamed.init();
    const table = ss.table("item");
    const tables = ss.tables("item", "valueTypes");
    const row = table.row(0);
    const column = table.column("id");

    assertType<IsExactly<typeof table, TableNamed<"item">>>(true);
    assertType<
      IsExactly<
        typeof tables,
        { item: TableNamed<"item">; valueTypes: TableNamed<"valueTypes"> }
      >
    >(true);
    assertType<IsExactly<typeof row.table, TableNamed<"item">>>(true);
    assertType<IsExactly<typeof column.table, TableNamed<"item">>>(true);

    expect(table).toBeInstanceOf(TableNamed);
    expect(tables.valueTypes).toBeInstanceOf(TableNamed);
    expect(row.table).toBeInstanceOf(TableNamed);
    expect(column.table).toBeInstanceOf(TableNamed);
    expect(tables.item).toEqual(table);
    expect(row.table).toEqual(table);
    expect(column.table).toEqual(table);
  });
});

describe("SheetNamed", () => {
  it("reaches a tab by its title, the same container its Table reaches", () => {
    stubSheetsService({ sheets: [itemSheet()] });
    const ss = SpreadsheetNamed.init();
    const sheet = ss.sheet(itemSheetTitle);

    expect(sheet.title).toBe(itemSheetTitle);
    expect(sheet.sheetGid).toBe(getTableTraitByName("item", "sheetGid"));
    expect(ss.table("item").sheet.title).toBe(itemSheetTitle);
  });

  it("lists the managed Tables the configs place on it", () => {
    stubSheetsService({ sheets: [itemSheet()] });
    const ss = SpreadsheetNamed.init();

    expect(ss.sheet(itemSheetTitle).tableNames).toEqual(["item"]);
    expect(ss.table("item").sheet.tableNames).toEqual(["item"]);
  });

  it("refuses a title no tab carries", () => {
    stubSheetsService({ sheets: [itemSheet()] });
    const ss = SpreadsheetNamed.init();

    expect(() => ss.sheet("No Such Tab")).toThrow(/No Such Tab/);
  });
});

describe("Named head rows", () => {
  const actionSheetRow = 2;
  const checkboxColumnId = getColumnTraitByName({
    tableName: "valueTypes",
    columnName: "checkbox",
    key: "columnId",
  });

  function fetchedHeadRows() {
    const { grid } = stubSheetsService({
      sheets: [
        {
          sheetId: valueTypesGid,
          title: "Value Types",
          rows: buildGridRows({
            0: [checkboxColumnId],
            [actionSheetRow]: [true],
            3: ["Checkbox"],
            4: [true],
          }),
          table: { endRowIndex: 5 },
        },
      ],
    });
    const ss = SpreadsheetNamed.init();
    ss.table("valueTypes").headRow("action").prepFetchFull();
    ss.table("valueTypes").headRow("groupHeading1").prepFetchFull();
    ss.fetchAllPrepped();
    return { grid, ss, table: ss.table("valueTypes") };
  }

  it("reads and writes a head cell by column name and a head row by column ID", () => {
    const { grid, ss, table } = fetchedHeadRows();

    expect(table.column("checkbox").headCell("action").valueOrEmpty()).toBe(
      true,
    );
    expect(table.headRow("action").valueOrEmpty(checkboxColumnId)).toBe(true);

    table.column("checkbox").headCell("groupHeading2").updateValue("Due");
    ss.batchUpdateGSheets();

    expect(
      grid.sheet(valueTypesGid).cell({ rowIndex: actionSheetRow, colIndex: 0 }),
    ).toBe("Due");
  });

  it("reads a checkbox column's blank head cell as blank text", () => {
    const { table } = fetchedHeadRows();

    expect(
      table.column("checkbox").headCell("groupHeading1").valueOrEmpty(),
    ).toBe("");
  });

  it("writes a formula column's head cell as plain text", () => {
    stubSheetsService({
      sheets: [
        {
          sheetId: getTableTraitByName("computed", "sheetGid"),
          title: "Computed",
          rows: buildGridRows({
            0: [
              getColumnTraitByName({
                tableName: "computed",
                columnName: "rowNumber",
                key: "columnId",
              }),
            ],
          }),
          table: { endRowIndex: 6 },
        },
      ],
    });
    const ss = SpreadsheetNamed.init();
    ss.raw.fetchAllSheetProperties();

    expect(() =>
      ss
        .table("computed")
        .column("rowNumber")
        .headCell("header")
        .updateValue("Row number"),
    ).not.toThrow();
  });
});

describe("SpreadsheetNamed.fetch", () => {
  it("hands back every sheet one props bag names", () => {
    stubDatesAndValueTypesWithBlankRow();
    const sheets = SpreadsheetNamed.init().fetch({
      rowSpecifier: "data",
      sheetColumnMode: "specific",
      sheetColumnNames: { dates: ["id"], valueTypes: ["checkbox"] },
    });

    expect(Object.keys(sheets)).toEqual(["dates", "valueTypes"]);
  });
});

const topDataRowIndex = expectedSheetLayout.tableHeaderRowIndex + 1;
const datesGid = getTableTraitByName("dates", "sheetGid");
const idColumnId = getColumnTraitByName({
  tableName: "dates",
  columnName: "id",
  key: "columnId",
});
const requiredDateColumnId = getColumnTraitByName({
  tableName: "dates",
  columnName: "requiredDate",
  key: "columnId",
});
const optionalDateColumnId = getColumnTraitByName({
  tableName: "dates",
  columnName: "optionalDate",
  key: "columnId",
});
const requiredDateSerial = 45000;
const optionalDateSerial = 45365;
const filledRowIndex = 0;
const blankRowIndex = 1;

// Body row 1 (sheet row 5) is the blank row; the checkbox is untouched, so it reads blank not false.
function stubDatesAndValueTypesWithBlankRow() {
  return stubSheetsService({
    sheets: [
      {
        sheetId: datesGid,
        title: "Dates",
        rows: buildGridRows({
          0: [idColumnId, requiredDateColumnId, optionalDateColumnId],
          3: ["ID", "Required date", "Optional date"],
          4: ["r:dat:row4", requiredDateSerial, optionalDateSerial],
          5: [null, null, null],
        }),
        table: { endRowIndex: 6 },
      },
      {
        sheetId: valueTypesGid,
        title: "Value Types",
        rows: buildGridRows({
          0: [
            getColumnTraitByName({
              tableName: "valueTypes",
              columnName: "checkbox",
              key: "columnId",
            }),
            getColumnTraitByName({
              tableName: "valueTypes",
              columnName: "numberValue",
              key: "columnId",
            }),
          ],
          3: ["Checkbox", "Number value"],
          4: [true, 7],
          5: [null, null],
        }),
        table: { endRowIndex: 6 },
      },
    ],
  });
}

function fetchedDatesSheet(): TableNamed<"dates"> {
  const ss = SpreadsheetNamed.init();
  ss.table("dates").prepFetchColumnsFull("id", "requiredDate", "optionalDate");
  ss.fetchAllPrepped();
  return ss.table("dates");
}

function fetchedValueTypesSheet(): TableNamed<"valueTypes"> {
  const ss = SpreadsheetNamed.init();
  ss.table("valueTypes").prepFetchColumnsFull("checkbox", "numberValue");
  ss.fetchAllPrepped();
  return ss.table("valueTypes");
}

describe("Named value accessors", () => {
  beforeEach(() => {
    stubDatesAndValueTypesWithBlankRow();
  });

  it("names the sheet, the column and the row when CellNamed.value hits a blank cell", () => {
    const cell = fetchedDatesSheet().column("id").cell(blankRowIndex);

    expect(() => cell.value()).toThrowError(new RegExp(`"id".*"dates".*row 6`));
  });

  it("keeps the generated column id out of the Named message", () => {
    const cell = fetchedDatesSheet().column("id").cell(blankRowIndex);

    expect(() => cell.value()).not.toThrowError(new RegExp(idColumnId));
  });

  it("returns the empty string from CellNamed.valueOrEmpty on that same cell", () => {
    const cell = fetchedDatesSheet().column("id").cell(blankRowIndex);

    expect(cell.valueOrEmpty()).toBe("");
  });

  it("reads a filled cell identically through both forms", () => {
    const cell = fetchedDatesSheet().column("id").cell(filledRowIndex);

    expect(cell.value()).toBe("r:dat:row4");
    expect(cell.valueOrEmpty()).toBe("r:dat:row4");
  });

  // The same read one tier up, which is what proves Identified and Named agree.
  it("reads an untouched checkbox as unchecked, with no blank in the type", () => {
    const sheet = fetchedValueTypesSheet();
    const column = sheet.column("checkbox");

    expect(column.valueOrEmpty(blankRowIndex)).toBe(false);
    expect(column.value(blankRowIndex)).toBe(false);
    expect(column.value(filledRowIndex)).toBe(true);
    expect(sheet.row(blankRowIndex).value("checkbox")).toBe(false);
    assertType<IsExactly<ReturnType<typeof column.value>, boolean>>(true);
    assertType<IsExactly<ReturnType<typeof column.valueOrEmpty>, boolean>>(
      true,
    );
  });

  it("throws from ColumnNamed.value and returns empty from valueOrEmpty", () => {
    const column = fetchedDatesSheet().column("id");

    expect(() => column.value(blankRowIndex)).toThrowError(/is empty/);
    expect(column.valueOrEmpty(blankRowIndex)).toBe("");
  });

  it("throws from RowNamed.value and returns empty from RowNamed.valueOrEmpty", () => {
    const row = fetchedDatesSheet().row(blankRowIndex);

    expect(() => row.value("id")).toThrowError(/is empty/);
    expect(row.valueOrEmpty("id")).toBe("");
  });

  it("keeps blanks in the bag returned by RowNamed.valuesOrEmpty", () => {
    const row = fetchedDatesSheet().row(blankRowIndex);

    expect(row.valuesOrEmpty("id", "requiredDate")).toEqual({
      id: "",
      requiredDate: "",
    });
  });

  it("throws once from RowNamed.valuesNotEmpty, naming every blank column", () => {
    const row = fetchedDatesSheet().row(blankRowIndex);

    expect(() =>
      row.valuesNotEmpty("id", "requiredDate", "optionalDate"),
    ).toThrowError(
      'Columns "id", "requiredDate", "optionalDate" of sheet "dates" are empty in row 6.',
    );
  });

  it("hands back the blank from RowNamed.values on a column whose box is ticked", () => {
    const row = fetchedDatesSheet().row(blankRowIndex);

    expect(row.values("optionalDate")).toEqual({ optionalDate: "" });
  });

  it("throws once from RowNamed.values, naming only the blank columns whose box is unticked", () => {
    const row = fetchedDatesSheet().row(blankRowIndex);

    expect(() => row.values("id", "requiredDate", "optionalDate")).toThrowError(
      'Columns "id", "requiredDate" of sheet "dates" are empty in row 6.',
    );
  });

  it("counts an unticked checkbox as an answer, not a blank, in RowNamed.values", () => {
    const row = fetchedValueTypesSheet().row(blankRowIndex);

    expect(() => row.values("checkbox", "numberValue")).toThrowError(
      'Column "numberValue" of sheet "valueTypes" is empty in row 6.',
    );
  });

  it("reads a filled row identically through all three multi-column reads", () => {
    const row = fetchedDatesSheet().row(filledRowIndex);
    const expected = {
      requiredDate: requiredDateSerial,
      optionalDate: optionalDateSerial,
    };

    expect(row.values("requiredDate", "optionalDate")).toEqual(expected);
    expect(row.valuesNotEmpty("requiredDate", "optionalDate")).toEqual(
      expected,
    );
    expect(row.valuesOrEmpty("requiredDate", "optionalDate")).toEqual(expected);
  });

  it("types each multi-column read's result by column, keeping only the named columns", () => {
    const row = fetchedDatesSheet().row(filledRowIndex);
    type Named = "requiredDate" | "optionalDate";
    // eslint-disable-next-line @typescript-eslint/no-unused-vars -- compiled for its inferred type, never called
    const readOne = () => row.values("requiredDate");

    assertType<
      IsExactly<ReturnType<typeof readOne>, { requiredDate: SerialDate }>
    >(true);

    assertType<
      IsExactly<
        ReturnType<typeof row.values<Named>>,
        { requiredDate: SerialDate; optionalDate: SerialDate | "" }
      >
    >(true);
    assertType<
      IsExactly<
        ReturnType<typeof row.valuesNotEmpty<Named>>,
        { requiredDate: SerialDate; optionalDate: SerialDate }
      >
    >(true);
    assertType<
      IsExactly<
        ReturnType<typeof row.valuesOrEmpty<Named>>,
        { requiredDate: SerialDate | ""; optionalDate: SerialDate | "" }
      >
    >(true);
  });

  it("refuses a multi-column read with no column names", () => {
    const row = fetchedDatesSheet().row(filledRowIndex);
    // eslint-disable-next-line @typescript-eslint/no-unused-vars -- compiled for its type errors, never called
    const readsWithNoNames = [
      // @ts-expect-error -- a read never widens to every column
      () => row.values(),
      // @ts-expect-error -- a read never widens to every column
      () => row.valuesNotEmpty(),
      // @ts-expect-error -- a read never widens to every column
      () => row.valuesOrEmpty(),
    ];
  });

  it("throws from valueArr when a fetched cell is blank, but not from the marked forms", () => {
    const column = fetchedDatesSheet().column("id");

    expect(() => column.valueArr).toThrowError(/is empty/);
    expect(column.valueArrOrEmpty).toEqual(["r:dat:row4", ""]);
    expect(column.valueArrFilterEmpty).toEqual(["r:dat:row4"]);
  });

  it("throws from CellNamed.valueNotEmpty on a blank cell, naming it the same way", () => {
    const cell = fetchedDatesSheet().column("id").cell(blankRowIndex);

    expect(() => cell.valueNotEmpty()).toThrowError(
      new RegExp(`"id".*"dates".*row 6`),
    );
  });

  it("throws from both blank-excluding reads on a column whose box is unticked", () => {
    const sheet = fetchedDatesSheet();
    const column = sheet.column("requiredDate");

    expect(() => column.value(blankRowIndex)).toThrowError(
      new RegExp(`"requiredDate".*"dates".*row 6`),
    );
    expect(() => column.valueNotEmpty(blankRowIndex)).toThrowError(/is empty/);
    expect(() => column.valueArr).toThrowError(/is empty/);
    expect(() => column.valueArrNotEmpty).toThrowError(/is empty/);
    expect(() =>
      sheet.row(blankRowIndex).valueNotEmpty("requiredDate"),
    ).toThrowError(/is empty/);
    expect(column.valueOrEmpty(blankRowIndex)).toBe("");
  });

  it("reads a filled cell identically through all three words", () => {
    const column = fetchedDatesSheet().column("requiredDate");

    expect(column.value(filledRowIndex)).toBe(requiredDateSerial);
    expect(column.valueNotEmpty(filledRowIndex)).toBe(requiredDateSerial);
    expect(column.valueOrEmpty(filledRowIndex)).toBe(requiredDateSerial);
  });

  it("keeps the blank out of the unmarked read's type on a column whose box is unticked", () => {
    const column = fetchedDatesSheet().column("requiredDate");
    // eslint-disable-next-line @typescript-eslint/no-unused-vars -- read for its type
    const cell = column.cell(filledRowIndex);
    // eslint-disable-next-line @typescript-eslint/no-unused-vars -- read for its type
    const row = fetchedDatesSheet().row(filledRowIndex);

    assertType<IsExactly<ReturnType<typeof cell.value>, SerialDate>>(true);
    assertType<IsExactly<ReturnType<typeof cell.valueNotEmpty>, SerialDate>>(
      true,
    );
    assertType<IsExactly<ReturnType<typeof column.value>, SerialDate>>(true);
    assertType<IsExactly<ReturnType<typeof column.valueNotEmpty>, SerialDate>>(
      true,
    );
    assertType<
      IsExactly<ReturnType<typeof column.valueOrEmpty>, SerialDate | "">
    >(true);
    assertType<
      IsExactly<ReturnType<typeof row.value<"requiredDate">>, SerialDate>
    >(true);
  });

  // A plain number would pass an assignment check against SerialDate's supertype.
  it("gives a date column a value type no plain number can be handed to", () => {
    // eslint-disable-next-line @typescript-eslint/no-unused-vars -- read for its type
    const column = fetchedDatesSheet().column("requiredDate");
    // eslint-disable-next-line @typescript-eslint/no-unused-vars -- read for its type
    const numberColumn = fetchedValueTypesSheet().column("numberValue");

    assertNotType<IsExactly<ReturnType<typeof column.value>, number>>(false);
    assertNotType<IsExactly<SerialDate, number>>(false);
    assertType<IsExactly<ReturnType<typeof numberColumn.value>, number>>(true);
  });

  it("hands back the blank rather than throwing on a column whose box is ticked", () => {
    const sheet = fetchedDatesSheet();
    const column = sheet.column("optionalDate");

    expect(column.value(blankRowIndex)).toBe("");
    expect(sheet.row(blankRowIndex).value("optionalDate")).toBe("");
    expect(column.valueArr).toEqual([optionalDateSerial, ""]);
  });

  it("still throws from the blank-excluding reads on a column whose box is ticked", () => {
    const sheet = fetchedDatesSheet();
    const column = sheet.column("optionalDate");

    expect(() => column.valueNotEmpty(blankRowIndex)).toThrowError(/is empty/);
    expect(() => column.valueArrNotEmpty).toThrowError(/is empty/);
    expect(() =>
      sheet.row(blankRowIndex).valueNotEmpty("optionalDate"),
    ).toThrowError(/is empty/);
  });

  it("keeps the blank in the unmarked read's type on a column whose box is ticked", () => {
    const column = fetchedDatesSheet().column("optionalDate");
    // eslint-disable-next-line @typescript-eslint/no-unused-vars -- read for its type
    const cell = column.cell(blankRowIndex);
    // eslint-disable-next-line @typescript-eslint/no-unused-vars -- read for its type
    const row = fetchedDatesSheet().row(blankRowIndex);

    assertType<IsExactly<ReturnType<typeof cell.value>, SerialDate | "">>(true);
    assertType<IsExactly<ReturnType<typeof cell.valueNotEmpty>, SerialDate>>(
      true,
    );
    assertType<IsExactly<ReturnType<typeof column.value>, SerialDate | "">>(
      true,
    );
    assertType<IsExactly<typeof column.valueArr, (SerialDate | "")[]>>(true);
    assertType<IsExactly<ReturnType<typeof column.valueNotEmpty>, SerialDate>>(
      true,
    );
    assertType<
      IsExactly<ReturnType<typeof row.value<"optionalDate">>, SerialDate | "">
    >(true);
  });

  it("lets rowsFiltered select the rows whose column is blank", () => {
    const sheet = fetchedDatesSheet();

    expect(sheet.rowsFiltered({ id: "" }).map((row) => row.rowIndex)).toEqual([
      blankRowIndex,
    ]);
  });

  it("sorts rows by a column that some of them leave blank", () => {
    const sheet = fetchedDatesSheet();

    const sorted = sheet.sortRowsByColumnName(sheet.rows, "id");

    expect(sorted.map((row) => row.rowIndex)).toEqual([
      blankRowIndex,
      filledRowIndex,
    ]);
  });
});

// Each data row's cells, top data row to the Table's end.
function tableDataRows(
  service: FakeSheetsService,
  sheetGid: number,
): FakeCellValue[][] {
  const sheet = service.grid.sheet(sheetGid);
  return sheet.values({
    startRowIndex: topDataRowIndex,
    endRowIndex: sheet.tables[0]?.range?.endRowIndex,
    endColumnIndex: sheet.tables[0]?.range?.endColumnIndex,
  });
}

const stringValueColIndex = valueTypesColumnNames().indexOf("stringValue");

function fetchedValueTypesSpreadsheet(): SpreadsheetNamed {
  const ss = SpreadsheetNamed.init();
  ss.table("valueTypes").prepFetchColumnsFull(
    "id",
    "stringValue",
    "numberValue",
    "dateValue",
    "sampledBoolean",
    "checkbox",
  );
  ss.fetchAllPrepped();
  return ss;
}

function valueTypesStringValues(service: FakeSheetsService): FakeCellValue[] {
  return tableDataRows(service, valueTypesGid).map(
    (row) => row[stringValueColIndex] ?? null,
  );
}

describe("TableNamed.rowByValue", () => {
  it("returns the one row whose column holds the value", () => {
    stubDatesAndValueTypesWithBlankRow();

    const row = fetchedDatesSheet().rowByValue("id", "r:dat:row4");

    expect(row.rowIndex).toBe(filledRowIndex);
  });

  it("throws naming the sheet, the column and the value when nothing matches", () => {
    stubDatesAndValueTypesWithBlankRow();
    const sheet = fetchedDatesSheet();

    expect(() => sheet.rowByValue("id", "r:dat:absent")).toThrowError(
      /dates.*id.*r:dat:absent.*0 did/,
    );
  });

  it("throws rather than picking one when two rows match", () => {
    stubDatesWithDuplicateIds();
    const sheet = fetchedDatesSheet();

    expect(() => sheet.rowByValue("id", "r:dat:dup")).toThrowError(/but 2 did/);
  });

  // The blank row reads "" through valueOrEmpty, so it is a match like any other.
  it("counts the sheet's blank row as a match for an empty value", () => {
    stubDatesAndValueTypesWithBlankRow();

    const row = fetchedDatesSheet().rowByValue("id", "");

    expect(row.rowIndex).toBe(blankRowIndex);
  });
});

function stubDatesWithDuplicateIds() {
  return stubSheetsService({
    sheets: [
      {
        sheetId: datesGid,
        title: "Dates",
        rows: buildGridRows({
          0: [idColumnId, requiredDateColumnId, optionalDateColumnId],
          3: ["ID", "Required date", "Optional date"],
          4: ["r:dat:dup", requiredDateSerial, optionalDateSerial],
          5: ["r:dat:dup", requiredDateSerial, optionalDateSerial],
        }),
        table: { endRowIndex: 6 },
      },
    ],
  });
}

describe("TableNamed.DELETE_ALL_DATA_ROWS", () => {
  it("deletes every data row but the top one, and leaves that one blank", () => {
    const service = stubValueTypesTable([
      filledValueTypesRow,
      filledValueTypesRow,
      filledValueTypesRow,
    ]);

    const ss = fetchedValueTypesSpreadsheet();
    ss.table("valueTypes").DELETE_ALL_DATA_ROWS();
    ss.batchUpdateGSheets();

    expect(tableDataRows(service, valueTypesGid)).toEqual([
      valueTypesColumnNames().map(() => ""),
    ]);
    expect(ss.table("valueTypes").topRow.isBlank).toBe(true);
  });

  it("sends no batch update for a sheet already down to its blank row", () => {
    const service = stubValueTypesTable([blankValueTypesRow]);

    const ss = fetchedValueTypesSpreadsheet();
    ss.table("valueTypes").DELETE_ALL_DATA_ROWS();
    ss.batchUpdateGSheets();

    expect(service.batchUpdateCount()).toBe(0);
  });
});

describe("TableNamed.appendRowWithVals", () => {
  it("reuses the blank row of an emptied sheet rather than appending beneath it", () => {
    const service = stubValueTypesTable([blankValueTypesRow]);

    const ss = fetchedValueTypesSpreadsheet();
    const row = ss.table("valueTypes").appendRowWithVals({
      stringValue: "Item",
    });
    ss.batchUpdateGSheets();

    expect(row.rowIndex).toBe(0);
    expect(valueTypesStringValues(service)).toEqual(["Item"]);
    expect(row.value("stringValue")).toBe("Item");
  });

  it("appends beneath a one-row sheet that still holds data", () => {
    const service = stubValueTypesTable([filledValueTypesRow]);

    const ss = fetchedValueTypesSpreadsheet();
    const row = ss
      .table("valueTypes")
      .appendRowWithVals({ stringValue: "Log" });
    ss.batchUpdateGSheets();

    expect(row.rowIndex).toBe(1);
    expect(valueTypesStringValues(service)).toEqual(["Item", "Log"]);
  });

  it("reuses the blank row once and appends for the second row", () => {
    const service = stubValueTypesTable([blankValueTypesRow]);

    const ss = fetchedValueTypesSpreadsheet();
    const sheet = ss.table("valueTypes");
    const first = sheet.appendRowWithVals({ stringValue: "one" });
    const second = sheet.appendRowWithVals({ stringValue: "two" });
    ss.batchUpdateGSheets();

    expect([first.rowIndex, second.rowIndex]).toEqual([0, 1]);
    expect(valueTypesStringValues(service)).toEqual(["one", "two"]);
  });

  // The wipe has to lift the reservation the first append took, or the second strands a row.
  it("hands the same row to a second append once a wipe has released it", () => {
    const service = stubValueTypesTable([blankValueTypesRow]);

    const ss = fetchedValueTypesSpreadsheet();
    const sheet = ss.table("valueTypes");
    sheet.appendRowWithVals({ stringValue: "one" });
    sheet.DELETE_ALL_DATA_ROWS();
    const rebuilt = sheet.appendRowWithVals({ stringValue: "two" });
    ss.batchUpdateGSheets();

    expect(rebuilt.rowIndex).toBe(0);
    expect(valueTypesStringValues(service)).toEqual(["two"]);
    expect(rebuilt.value("stringValue")).toBe("two");
  });

  it("reuses the row a wipe just cleared, so the wipe and rebuild leave only rebuilt rows", () => {
    const service = stubValueTypesTable([
      filledValueTypesRow,
      filledValueTypesRow,
    ]);

    const ss = fetchedValueTypesSpreadsheet();
    const sheet = ss.table("valueTypes");
    sheet.DELETE_ALL_DATA_ROWS();
    const row = sheet.appendRowWithVals({ stringValue: "new" });
    ss.batchUpdateGSheets();

    expect(row.rowIndex).toBe(0);
    expect(valueTypesStringValues(service)).toEqual(["new"]);
  });
});

describe("TableNamed.appendRowWithVals, growing a lone blank row", () => {
  const blankRowColour = { red: 0.851, green: 0.918, blue: 0.827 };
  const looseRowIndex = topDataRowIndex + 2;
  // The inserted rows should copy the blank row's colour; the loose cell below shows any insert.
  function stubColouredBlankRowAboveLooseCell(): FakeSheetsService {
    const sheet = valueTypesTableSheet([
      { stringValue: { value: null, backgroundColor: blankRowColour } },
    ]);
    return stubSheetsService({
      sheets: [
        {
          ...sheet,
          rows: buildGridRows({ ...sheet.rows, [looseRowIndex]: ["loose"] }),
        },
      ],
    });
  }

  it("writes the blank row in place and inserts the rest beneath it, modelled on it", () => {
    const service = stubColouredBlankRowAboveLooseCell();

    const ss = fetchedValueTypesSpreadsheet();
    const sheet = ss.table("valueTypes");
    const stringValues = ["one", "two", "three"];
    const rows = stringValues.map((stringValue) =>
      sheet.appendRowWithVals({ stringValue }),
    );
    ss.batchUpdateGSheets();

    const grid = service.grid.sheet(valueTypesGid);
    expect(rows.map((row) => row.rowIndex)).toEqual([0, 1, 2]);
    expect(grid.tables[0]?.range?.endRowIndex).toBe(topDataRowIndex + 3);
    expect(
      grid.rows({
        startRowIndex: topDataRowIndex,
        endRowIndex: topDataRowIndex + 3,
        startColumnIndex: stringValueColIndex,
        endColumnIndex: stringValueColIndex + 1,
      }),
    ).toEqual(
      stringValues.map((value) => [{ value, backgroundColor: blankRowColour }]),
    );
    expect(grid.cell({ rowIndex: looseRowIndex + 2, colIndex: 0 })).toBe(
      "loose",
    );
  });

  it("only fills the blank row when growing by one, inserting nothing", () => {
    const service = stubColouredBlankRowAboveLooseCell();
    const rowCountBefore = service.grid.sheet(valueTypesGid).rowCount;

    const ss = fetchedValueTypesSpreadsheet();
    ss.table("valueTypes").appendRowWithVals({ stringValue: "one" });
    ss.batchUpdateGSheets();

    const grid = service.grid.sheet(valueTypesGid);
    expect(valueTypesStringValues(service)).toEqual(["one"]);
    expect(grid.tables[0]?.range?.endRowIndex).toBe(topDataRowIndex + 1);
    expect(grid.rowCount).toBe(rowCountBefore);
    expect(grid.cell({ rowIndex: looseRowIndex, colIndex: 0 })).toBe("loose");
  });
});

function stubValueTypesWithBlankRow() {
  return stubValueTypesTable([blankValueTypesRow]);
}

type CompleteAppendBag<TN extends TableName> = Parameters<
  TableNamed<TN>["appendRowWithAllVals"]
>[0];

const completeValueTypesRow: CompleteAppendBag<"valueTypes"> = {
  stringValue: "Yes",
  numberValue: 7,
  dateValue: SerialDate.fromYmd({ year: 2024, month: 3, day: 14 }),
  sampledBoolean: true,
  checkbox: true,
};

describe("TableNamed.appendRowWithAllVals", () => {
  it("mints the row ID itself, from a bag that cannot name one", () => {
    stubValueTypesWithBlankRow();

    const row = fetchedValueTypesSpreadsheet()
      .table("valueTypes")
      .appendRowWithAllVals(completeValueTypesRow);

    expect(row.value("id")).toMatch(/^r:vty:[0-9a-zA-Z_-]{7}$/);
  });

  it("writes every value the bag carries", () => {
    stubValueTypesWithBlankRow();

    const row = fetchedValueTypesSpreadsheet()
      .table("valueTypes")
      .appendRowWithAllVals(completeValueTypesRow);

    expect([
      row.value("stringValue"),
      row.value("numberValue"),
      row.value("dateValue"),
      row.value("sampledBoolean"),
      row.value("checkbox"),
    ]).toEqual([
      "Yes",
      7,
      SerialDate.fromYmd({ year: 2024, month: 3, day: 14 }),
      true,
      true,
    ]);
  });

  it("reuses the blank row the way the partial append does", () => {
    const service = stubValueTypesWithBlankRow();

    const ss = fetchedValueTypesSpreadsheet();
    const row = ss
      .table("valueTypes")
      .appendRowWithAllVals(completeValueTypesRow);
    ss.batchUpdateGSheets();

    expect(row.rowIndex).toBe(0);
    const rows = tableDataRows(service, valueTypesGid);
    expect(rows).toHaveLength(1);
    expect(rows[0]).toEqual(
      expect.arrayContaining([row.value("id"), "Yes", 7, true]),
    );
  });

  it("asks a sheet with an ID column for every writable column but the ID", () => {
    assertType<
      IsExactly<
        keyof CompleteAppendBag<"valueTypes">,
        | "stringValue"
        | "numberValue"
        | "dateValue"
        | "sampledBoolean"
        | "checkbox"
      >
    >(true);
    assertType<
      IsExactly<CompleteAppendBag<"valueTypes">["numberValue"], number | "">
    >(true);
  });

  it("asks a sheet with no ID column for every writable column", () => {
    assertType<
      IsExactly<
        CompleteAppendBag<"log">,
        { entry: string; amount: number | "" }
      >
    >(true);
  });

  it("refuses a bag that names the ID", () => {
    const withId: CompleteAppendBag<"valueTypes"> = {
      ...completeValueTypesRow,
      // @ts-expect-error the append mints the ID, so a caller cannot supply one
      id: "r:vty:abcdefg",
    };

    expect(Object.keys(withId)).toEqual([
      "stringValue",
      "numberValue",
      "dateValue",
      "sampledBoolean",
      "checkbox",
      "id",
    ]);
  });
});

// Both dates are blank: the required one is a gap, the optional one is allowed.
function fetchedBlankDatesRow(): RowNamed<"dates"> {
  stubSheetsService({
    sheets: [
      {
        sheetId: datesGid,
        title: "Dates",
        rows: buildGridRows({
          0: [idColumnId, requiredDateColumnId, optionalDateColumnId],
          3: ["ID", "Required date", "Optional date"],
          4: ["r:dat:row4", null, null],
        }),
        table: { endRowIndex: 5 },
      },
    ],
  });
  const ss = SpreadsheetNamed.init();
  ss.table("dates").prepFetchColumnsFull("id", "requiredDate", "optionalDate");
  ss.fetchAllPrepped();
  return ss.table("dates").row(0);
}

describe("RowNamed.blankRequiredColumnNames", () => {
  it("names a blank column whose Empty value allowed box is unticked", () => {
    expect(fetchedBlankDatesRow().blankRequiredColumnNames()).toContain(
      "requiredDate",
    );
  });

  it("leaves out a blank column whose box is ticked", () => {
    expect(fetchedBlankDatesRow().blankRequiredColumnNames()).not.toContain(
      "optionalDate",
    );
  });

  it("leaves out an unticked checkbox, whose blank is an answer", () => {
    stubDatesAndValueTypesWithBlankRow();
    const row = fetchedValueTypesSheet().row(blankRowIndex);

    expect(row.blankRequiredColumnNames()).not.toContain("checkbox");
    expect(row.blankRequiredColumnNames()).toContain("numberValue");
  });

  it("names every blank required column and nothing else", () => {
    expect(fetchedBlankDatesRow().blankRequiredColumnNames()).toEqual([
      "requiredDate",
    ]);
  });
});

const computedGid = getTableTraitByName("computed", "sheetGid");
const computedColumnIdRow = [
  getColumnTraitByName({
    tableName: "computed",
    columnName: "amount",
    key: "columnId",
  }),
  getColumnTraitByName({
    tableName: "computed",
    columnName: "rowNumber",
    key: "columnId",
  }),
];
const testFormula = "=2+SINGLE(computed[Amount])";
const rowNumberColIndex = 1;

function stubComputedForFormulaWrite() {
  return stubSheetsService({
    sheets: [
      {
        sheetId: computedGid,
        title: "Computed",
        rows: buildGridRows({
          0: computedColumnIdRow,
          4: [10, 11],
          5: [20, 21],
        }),
        table: { endRowIndex: 6 },
      },
    ],
  });
}

function rowNumberCells(grid: FakeSheetsService["grid"]): FakeCellValue[] {
  const sheet = grid.sheet(computedGid);
  return sheet
    .values({
      startRowIndex: topDataRowIndex,
      endRowIndex: sheet.tables[0]?.range?.endRowIndex,
      startColumnIndex: rowNumberColIndex,
      endColumnIndex: rowNumberColIndex + 1,
    })
    .flat();
}

const renamedComputed = {
  tableName: "renamedComputed",
  besideTable: "beside the Table",
  belowTable: "below the Table",
} as const;

// The live Table name and headers differ from the generated configs, as after a rename.
function stubRenamedComputed() {
  return stubSheetsService({
    sheets: [
      {
        sheetId: computedGid,
        title: "Computed",
        rows: buildGridRows({
          0: [...computedColumnIdRow, renamedComputed.besideTable],
          [expectedSheetLayout.tableHeaderRowIndex]: [
            "Amount total",
            "Row count",
            renamedComputed.besideTable,
          ],
          4: [10, 11, renamedComputed.besideTable],
          5: [20, 21, renamedComputed.besideTable],
          6: [
            renamedComputed.belowTable,
            renamedComputed.belowTable,
            renamedComputed.belowTable,
          ],
        }),
        table: {
          endRowIndex: 6,
          endColumnIndex: 2,
          name: renamedComputed.tableName,
        },
      },
    ],
  });
}

describe("Named formula references", () => {
  it("builds reference and single from the live Table name and header", () => {
    stubRenamedComputed();

    const ss = SpreadsheetNamed.init();
    ss.fetchAllSheetProperties();
    const amount = ss.table("computed").column("amount");

    expect(amount.reference).toBe("renamedComputed[Amount total]");
    expect(amount.single).toBe("SINGLE(renamedComputed[Amount total])");
  });

  it("refuses a reference for a column whose header is blank", () => {
    stubComputedForFormulaWrite();

    const ss = SpreadsheetNamed.init();
    ss.fetchAllSheetProperties();

    expect(() => ss.table("computed").column("amount").reference).toThrowError(
      /blank header/,
    );
  });

  it("writes a formula over the Table body only, leaving the head rows and a neighbour alone", () => {
    const { grid } = stubRenamedComputed();

    const ss = SpreadsheetNamed.init();
    ss.fetchAllSheetProperties();
    const table = ss.table("computed");
    const formula = `=2+${table.column("amount").single}`;
    table.column("rowNumber").updateAllFormulas(formula);
    ss.batchUpdateGSheets();

    expect(
      grid.sheet(computedGid).values({
        startRowIndex: 0,
        endRowIndex: 7,
        startColumnIndex: rowNumberColIndex,
        endColumnIndex: rowNumberColIndex + 2,
      }),
    ).toEqual([
      [computedColumnIdRow[1], renamedComputed.besideTable],
      [null, null],
      [null, null],
      ["Row count", renamedComputed.besideTable],
      ["=2+SINGLE(renamedComputed[Amount total])", renamedComputed.besideTable],
      ["=2+SINGLE(renamedComputed[Amount total])", renamedComputed.besideTable],
      [renamedComputed.belowTable, renamedComputed.belowTable],
    ]);
  });
});

describe("Appending to a Table with a formula column", () => {
  const rowFormula = { value: "=ROW()", isFormula: true } as const;
  // A grid row below the Table gives it room; without one it ends on the grid's last row.
  function stubComputedWithFormulas({ hasRowBelow }: { hasRowBelow: boolean }) {
    const tableRows = {
      0: computedColumnIdRow,
      4: [10, rowFormula],
      5: [20, rowFormula],
    };
    return stubSheetsService({
      sheets: [
        {
          sheetId: computedGid,
          title: "Computed",
          rows: buildGridRows(
            hasRowBelow ? { ...tableRows, 6: [] } : tableRows,
          ),
          table: { endRowIndex: 6 },
        },
      ],
    });
  }
  function appendTwoRows(): void {
    const ss = SpreadsheetNamed.init();
    ss.fetchAllSheetProperties();
    ss.table("computed").appendRowWithVals({ amount: 30 });
    ss.table("computed").appendRowWithVals({ amount: 40 });
    ss.batchUpdateGSheets();
  }
  function grownLayout(grid: FakeSheetsService["grid"]) {
    const sheet = grid.sheet(computedGid);
    const tableEndRowIndex = sheet.tables[0]?.range?.endRowIndex;
    return {
      rowCount: sheet.rowCount,
      tableEndRowIndex,
      newRows: sheet.values({ startRowIndex: 6, endRowIndex: 8 }),
      rowsBelowTable: sheet
        .values({ startRowIndex: tableEndRowIndex })
        .flat()
        .filter((value) => value !== null),
    };
  }

  // With room below, the blank row is pushed down and the grid grows only past it, so both end at 8 rows.
  it.each([
    ["it has room below", true],
    ["it ends on the grid's last row", false],
  ])(
    "fills each new row's formulas, leaves nothing below the Table and grows the grid by no more than the appended rows when %s",
    (_, hasRowBelow) => {
      const { grid } = stubComputedWithFormulas({ hasRowBelow });
      appendTwoRows();

      expect(grownLayout(grid)).toEqual({
        rowCount: 8,
        tableEndRowIndex: 8,
        newRows: [
          [30, "=ROW()"],
          [40, "=ROW()"],
        ],
        rowsBelowTable: [],
      });
    },
  );
});

describe("Named formula writes", () => {
  it("writes the formula into every Computed data row", () => {
    const { grid } = stubComputedForFormulaWrite();

    const ss = SpreadsheetNamed.init();
    ss.fetchAllSheetProperties();
    ss.table("computed").column("rowNumber").updateAllFormulas(testFormula);
    ss.batchUpdateGSheets();

    expect(rowNumberCells(grid)).toEqual([testFormula, testFormula]);
  });

  it("writes the formula into a single Row number cell", () => {
    const { grid } = stubComputedForFormulaWrite();

    const ss = SpreadsheetNamed.init();
    ss.fetchAllSheetProperties();
    ss.table("computed").column("rowNumber").cell(0).updateFormula(testFormula);
    ss.batchUpdateGSheets();

    expect(rowNumberCells(grid)).toEqual([testFormula, 21]);
  });

  it("writes the formula into only the working rows for updateWorkingFormulas", () => {
    const { grid } = stubComputedForFormulaWrite();

    const ss = SpreadsheetNamed.init();
    ss.table("computed").prepFetchColumnsFull("rowNumber");
    ss.fetchAllPrepped();
    ss.table("computed").raw.removeRowsExcept(0);
    ss.table("computed").column("rowNumber").updateWorkingFormulas(testFormula);
    ss.batchUpdateGSheets();

    expect(rowNumberCells(grid)).toEqual([testFormula, 21]);
  });

  it("throws before queueing when the formula does not start with =", () => {
    stubComputedForFormulaWrite();

    const ss = SpreadsheetNamed.init();
    ss.fetchAllSheetProperties();

    expect(() =>
      ss.table("computed").column("rowNumber").updateAllFormulas("2+1"),
    ).toThrowError('Formula must start with "=". Got "2+1".');
  });

  it("leaves local cell values unchanged after a formula write", () => {
    stubComputedForFormulaWrite();

    const ss = SpreadsheetNamed.init();
    ss.table("computed").prepFetchColumnsFull("rowNumber", "amount");
    ss.fetchAllPrepped();
    ss.table("computed").column("rowNumber").updateAllFormulas(testFormula);

    expect(ss.table("computed").column("rowNumber").valueArrOrEmpty).toEqual([
      11, 21,
    ]);
    expect(ss.table("computed").column("amount").valueArrOrEmpty).toEqual([
      10, 20,
    ]);
  });

  it("still refuses a value write on Row number", () => {
    stubComputedForFormulaWrite();

    const ss = SpreadsheetNamed.init();
    ss.fetchAllSheetProperties();

    expect(() =>
      ss.table("computed").column("rowNumber").cell(0).updateValue(99),
    ).toThrowError(/formula column/);
  });

  it("merges a colour onto the same cell as a formula write", () => {
    const { batchUpdateCount, grid } = stubComputedForFormulaWrite();
    const backgroundColor = { red: 0.851, green: 0.918, blue: 0.827 };

    const ss = SpreadsheetNamed.init();
    ss.fetchAllSheetProperties();
    const cell = ss.table("computed").column("rowNumber").cell(0);
    cell.updateFormula(testFormula);
    cell.updateBackgroundColor(backgroundColor);
    ss.batchUpdateGSheets();

    expect(
      grid
        .sheet(computedGid)
        .cell({ rowIndex: topDataRowIndex, colIndex: rowNumberColIndex }),
    ).toMatchObject({ value: testFormula, backgroundColor });
    expect(batchUpdateCount()).toBe(1);
  });

  it("refuses a whole-column formula fill on a sheet pruned to a selection", () => {
    stubComputedForFormulaWrite();

    const ss = SpreadsheetNamed.init();
    ss.table("computed").prepFetchColumnsFull("rowNumber");
    ss.fetchAllPrepped();
    ss.table("computed").raw.removeRowsExcept(0);

    expect(() =>
      ss.table("computed").column("rowNumber").updateAllFormulas(testFormula),
    ).toThrowError(/pruned to a selection/);
  });

  it("accepts Row number and rejects Amount at the type level", () => {
    assertType<IsExactly<ColumnIsFormula<"computed", "rowNumber">, true>>(true);
    assertType<IsExactly<ColumnIsFormula<"computed", "amount">, false>>(true);

    function formulaWriteTypeGate(
      formulaColumn: ColumnNamed<"computed", "rowNumber">,
      numColumn: ColumnNamed<"computed", "amount">,
    ) {
      formulaColumn.updateAllFormulas(testFormula);
      formulaColumn.updateWorkingFormulas(testFormula);
      formulaColumn.cell(0).updateFormula(testFormula);
      // @ts-expect-error Amount is not a formula column
      numColumn.updateAllFormulas(testFormula);
      // @ts-expect-error Amount is not a formula column
      numColumn.updateWorkingFormulas(testFormula);
      // @ts-expect-error Amount is not a formula column
      numColumn.cell(0).updateFormula(testFormula);
    }

    expect(formulaWriteTypeGate).toEqual(expect.any(Function));
  });

  it("rejects a misspelled column type at the type level", () => {
    function columnTypeGate(column: ColumnNamed<"computed", "amount">) {
      column.updateColumnType("DOUBLE");
      // @ts-expect-error DOUBEL is not a Table column type
      column.updateColumnType("DOUBEL");
    }

    expect(columnTypeGate).toEqual(expect.any(Function));
  });
});

const itemSheetTitle = "Item Tab";
function itemSheet(): FakeSheetProperties {
  return placedTableSheet({
    sheetId: getTableTraitByName("item", "sheetGid"),
    title: itemSheetTitle,
  });
}
