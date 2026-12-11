import { Arr } from "@byronbroughten/utils/arr";

import type { CellValue } from "../../00_Source/CellValues/cellValues.ts";
import {
  SheetIndex,
  type SheetRowIndex,
} from "../../00_Source/RawSource/SheetIndex.ts";
import { dimensionIds } from "../../01_SpreadsheetSchema/dimensionIds.ts";
import { idPrefixes } from "../../01_SpreadsheetSchema/idPrefixes.ts";
import { TableOrigin } from "../../01_SpreadsheetSchema/TableOrigin.ts";
import { SpreadsheetBaseRaw } from "../ClassBases/SpreadsheetBaseRaw.ts";
import { queuedColumnType } from "../ClassTypes/queuedColumnType.ts";
import type {
  CreatedTable,
  CreatedTableColumn,
  CreatedTablePlacement,
  CreateTableProps,
  GridEnd,
} from "../ClassTypes/StateRaw.ts";
import { SpreadsheetRaw } from "../SpreadsheetRaw.ts";

// A created Table holds one empty body row unless it is seeded.
const minBodyRowCount = 1;

interface TableSize {
  bodyRowCount: number;
  columnCount: number;
}

type BesideTablesPlacement = Extract<
  CreatedTablePlacement,
  { kind: "besideTables" }
>;

export class SpreadsheetTableCreatorRaw extends SpreadsheetBaseRaw {
  get ss(): SpreadsheetRaw {
    return new SpreadsheetRaw(this.spreadsheetRawProps);
  }

  // IDs are settled before any queue, so a dry run's withheld flush and the caller's record carry the same ones.
  createTable(props: CreateTableProps): CreatedTable {
    const { name, placement, columns, seedRows = [] } = props;
    validateSeedRows({ name, columns, seedRows });
    const ids = createdIds(props);
    const size = {
      bodyRowCount: Math.max(minBodyRowCount, seedRows.length),
      columnCount: columns.length,
    };
    const origin = this._queueGridFor({ name, placement, size });
    const { endRowIndex, endColumnIndex } = tableEnd(origin, size);
    const created = {
      ...ids,
      origin,
      range: {
        sheetId: placement.sheetGid,
        startRowIndex: origin.headerRowIndex,
        endRowIndex,
        startColumnIndex: origin.startColIndex,
        endColumnIndex,
      },
    };
    this.ss.gatherAddTableOperation({
      tableId: created.tableId,
      name,
      range: created.range,
      columnProperties: columns.map(({ header, columnType }, columnIndex) => ({
        columnIndex,
        columnName: header,
        ...(columnType === undefined
          ? {}
          : queuedColumnType.properties(columnType)),
      })),
    });
    this._fillCells({
      sheetId: placement.sheetGid,
      origin,
      rows: [
        {
          rowIndex: origin.headSheetRowIndex("columnId"),
          values: ids.columnIds,
        },
        ...seedRows.map((values, rowIndex) => ({
          rowIndex: origin.sheetRowIndex(rowIndex),
          values,
        })),
      ],
    });
    this._fillFormulas({
      sheetId: placement.sheetGid,
      origin,
      columns,
      bodyRowCount: size.bodyRowCount,
    });
    return created;
  }

  // Returns where the Table starts, having queued a tab or grid that holds it.
  private _queueGridFor({
    name,
    placement,
    size,
  }: {
    name: string;
    placement: CreatedTablePlacement;
    size: TableSize;
  }): TableOrigin {
    if (placement.kind === "newTab") {
      const origin = TableOrigin.expected();
      const end = tableEnd(origin, size);
      this.ss.gatherAddSheetOperation({
        sheetId: placement.sheetGid,
        title: placement.title,
        rowCount: end.endRowIndex,
        columnCount: end.endColumnIndex,
      });
      return origin;
    }
    const origin = this._originBeside(name, placement);
    const end = tableEnd(origin, size);
    const { sheetGid } = placement;
    if (this.ss.sheetIsAdded(sheetGid)) {
      this.ss.updateAddedSheetGridThrough(sheetGid, end);
      return origin;
    }
    const sheet = this.ss.sheet(sheetGid);
    sheet.queueGridRowsThrough(end.endRowIndex);
    sheet.queueGridColumnsThrough(end.endColumnIndex);
    return origin;
  }
  private _originBeside(
    name: string,
    { sheetGid, gap = 0 }: BesideTablesPlacement,
  ): TableOrigin {
    const expected = TableOrigin.expected();
    const rightmostEnd = this._rightmostEndBeside(name, sheetGid);
    if (rightmostEnd === undefined) return expected;
    return new TableOrigin({
      headerRowIndex: expected.headerRowIndex,
      startColIndex: SheetIndex.col(rightmostEnd + gap),
    });
  }
  private _rightmostEndBeside(
    name: string,
    sheetGid: number,
  ): number | undefined {
    const addedEnd = this.ss.addedTablesEndColIndex(sheetGid);
    if (this.ss.sheetIsAdded(sheetGid)) return addedEnd;
    const fetchedEnd = this._fetchedTablesEndBeside(name, sheetGid);
    return Arr.max([fetchedEnd, addedEnd].filter((end) => end !== undefined));
  }
  // Only a full properties fetch lists every Table on the tab; a grid fetch lists only those its ranges overlap.
  private _fetchedTablesEndBeside(
    name: string,
    sheetGid: number,
  ): number | undefined {
    this.ss.ensureAllSheetPropertiesAreFetched();
    if (!this.ss.gidIsActive(sheetGid)) {
      throw new Error(
        `Table "${name}" can't be placed beside the Tables on GID ${sheetGid}: no fetched tab or queued addSheet has it.`,
      );
    }
    const sheet = this.ss.sheet(sheetGid);
    sheet.assertRowIndexesNotStale();
    if (sheet.hasQueuedTableColumnWrites) {
      throw new Error(
        `Table "${name}" can't be placed on ${sheet.label} while a Table there has column changes queued: flush them first.`,
      );
    }
    return sheet.rightmostTableEndColIndex;
  }
  private _fillCells({
    sheetId,
    origin,
    rows,
  }: {
    sheetId: number;
    origin: TableOrigin;
    rows: { rowIndex: SheetRowIndex; values: CellValue[] }[];
  }): void {
    for (const { rowIndex, values } of rows) {
      for (const [colIndex, value] of values.entries()) {
        if (value === "") continue;
        this.ss.gatherAddedTableFillCellOperation({
          sheetId,
          rowIndex,
          colIndex: origin.sheetColIndex(colIndex),
          value,
        });
      }
    }
  }
  // Every body row, as a Table copies a uniform column formula into the rows it grows by.
  private _fillFormulas({
    sheetId,
    origin,
    columns,
    bodyRowCount,
  }: {
    sheetId: number;
    origin: TableOrigin;
    columns: CreatedTableColumn[];
    bodyRowCount: number;
  }): void {
    for (const [colIndex, { formula }] of columns.entries()) {
      if (formula === undefined) continue;
      for (let bodyRow = 0; bodyRow < bodyRowCount; bodyRow++) {
        this.ss.gatherAddedTableFillCellOperation({
          sheetId,
          rowIndex: origin.sheetRowIndex(bodyRow),
          colIndex: origin.sheetColIndex(colIndex),
          formula,
        });
      }
    }
  }
}

export function randomTableId(): string {
  const hexDigitCount = 10;
  let hexDigits = "";
  for (let i = 0; i < hexDigitCount; i++) {
    hexDigits += Math.floor(Math.random() * 16).toString(16);
  }
  return `tbl-${hexDigits}`;
}

// Sheets takes any positive 32-bit GID a tab doesn't already have.
export function randomSheetGid(sheetGidsInUse: ReadonlySet<number>): number {
  const maxGid = 2 ** 31 - 1;
  let sheetGid: number;
  do {
    sheetGid = 1 + Math.floor(Math.random() * maxGid);
  } while (sheetGidsInUse.has(sheetGid));
  return sheetGid;
}

// A formula column fills every body row, so a seed value there would be overwritten.
function validateSeedRows({
  name,
  columns,
  seedRows,
}: {
  name: string;
  columns: CreatedTableColumn[];
  seedRows: CellValue[][];
}): void {
  for (const [rowIndex, values] of seedRows.entries()) {
    if (values.length > columns.length) {
      throw new Error(
        `${seedRowLabel(name, rowIndex)}: it holds ${values.length} values for ${columns.length} columns.`,
      );
    }
    const formulaColumn = columns.find(
      ({ formula }, colIndex) =>
        formula !== undefined && (values[colIndex] ?? "") !== "",
    );
    if (formulaColumn === undefined) continue;
    throw new Error(
      `${seedRowLabel(name, rowIndex)}: it holds a value in formula column "${formulaColumn.header}".`,
    );
  }
}

function seedRowLabel(name: string, rowIndex: number): string {
  return `Table "${name}" can't take seed row ${rowIndex + 1}`;
}

function createdIds({
  name,
  idPrefix: idPrefixChoice,
  columns,
  tableId = randomTableId(),
}: CreateTableProps): Omit<CreatedTable, "origin" | "range"> {
  const idPrefix =
    typeof idPrefixChoice === "string"
      ? idPrefixChoice
      : idPrefixes.fromTitle({ title: name, ...idPrefixChoice });
  return {
    tableId,
    idPrefix,
    columnIds: columns.map(
      ({ columnId }) => columnId ?? dimensionIds.col({ idPrefix }),
    ),
  };
}

function tableEnd(
  origin: TableOrigin,
  { bodyRowCount, columnCount }: TableSize,
): GridEnd {
  return {
    endRowIndex: origin.sheetRowIndex(bodyRowCount),
    endColumnIndex: origin.sheetColIndex(columnCount),
  };
}
