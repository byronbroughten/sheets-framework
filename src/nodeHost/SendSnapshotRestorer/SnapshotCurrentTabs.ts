import type { GoogleRequest } from "../../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import {
  type HttpSpreadsheet,
  type SheetValue,
  type TabGrid,
  type TabTable,
} from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import { quotedTabTitle } from "../../00_Source/RawSource/quotedTabTitle.ts";
import type {
  SnapshotColumnPlace,
  SnapshotColumnTypeTrait,
  SnapshotFormulaTrait,
  SnapshotHeadCellTrait,
  SnapshotTrait,
} from "../../01_SpreadsheetSchema/snapshotTraits.ts";
import { topDataRowIndexOf } from "../../01_SpreadsheetSchema/topDataRowIndexOf.ts";
import { colLetters } from "../colLetters.ts";
import { ColumnFormatTabs } from "../ColumnFormatTabs.ts";
import { isDropdownColumn } from "../isDropdownColumn.ts";
import type { SendSnapshot, SnapshotColumn } from "../SendSnapshotTaker.ts";
import { columnTypeTraits } from "../snapshotTraitHandlings.ts";
import {
  columnPropertiesUpdates,
  columnPropertiesWrite,
  type ColumnPropertiesWriteProps,
} from "./columnPropertiesWrite.ts";
import { SnapshotColumnRecreator } from "./SnapshotColumnRecreator.ts";
import {
  type CurrentTab,
  SnapshotColumnRestorer,
  tableOf,
} from "./SnapshotColumnRestorer.ts";
import { SnapshotColumnTypeRestorer } from "./SnapshotColumnTypeRestorer.ts";
import { SnapshotFormulaRestorer } from "./SnapshotFormulaRestorer.ts";
import { SnapshotHeadCellRestorer } from "./SnapshotHeadCellRestorer.ts";

export interface SnapshotCurrentTabsProps {
  snapshot: SendSnapshot;
  tabs: Map<number, CurrentTab>;
  // The tabs before any column was recreated; the tabs themselves where none was.
  tabsAsRead?: Map<number, CurrentTab>;
  // Read before any column was recreated, so only their rows still hold.
  formatTabs?: ColumnFormatTabs;
}

// The tabs as the recreated columns leave them, and the requests that recreate them.
interface TabsRecreation {
  tabs: SnapshotCurrentTabs;
  requests: GoogleRequest[];
  columns: SnapshotColumn[];
}

// A snapshot's column found on its tab.
interface StandingColumn {
  tab: CurrentTab;
  table: TabTable;
  colIndex: number;
}

// The snapshot's tabs as they stand now, by sheet ID. Recreating deleted columns returns a new one, so a lookup made on the tabs as read can't see the recreated ones.
export class SnapshotCurrentTabs {
  static init(props: SnapshotCurrentTabsProps): SnapshotCurrentTabs {
    return new SnapshotCurrentTabs(props);
  }

  private snapshot: SendSnapshot;
  private tabs: Map<number, CurrentTab>;
  private tabsAsRead: Map<number, CurrentTab>;
  private formatTabs: ColumnFormatTabs;

  constructor(props: SnapshotCurrentTabsProps) {
    this.snapshot = props.snapshot;
    this.tabs = props.tabs;
    this.tabsAsRead = props.tabsAsRead ?? props.tabs;
    this.formatTabs = props.formatTabs ?? ColumnFormatTabs.init({ tabs: [] });
  }

  // One GET for the tabs' sizes and Tables, then one values:batchGet of each affected tab whole, then, where the snapshot holds number formats, one read of them.
  static read(
    spreadsheet: HttpSpreadsheet,
    snapshot: SendSnapshot,
  ): SnapshotCurrentTabs {
    const sheetGids = new Set(
      [...snapshot.columns, ...snapshot.traits].map(({ sheetGid }) => sheetGid),
    );
    const grids = spreadsheet
      .tabGrids()
      .filter(
        (grid) =>
          sheetGids.has(grid.sheetGid) &&
          grid.rowCount > 0 &&
          grid.columnCount > 0,
      );
    if (grids.length === 0) {
      return SnapshotCurrentTabs.init({ snapshot, tabs: new Map() });
    }
    const values = spreadsheet.rangeColumns(grids.map(tabRange));
    const tabs = new Map(
      grids.map((grid, index): [number, CurrentTab] => [
        grid.sheetGid,
        { grid, columns: values[index] ?? [] },
      ]),
    );
    const formatTabs = ColumnFormatTabs.fetch(
      spreadsheet,
      formatPlaces(snapshot, grids),
    );
    return SnapshotCurrentTabs.init({ snapshot, tabs, formatTabs });
  }
  // A deleted column comes back first, so its values are written as an overwritten column's are.
  recreated(): TabsRecreation {
    const recreated = new Map(this.tabs);
    const requests: GoogleRequest[] = [];
    const columns: SnapshotColumn[] = [];
    for (const [sheetGid, tab] of this.tabs) {
      const deleted = this.snapshot.columns.filter(
        (column) =>
          column.sheetGid === sheetGid &&
          colIndexOf({
            tab,
            columnIdRowIndex: column.columnIdRowIndex,
            columnId: column.columnId,
          }) === undefined,
      );
      if (deleted.length === 0) continue;
      const recreation = SnapshotColumnRecreator.init({
        tab,
        columns: deleted,
      }).recreate();
      recreated.set(sheetGid, recreation.tab);
      requests.push(...recreation.requests);
      columns.push(...recreation.columns);
    }
    return {
      tabs: SnapshotCurrentTabs.init({
        snapshot: this.snapshot,
        tabs: recreated,
        tabsAsRead: this.tabsAsRead,
        formatTabs: this.formatTabs,
      }),
      requests,
      columns,
    };
  }
  // Undefined where the column's tab or Table, found by its recorded ID, is gone, so it couldn't be recreated.
  columnRestorer(column: SnapshotColumn): SnapshotColumnRestorer | undefined {
    const standing = this._standingColumn(column);
    if (standing === undefined) return undefined;
    const { tab, colIndex } = standing;
    return SnapshotColumnRestorer.init({
      column,
      colIndex,
      columnNow: this._columnAsRead(column),
      rowIndexesNow: rowIndexesNow(tab, column),
    });
  }
  // Undefined where the trait's tab, Table or column is gone.
  headCellRestorer(
    trait: SnapshotHeadCellTrait,
  ): SnapshotHeadCellRestorer | undefined {
    const standing = this._standingColumn(trait);
    if (standing === undefined) return undefined;
    const { tab, colIndex } = standing;
    return SnapshotHeadCellRestorer.init({ trait, tab, colIndex });
  }
  // Undefined where the trait's tab, Table or column is gone.
  columnTypeRestorer(
    trait: SnapshotColumnTypeTrait,
  ): SnapshotColumnTypeRestorer | undefined {
    const standing = this._standingColumn(trait);
    if (standing === undefined) return undefined;
    const { table, colIndex } = standing;
    return SnapshotColumnTypeRestorer.init({
      trait,
      table,
      colIndex,
      // None for a recreated column, or where the Table's ID column is gone.
      formatRowsNow: this.formatTabs.rows(trait) ?? [],
    });
  }
  // One column-properties update per Table with a restored column type, naming a header restored beside it.
  columnPropertiesWrites(restored: SnapshotTrait[]): GoogleRequest[] {
    return this._columnPropertiesWriteProps(restored).map(
      columnPropertiesWrite,
    );
  }
  // The IDs of the Tables whose column-properties write would carry a dropdown, which resets its style.
  dropdownTableIds(restored: SnapshotTrait[]): Set<string> {
    return new Set(
      this._columnPropertiesWriteProps(restored).flatMap((props) =>
        columnPropertiesUpdates(props).some(isDropdownColumn)
          ? [props.table.tableId]
          : [],
      ),
    );
  }
  // Undefined where the trait's tab, Table or column is gone.
  formulaRestorer(
    trait: SnapshotFormulaTrait,
  ): SnapshotFormulaRestorer | undefined {
    const standing = this._standingColumn(trait);
    if (standing === undefined) return undefined;
    const { tab, colIndex, table } = standing;
    return SnapshotFormulaRestorer.init({
      trait,
      colIndex,
      columnNow: tab.columns[colIndex] ?? [],
      rowIdsNow: idColumnNow(tab, trait),
      bodyEndRowIndex: table.range.endRowIndex,
      savedRowIds: this._savedRowIds(trait),
    });
  }

  private _columnPropertiesWriteProps(
    restored: SnapshotTrait[],
  ): ColumnPropertiesWriteProps[] {
    const tableIds = new Set(
      columnTypeTraits(restored).map(({ tableId }) => tableId),
    );
    return [...tableIds].flatMap((tableId) => {
      const standing = restored.flatMap((trait) => {
        if (trait.tableId !== tableId) return [];
        const column = this._standingColumn(trait);
        return column === undefined ? [] : [{ trait, ...column }];
      });
      const [first] = standing;
      if (first === undefined) return [];
      const { tab, table } = first;
      return [{ tab, table, restored: standing }];
    });
  }
  // A saved column puts its own rows back, so the formula record leaves them to it.
  private _savedRowIds({
    tableId,
    columnId,
  }: SnapshotColumnPlace): Set<string> {
    return new Set(
      this.snapshot.columns
        .filter(
          (column) =>
            column.tableId === tableId && column.columnId === columnId,
        )
        .flatMap((column) => Object.keys(column.cellsByRowId)),
    );
  }
  // Undefined where the column's tab, its Table or the column itself is gone.
  private _standingColumn(
    place: SnapshotColumnPlace,
  ): StandingColumn | undefined {
    const tab = this.tabs.get(place.sheetGid);
    if (tab === undefined) return undefined;
    const table = tableOf(tab, place);
    const colIndex = colIndexOf({
      tab,
      columnIdRowIndex: place.columnIdRowIndex,
      columnId: place.columnId,
    });
    if (table === undefined || colIndex === undefined) return undefined;
    return { tab, table, colIndex };
  }
  // Undefined for a recreated column, which wasn't in the tabs as read.
  private _columnAsRead(column: SnapshotColumn): SheetValue[] | undefined {
    const tab = this.tabsAsRead.get(column.sheetGid);
    if (tab === undefined) return undefined;
    const colIndex = colIndexOf({
      tab,
      columnIdRowIndex: column.columnIdRowIndex,
      columnId: column.columnId,
    });
    if (colIndex === undefined) return undefined;
    return tab.columns[colIndex] ?? [];
  }
}

// The columns to read formats for, none on a tab now too short to reach its recorded column ID row, since Google refuses a range past its end.
function formatPlaces(
  snapshot: SendSnapshot,
  grids: TabGrid[],
): SnapshotColumnPlace[] {
  const rowCounts = new Map(
    grids.map(({ sheetGid, rowCount }) => [sheetGid, rowCount]),
  );
  return columnTypeTraits(snapshot.traits).filter(
    (trait) =>
      trait.numberFormats !== undefined &&
      trait.columnIdRowIndex < (rowCounts.get(trait.sheetGid) ?? 0),
  );
}

function tabRange({ title, rowCount, columnCount }: TabGrid): string {
  const lastColumn = colLetters(columnCount - 1);
  return `${quotedTabTitle(title)}!A1:${lastColumn}${rowCount}`;
}

function colIndexOf({
  tab,
  columnIdRowIndex,
  columnId,
}: {
  tab: CurrentTab;
  columnIdRowIndex: number;
  columnId: string;
}): number | undefined {
  const colIndex = tab.columns.findIndex(
    (values) => values[columnIdRowIndex] === columnId,
  );
  return colIndex === -1 ? undefined : colIndex;
}

// Each body row by the ID it holds now, every row of an ID rows share; none where the ID column, found by its column ID, is gone.
function rowIndexesNow(
  tab: CurrentTab,
  column: SnapshotColumn,
): Map<string, number[]> {
  const topDataRowIndex = topDataRowIndexOf(column.columnIdRowIndex);
  const rowIds = idColumnNow(tab, column);
  return rowIds.reduce((byId, rowId, rowIndex) => {
    if (rowIndex >= topDataRowIndex && rowId !== "") {
      const key = String(rowId);
      byId.set(key, [...(byId.get(key) ?? []), rowIndex]);
    }
    return byId;
  }, new Map<string, number[]>());
}

// The Table's ID column as it stands now, found by its column ID; none where it is gone, or was blank before the send.
function idColumnNow(
  tab: CurrentTab,
  {
    idColumnId,
    columnIdRowIndex,
  }: Pick<SnapshotColumn, "idColumnId" | "columnIdRowIndex">,
): SheetValue[] {
  if (idColumnId === undefined) return [];
  const colIndex = colIndexOf({ tab, columnIdRowIndex, columnId: idColumnId });
  if (colIndex === undefined) return [];
  return tab.columns[colIndex] ?? [];
}
