import type {
  RowWrites,
  SheetStateRaw,
  SheetWriteQueueRaw,
  SpreadsheetFetchQueueRaw,
  SpreadsheetWriteQueueRaw,
  TableFetchQueueRaw,
  TableStateRaw,
  TableWorkingStateRaw,
  TableWriteQueueRaw,
  TableWrites,
  WriteOperations,
} from "./StateRaw.ts";

export const emptyStateRaw = {
  writeOperations(): WriteOperations {
    return {
      addSheet: [],
      deleteSheet: [],
      hideSheetColumn: [],
      addTable: [],
      deleteTable: [],
      appendTableRows: [],
      fillCell: [],
      deleteTableRows: [],
      sortTable: [],
      insertTableEndColumns: [],
      changeTableColumns: [],
      fillColumn: [],
      findReplace: [],
      deleteConditionalFormatRule: [],
      addConditionalFormatRule: [],
      updateConditionalFormatRule: [],
      deleteProtectedRange: [],
      addProtectedRange: [],
      renameSheet: [],
      updateTabProperties: [],
      renameTable: [],
      setTableColumnProperties: [],
      addCheckboxValidation: [],
      raw: [],
    };
  },
  spreadsheetFetchQueue(): SpreadsheetFetchQueueRaw {
    return { gridRanges: [] };
  },
  spreadsheetWriteQueue(): SpreadsheetWriteQueueRaw {
    return { operations: emptyStateRaw.writeOperations() };
  },
  tableWrites(): TableWrites {
    return {
      sort: undefined,
      insertTableEndColumnCount: 0,
      columnChanges: [],
      fillColumns: [],
      findReplaces: [],
      columnTypes: new Map(),
      appendedFormulaColIndexes: new Set(),
      gridGrownRowCount: 0,
      checkboxCells: [],
      conditionalFormatRules: [],
      editProtections: [],
      shouldDeleteTable: false,
    };
  },
  rowWrites(): RowWrites {
    return {
      shouldAppendRow: false,
      shouldDeleteRow: false,
      fillCells: new Map(),
    };
  },
  tableWriteQueue(): TableWriteQueueRaw {
    return {
      table: emptyStateRaw.tableWrites(),
      rows: new Map(),
      reservedRowIndexes: new Set(),
    };
  },
  sheetWriteQueue(): SheetWriteQueueRaw {
    return { appendedRowCount: 0, appendedColumnCount: 0 };
  },
  tableFetchQueue(): TableFetchQueueRaw {
    return {
      toFinalize: {
        rows: new Set(),
        columns: new Set(),
        cells: new Map(),
      },
    };
  },
  tableState(sheetGid: number): TableStateRaw {
    return {
      sheetGid,
      properties: undefined,
      working: emptyTableWorkingState(),
      fetchQueue: emptyStateRaw.tableFetchQueue(),
      writeQueue: emptyStateRaw.tableWriteQueue(),
    };
  },
  sheetState(): SheetStateRaw {
    return {
      working: {
        title: undefined,
        rowCount: undefined,
        columnCount: undefined,
        tabProperties: undefined,
        hasFetchedHeaderZone: false,
        conditionalFormats: { rules: undefined, isStale: false },
        editProtections: { protections: undefined, isStale: false },
      },
      fetchQueue: {
        shouldGatherConditionalFormats: false,
        shouldGatherEditProtections: false,
        shouldGatherHeaderZone: false,
      },
      writeQueue: emptyStateRaw.sheetWriteQueue(),
      tablesBeforePropertiesById: new Map(),
    };
  },
};

function emptyTableWorkingState(): TableWorkingStateRaw {
  return {
    isCellStateStale: false,
    hasFetchedColumnIds: false,
    selectedRowIndexes: undefined,
    rowStates: new Map(),
    columnStates: new Map(),
  };
}
