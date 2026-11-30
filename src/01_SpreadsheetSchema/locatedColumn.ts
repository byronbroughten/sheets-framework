// Where a column stood when read; the row index is the sheet's, base 0.
export interface LocatedColumn {
  sheetGid: number;
  tabTitle: string;
  table: string;
  tableId: string;
  header: string;
  columnIdRowIndex: number;
}
