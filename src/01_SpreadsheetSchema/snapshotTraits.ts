// The column a trait record names, as it stood before the send; the row index is the sheet's, base 0.
interface SnapshotTraitColumn {
  sheetGid: number;
  tabTitle: string;
  table: string;
  tableId: string;
  columnId: string;
  header: string;
  columnIdRowIndex: number;
}

export interface SnapshotHeaderTrait extends SnapshotTraitColumn {
  trait: "header";
  before: string;
  after: string;
}

// A column trait a send changes, with its raw sheet value before the send and the one the send gives it; a later trait joins the union.
export type SnapshotTrait = SnapshotHeaderTrait;
