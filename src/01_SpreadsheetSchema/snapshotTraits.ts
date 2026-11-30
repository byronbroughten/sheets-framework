import type { ColumnTypeBaseline } from "./columnBaseline.ts";
import type { LocatedColumn } from "./locatedColumn.ts";

// The column a snapshot record names, as it stood before the send; restore finds it again by its column ID.
export interface SnapshotColumnPlace extends LocatedColumn {
  columnId: string;
}

export interface SnapshotHeaderTrait extends SnapshotColumnPlace {
  trait: "header";
  before: string;
  after: string;
}

// Raw type and rule, never brace form, which restore can't compile.
export interface SnapshotColumnTypeTrait extends SnapshotColumnPlace {
  trait: "columnType";
  before: ColumnTypeBaseline;
  after: ColumnTypeBaseline;
}

// A column trait a send changes, with its raw sheet value before the send and the one planned for it, never read back; a later trait joins the union.
export type SnapshotTrait = SnapshotHeaderTrait | SnapshotColumnTypeTrait;
