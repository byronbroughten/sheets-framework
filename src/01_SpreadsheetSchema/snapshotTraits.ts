import type { EnteredNumberFormat } from "../00_Source/RawSource/RawSource.ts";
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

// `before` is the head cell as read: a level-2 heading shares the action row, so a forced send may have written over a checkbox's boolean.
interface GroupHeadingValues extends SnapshotColumnPlace {
  before: string | boolean;
  after: string;
}

export interface SnapshotGroupHeading1Trait extends GroupHeadingValues {
  trait: "groupHeading1";
}

export interface SnapshotGroupHeading2Trait extends GroupHeadingValues {
  trait: "groupHeading2";
}

// A trait restore writes back into one of the column's head cells.
export type SnapshotHeadCellTrait =
  | SnapshotHeaderTrait
  | SnapshotGroupHeading1Trait
  | SnapshotGroupHeading2Trait;

// Raw on both sides, since restore can't compile brace form: `before` is the column's top formula, blank where it had none, and `after` the formula the send fills every body row with.
export interface PlannedFormulaTrait extends SnapshotColumnPlace {
  trait: "formula";
  before: string;
  after: string;
}

// The host adds each body row's cell as it stood just before the fill, by row ID, since the planner reads only the top formula.
export interface SnapshotFormulaTrait extends PlannedFormulaTrait {
  // The column ID of the Table's ID column, which finds each row again; undefined where it read blank.
  idColumnId?: string | undefined;
  // As a FORMULA read gives each cell; this tier can't name the Sheets module's SheetValue.
  formulasByRowId: Record<string, string | number | boolean>;
}

// Never on the sheet: restore puts it back in the generated column configs.
export interface SnapshotCanBeEmptyTrait extends SnapshotColumnPlace {
  trait: "canBeEmpty";
  canBeEmptyBefore: boolean;
  canBeEmptyAfter: boolean;
}

// Null where a body row has no entered number format.
export type NumberFormatsByRowId = Record<string, EnteredNumberFormat | null>;

// Each body row's number format by its row ID; `after` is undefined in a file written before a flush, as the send hadn't ended.
export interface SnapshotNumberFormats {
  before: NumberFormatsByRowId;
  after?: NumberFormatsByRowId;
}

// Raw type and rule, never brace form, which restore can't compile.
export interface SnapshotColumnTypeTrait extends SnapshotColumnPlace {
  trait: "columnType";
  before: ColumnTypeBaseline;
  after: ColumnTypeBaseline;
  // The host adds them; undefined where the Table has no ID column, or its column or Table couldn't be found.
  numberFormats?: SnapshotNumberFormats;
}

// A column trait as sync plans it, before the host reads what the rows hold.
export type PlannedTrait =
  | SnapshotHeadCellTrait
  | PlannedFormulaTrait
  | SnapshotCanBeEmptyTrait
  | SnapshotColumnTypeTrait;

// A column trait a send changes, with its value before the send and the one planned for it, never read back; a later trait joins the union.
export type SnapshotTrait =
  | SnapshotHeadCellTrait
  | SnapshotFormulaTrait
  | SnapshotCanBeEmptyTrait
  | SnapshotColumnTypeTrait;
