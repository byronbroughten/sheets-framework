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
export interface SnapshotEmptyValueAllowedTrait extends SnapshotColumnPlace {
  trait: "emptyValueAllowed";
  before: boolean;
  after: boolean;
}

// A cell's entered number format; this tier can't name the Sheets module's own.
export interface SnapshotNumberFormat {
  type: string;
  pattern?: string;
}

// Null where a body row has no entered number format.
export type NumberFormatsByRowId = Record<string, SnapshotNumberFormat | null>;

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
  | SnapshotHeaderTrait
  | PlannedFormulaTrait
  | SnapshotEmptyValueAllowedTrait
  | SnapshotColumnTypeTrait;

// A column trait a send changes, with its value before the send and the one planned for it, never read back; a later trait joins the union.
export type SnapshotTrait =
  | SnapshotHeaderTrait
  | SnapshotFormulaTrait
  | SnapshotEmptyValueAllowedTrait
  | SnapshotColumnTypeTrait;
