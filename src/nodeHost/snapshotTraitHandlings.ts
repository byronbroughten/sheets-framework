import type { GoogleRequest } from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type {
  PlannedFormulaTrait,
  PlannedTrait,
  SnapshotColumnTypeTrait,
  SnapshotFormulaTrait,
  SnapshotHeadCellTrait,
  SnapshotTrait,
} from "../01_SpreadsheetSchema/snapshotTraits.ts";
import type { ChangedCell } from "./SendSnapshotRestorer/SnapshotColumnRestorer.ts";
import type { SnapshotCurrentTabs } from "./SendSnapshotRestorer/SnapshotCurrentTabs.ts";
import type { TraitRestoreResult } from "./SendSnapshotRestorer/SnapshotHeadCellRestorer.ts";
import type { ColumnFormatsTaker } from "./SendSnapshotTaker/ColumnFormatsTaker.ts";

export type FormulaRows = Pick<
  SnapshotFormulaTrait,
  "idColumnId" | "formulasByRowId"
>;

// What the host read of the rows for the planned traits.
export interface TraitRowReads {
  // Undefined where no flush went out.
  formulaRows: Map<PlannedFormulaTrait, FormulaRows> | undefined;
  columnFormats: ColumnFormatsTaker;
}

export type TraitRestore =
  // Off the sheet, so the host's file check covers it.
  | { kind: "offSheet" }
  | { kind: "gone" }
  | Exclude<TraitRestoreResult, { kind: "restored" }>
  | {
      kind: "restored";
      requests: GoogleRequest[];
      // Sent after the column-properties writes.
      formatRequests: GoogleRequest[];
    }
  // Judged row by row, so some rows can be written while others are named as changed.
  | { kind: "filled"; requests: GoogleRequest[]; changedRows: ChangedCell[] };

type TraitKind = SnapshotTrait["trait"];
type PlannedTraitsByKind = {
  [TK in TraitKind]: Extract<PlannedTrait, { trait: TK }>;
};
type SnapshotTraitsByKind = {
  [TK in TraitKind]: Extract<SnapshotTrait, { trait: TK }>;
};

interface TraitHandling<TK extends TraitKind> {
  // The trait itself where its restore writes a column type, else none.
  columnTypes(trait: PlannedTraitsByKind[TK]): SnapshotColumnTypeTrait[];
  // The trait itself where the send fills the column with a formula, else none.
  formulaFills(trait: PlannedTraitsByKind[TK]): PlannedFormulaTrait[];
  taken(
    trait: PlannedTraitsByKind[TK],
    reads: TraitRowReads,
  ): SnapshotTraitsByKind[TK];
  restore(
    trait: SnapshotTraitsByKind[TK],
    tabs: SnapshotCurrentTabs,
  ): TraitRestore;
}

// A header and each group heading are one head cell of their column, written back as the send found it.
const headCellHandling = {
  columnTypes: () => [],
  formulaFills: () => [],
  taken: <HT extends SnapshotHeadCellTrait>(trait: HT): HT => trait,
  restore(
    trait: SnapshotHeadCellTrait,
    tabs: SnapshotCurrentTabs,
  ): TraitRestore {
    const result = tabs.headCellRestorer(trait)?.restore();
    if (result === undefined) return { kind: "gone" };
    if (result.kind !== "restored") return result;
    return { ...result, formatRequests: [] };
  },
};

// Every question the send snapshot asks that differs by trait kind, so a new kind answers them all here.
const traitHandlings: { [TK in TraitKind]: TraitHandling<TK> } = {
  header: headCellHandling,
  groupHeading1: headCellHandling,
  groupHeading2: headCellHandling,
  formula: {
    columnTypes: () => [],
    formulaFills: (trait) => [trait],
    taken(trait, { formulaRows }): SnapshotFormulaTrait {
      const rows = formulaRows?.get(trait);
      return { ...trait, ...(rows ?? { formulasByRowId: {} }) };
    },
    restore(trait, tabs): TraitRestore {
      const result = tabs.formulaRestorer(trait)?.restore();
      if (result === undefined) return { kind: "gone" };
      const { table, header } = trait;
      return {
        kind: "filled",
        requests: result.requests,
        changedRows: result.changedRowIds.map((rowId) => ({
          table,
          header,
          rowId,
        })),
      };
    },
  },
  canBeEmpty: {
    columnTypes: () => [],
    formulaFills: () => [],
    taken: (trait) => trait,
    restore: () => ({ kind: "offSheet" }),
  },
  columnType: {
    columnTypes: (trait) => [trait],
    formulaFills: () => [],
    taken: (trait, { columnFormats }) => columnFormats.withFormats(trait),
    restore(trait, tabs): TraitRestore {
      const result = tabs.columnTypeRestorer(trait)?.restore();
      if (result === undefined) return { kind: "gone" };
      if (result.kind !== "restored") return result;
      return {
        kind: "restored",
        requests: [],
        formatRequests: result.requests,
      };
    },
  },
};

export function columnTypeTraits(
  traits: PlannedTrait[],
): SnapshotColumnTypeTrait[] {
  return traits.flatMap((trait) => handlingOf(trait.trait).columnTypes(trait));
}

export function formulaFillTraits(
  traits: PlannedTrait[],
): PlannedFormulaTrait[] {
  return traits.flatMap((trait) => handlingOf(trait.trait).formulaFills(trait));
}

export function takenTrait(
  trait: PlannedTrait,
  reads: TraitRowReads,
): SnapshotTrait {
  return handlingOf(trait.trait).taken(trait, reads);
}

export function restoreTrait(
  trait: SnapshotTrait,
  tabs: SnapshotCurrentTabs,
): TraitRestore {
  return handlingOf(trait.trait).restore(trait, tabs);
}

function handlingOf<TK extends TraitKind>(trait: TK): TraitHandling<TK> {
  return traitHandlings[trait];
}
