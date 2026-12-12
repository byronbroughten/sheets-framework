import { Arr } from "@byronbroughten/utils/arr";

import type { ModelableConditionalFormatRule } from "../../00_Source/RawSource/ConditionalFormat.ts";
import { SheetIndex } from "../../00_Source/RawSource/SheetIndex.ts";
import type { RuleLayout } from "../../01_SpreadsheetSchema/configReaders/BraceFormula.ts";
import { IntendedRule } from "../../01_SpreadsheetSchema/configReaders/IntendedRule.ts";
import type {
  RuleRecordsTab,
  RuleRecordsTable,
} from "../../01_SpreadsheetSchema/configReaders/RuleRecords.ts";
import {
  type IntendedTrait,
  isColumnDeletion,
} from "../../01_SpreadsheetSchema/configReaders/SyncPlanner.ts";
import type { WideRule } from "../../01_SpreadsheetSchema/configReaders/SyncPlanner/wideAlterations.ts";
import {
  pairedTableKeysOf,
  tableConfigsByName,
} from "../../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import type {
  MintedNewColumn,
  PlannedColumnMove,
} from "../ColumnConfigsOperator/ColumnConfigsLayoutOperator.ts";
import { blockMoveOf } from "../ColumnConfigsOperator/TableColumnOrder.ts";

// The run's column deletes and inserts, which move the layout a rule compiles against; moves stay out: replacements, additions and re-spans are sent before the move, so they compile on the layout without it.
export interface PlannedColumnChanges {
  sentTraits: IntendedTrait[];
  newColumns: MintedNewColumn[];
}

// A Table's rule layout, with the tab it was read on.
export interface TableOnTab {
  sheetGid: number;
  tab: RuleRecordsTab;
  table: RuleRecordsTable;
}

// `moves` only for a rule sent after them, in the move's batch.
interface PlannedRuleLayoutsProps {
  tableKey: string;
  rules: TableOnTab;
  columnChanges: PlannedColumnChanges;
  moves: PlannedColumnMove[];
}

interface CompiledOnPlan {
  compiled: ModelableConditionalFormatRule;
  plannedTable: RuleRecordsTable;
}

interface PlannedPairedTable {
  previousKey: string;
  readKey: string;
  layout: RuleLayout;
}

interface LeftNeighbourProps {
  neighbourLayout: RuleLayout;
  layout: RuleLayout;
}

// One Table's layout and its paired Tables', as the run's column changes leave them.
export class PlannedRuleLayouts {
  private readonly _props: PlannedRuleLayoutsProps;

  constructor(props: PlannedRuleLayoutsProps) {
    this._props = props;
  }

  compile(rule: WideRule): CompiledOnPlan {
    const { tableKey, rules } = this._props;
    const pairedTables = this._pairedTables();
    const plannedTable: RuleRecordsTable = {
      ...rules.table,
      layout: this._plannedLayout(tableKey, rules.table.layout),
      // By the read's name, as the refetch names the brace it reads back.
      pairedLayouts: new Map(
        pairedTables.map(({ readKey, layout }) => [readKey, layout]),
      ),
    };
    return {
      compiled: IntendedRule.compile({
        tableKey,
        sheetGid: rules.sheetGid,
        layout: plannedTable.layout,
        rule,
        pairedLayouts: new Map(
          pairedTables.map(({ previousKey, layout }) => [previousKey, layout]),
        ),
      }),
      plannedTable,
    };
  }

  // A pairing keeps both Tables on one tab, so the rule's own tab read holds them; matched by ID, since the read's name follows a Table renamed on the sheet and a brace names the previous configs' one.
  private _pairedTables(): PlannedPairedTable[] {
    const { tableKey, rules } = this._props;
    const pairedTableKeysById = new Map(
      pairedTableKeysOf(tableKey).flatMap((pairedKey): [string, string][] => {
        const tableId = tableConfigsByName()[pairedKey]?.tableId;
        if (tableId === undefined) return [];
        return [[tableId, pairedKey]];
      }),
    );
    return rules.tab.tables.flatMap((other): PlannedPairedTable[] => {
      const previousKey = pairedTableKeysById.get(other.tableId);
      if (previousKey === undefined) return [];
      const layout = this._plannedLayout(previousKey, other.layout);
      const { rowIndex, colIndex } = layout.headerTopLeft;
      const shift = this._neighbourShift(other.layout);
      return [
        {
          previousKey,
          readKey: other.tableKey,
          layout: {
            ...layout,
            headerTopLeft: {
              rowIndex,
              colIndex: SheetIndex.col(colIndex + shift),
            },
          },
        },
      ];
    });
  }
  private _plannedLayout(table: string, layout: RuleLayout): RuleLayout {
    const changed = this._reshapedLayout(table, layout);
    // Each move's indexes are Table-relative, on the layout the one before leaves.
    const columnNames = this._props.moves.reduce(
      (names, move) =>
        move.table === table ? Arr.moveBlock(names, blockMoveOf(move)) : names,
      changed.columnNamesLeftToRight,
    );
    return { ...changed, columnNamesLeftToRight: columnNames };
  }
  private _reshapedLayout(table: string, layout: RuleLayout): RuleLayout {
    const { sentTraits, newColumns } = this._props.columnChanges;
    return IntendedRule.plannedLayout({
      layout,
      deletedColumns: deletedColumnsOf(sentTraits, table),
      newColumns: newColumns.filter((newColumn) => newColumn.table === table),
    });
  }
  // A left neighbour's delete or insert shifts every cell to its right in the neighbour's own rows, so it moves the header of a Table sharing them.
  private _neighbourShift(layout: RuleLayout): number {
    const previousKeysById = new Map(
      Object.entries(tableConfigsByName()).map(([key, { tableId }]) => [
        tableId,
        key,
      ]),
    );
    return this._props.rules.tab.tables.reduce((shift, neighbour) => {
      const neighbourLayout = neighbour.layout;
      const previousKey = previousKeysById.get(neighbour.tableId);
      if (previousKey === undefined) return shift;
      if (!isLeftNeighbour({ neighbourLayout, layout })) return shift;
      const reshaped = this._reshapedLayout(previousKey, neighbourLayout);
      const widthChange =
        reshaped.columnNamesLeftToRight.length -
        neighbourLayout.columnNamesLeftToRight.length;
      return shift + widthChange;
    }, 0);
  }
}

function deletedColumnsOf(
  sentTraits: IntendedTrait[],
  table: string,
): string[] {
  return sentTraits.flatMap((intended) => {
    if (intended.kind !== "column" || !isColumnDeletion(intended)) return [];
    if (intended.table !== table) return [];
    return [intended.column];
  });
}

// For two Tables on one tab: the neighbour starts further left and shares any of the Table's rows.
export function isLeftNeighbour({
  neighbourLayout,
  layout,
}: LeftNeighbourProps): boolean {
  return (
    neighbourLayout.headerTopLeft.colIndex < layout.headerTopLeft.colIndex &&
    neighbourLayout.headerTopLeft.rowIndex < layout.endRowIndex &&
    layout.headerTopLeft.rowIndex < neighbourLayout.endRowIndex
  );
}
