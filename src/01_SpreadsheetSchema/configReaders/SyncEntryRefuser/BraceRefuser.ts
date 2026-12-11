import { BraceFormula } from "../BraceFormula.ts";
import { unplacedNewTable } from "../SyncPlanner.ts";
import {
  entriesOf,
  type WideNewTable,
  type WideTableEntry,
} from "../SyncPlanner/wideAlterations.ts";
import type { SyncRefusal } from "../syncRunResult.ts";
import { namedColumnRefusals } from "./namedColumnRefusals.ts";
import type { RenamedColumnNames } from "./RenamedColumnNames.ts";

interface BraceRefuserProps {
  columnNamesByTable: Map<string, string[]>;
  renamedColumnsByTable?: Map<string, RenamedColumnNames>;
}

export interface NewTableAt {
  tab: string;
  newTable: WideNewTable;
  at: string;
}

export interface FormulaBraceProps {
  // The name a refusal gives; `tableKey` is the one a bare brace resolves against.
  table: string;
  tableKey: string;
  path: string;
  formula: string;
}

// Refuses a formula's malformed braces, and the ones naming a column it doesn't know.
export class BraceRefuser {
  private columnNamesByTable: Map<string, string[]>;
  private renamedColumnsByTable: Map<string, RenamedColumnNames>;

  constructor({
    columnNamesByTable,
    renamedColumnsByTable = new Map(),
  }: BraceRefuserProps) {
    this.columnNamesByTable = columnNamesByTable;
    this.renamedColumnsByTable = renamedColumnsByTable;
  }

  tableEntryRefusals(table: string, entry: WideTableEntry): SyncRefusal[] {
    return entriesOf(entry.columns).flatMap(([column, { formula }]) => {
      if (formula === undefined) return [];
      return this.formulaRefusals({
        table,
        tableKey: table,
        path: `${column}.formula`,
        formula,
      });
    });
  }
  // A brace naming the new Table resolves against its planned columns, each named as the regen will name its header.
  newTableRefusals({ tab, newTable, at }: NewTableAt): SyncRefusal[] {
    const { table: tableKey, columns } = unplacedNewTable(newTable);
    const withPlanned = new BraceRefuser({
      columnNamesByTable: new Map(this.columnNamesByTable).set(
        tableKey,
        columns.map(({ column }) => column),
      ),
      renamedColumnsByTable: this.renamedColumnsByTable,
    });
    return newTable.columns.flatMap(({ formula }, columnIndex) => {
      if (formula === undefined) return [];
      return withPlanned.formulaRefusals({
        table: tab,
        tableKey,
        path: `${at}.columns[${columnIndex}].formula`,
        formula,
      });
    });
  }
  formulaRefusals({
    table,
    tableKey: ownTableKey,
    path,
    formula,
  }: FormulaBraceProps): SyncRefusal[] {
    const malformed = BraceFormula.malformedBraces({ formula }).map(
      (brace): SyncRefusal => ({ kind: "malformedBrace", table, path, brace }),
    );
    const unknown = BraceFormula.columnsNamed({
      tableKey: ownTableKey,
      formula,
    }).flatMap(({ brace, tableKey, columnName }): SyncRefusal[] => {
      const columnNames = this.columnNamesByTable.get(tableKey);
      return namedColumnRefusals({
        at: { table, path, column: columnName },
        columns: {
          names: columnNames,
          renamedColumns: this.renamedColumnsByTable.get(tableKey),
        },
        unknown: () => {
          const braceSite = { table, path, brace, braceTable: tableKey };
          if (columnNames === undefined) {
            return { kind: "unknownBraceTable", ...braceSite };
          }
          return { kind: "unknownBrace", ...braceSite, columns: columnNames };
        },
      });
    });
    return [...malformed, ...unknown];
  }
}
