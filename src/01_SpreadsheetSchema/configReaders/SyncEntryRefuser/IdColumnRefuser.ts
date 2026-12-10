import type { ColumnTypeBaseline } from "../../columnBaseline.ts";
import { tableLayout } from "../../tableLayout.ts";
import {
  moveColumnPath,
  type WideColumnEntry,
  type WideNewTable,
  type WideTableEntry,
} from "../SyncPlanner/wideAlterations.ts";
import type { SyncRefusal } from "../syncRunResult.ts";

type IdColumnAltered = Extract<SyncRefusal, { kind: "idColumnAltered" }>;

type NewIdColumnType = Extract<SyncRefusal, { kind: "newIdColumnType" }>;

const { idColumnName, idColumnType, idHeader } = tableLayout;

// A formula replaces the row IDs, a header stops naming the ID column and another column type can reformat or validate the IDs away, so each overwrites it.
const idColumnTraits = [
  { trait: "isDeleted", alteration: "deletes" },
  { trait: "formula", alteration: "overwrites" },
  { trait: "header", alteration: "overwrites" },
  { trait: "columnType", alteration: "overwrites" },
] as const;

// Refuses an API-access Table entry that deletes, overwrites or moves its ID column; a move that only shifts it is let through.
export class IdColumnRefuser {
  private table: string;
  private entry: WideTableEntry;

  constructor(table: string, entry: WideTableEntry) {
    this.table = table;
    this.entry = entry;
  }

  get refusals(): IdColumnAltered[] {
    return [...this._traitRefusals, ...this._moveRefusals];
  }

  // A new Table's ID column, which it declares by its header; one declaring no type is created as text.
  static newTableRefusals(
    newTable: WideNewTable,
    at: string,
  ): NewIdColumnType[] {
    return newTable.columns.flatMap(
      ({ header, columnType }, index): NewIdColumnType[] => {
        if (header !== idHeader || columnType === undefined) return [];
        if (isIdColumnType(columnType)) return [];
        const path = `${at}.columns[${index}].columnType`;
        return [{ kind: "newIdColumnType", table: newTable.name, path }];
      },
    );
  }

  private get _traitRefusals(): IdColumnAltered[] {
    const idColumn = this.entry.columns?.[idColumnName];
    if (idColumn === undefined) return [];
    return idColumnTraits.flatMap(({ trait, alteration }) => {
      if (!altersIdColumn(idColumn, trait)) return [];
      return [this._refusal(`${idColumnName}.${trait}`, alteration)];
    });
  }
  private get _moveRefusals(): IdColumnAltered[] {
    return (this.entry.moves ?? []).flatMap(({ columns }, index) =>
      columns.flatMap((column, columnIndex) => {
        if (column !== idColumnName) return [];
        return [this._refusal(moveColumnPath({ index, columnIndex }), "moves")];
      }),
    );
  }
  private _refusal(
    path: string,
    alteration: IdColumnAltered["alteration"],
  ): IdColumnAltered {
    return { kind: "idColumnAltered", table: this.table, path, alteration };
  }
}

function altersIdColumn(
  idColumn: WideColumnEntry,
  trait: (typeof idColumnTraits)[number]["trait"],
): boolean {
  if (idColumn[trait] === undefined) return false;
  // Setting the type the ID column must have is how one without it gets there.
  if (trait === "columnType") return !isIdColumnType(idColumn.columnType);
  return true;
}

// A rule on the text type could still validate the IDs away.
function isIdColumnType(columnType: ColumnTypeBaseline | undefined): boolean {
  return columnType?.type === idColumnType && columnType.rule === null;
}
