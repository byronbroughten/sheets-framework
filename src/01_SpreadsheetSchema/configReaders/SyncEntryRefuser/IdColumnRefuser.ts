import { tableLayout } from "../../tableLayout.ts";
import {
  moveColumnPath,
  type WideTableEntry,
} from "../SyncPlanner/wideAlterations.ts";
import type { SyncRefusal } from "../syncRunResult.ts";

type IdColumnAltered = Extract<SyncRefusal, { kind: "idColumnAltered" }>;

const { idColumnName } = tableLayout;

// A formula replaces the row IDs and a header stops naming the ID column, so either overwrites it.
const idColumnTraits = [
  { trait: "deleted", alteration: "deletes" },
  { trait: "formula", alteration: "overwrites" },
  { trait: "header", alteration: "overwrites" },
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
  private get _traitRefusals(): IdColumnAltered[] {
    const idColumn = this.entry.columns?.[idColumnName];
    if (idColumn === undefined) return [];
    return idColumnTraits.flatMap(({ trait, alteration }) => {
      if (idColumn[trait] === undefined) return [];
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
