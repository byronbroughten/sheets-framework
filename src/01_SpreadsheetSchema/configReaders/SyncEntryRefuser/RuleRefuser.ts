import { numberConditionHoldsText } from "../../../00_Source/RawSource/ConditionalFormat.ts";
import { BraceFormula } from "../BraceFormula.ts";
import {
  ruleRemovalLines,
  ruleReplacementLines,
  unplacedNewTable,
} from "../SyncPlanner.ts";
import {
  entriesOf,
  rulesOf,
  type WideNewTable,
  type WideRule,
  type WideTableEntry,
} from "../SyncPlanner/wideAlterations.ts";
import type { SyncRefusal } from "../syncRunResult.ts";
import { pairedTableKeysOf } from "../tableConfigsTypes.ts";
import { BraceRefuser, type FormulaBraceProps } from "./BraceRefuser.ts";
import {
  type ColumnNamedAt,
  namedColumnRefusals,
} from "./namedColumnRefusals.ts";
import type { NewColumnNames } from "./NewColumnNames.ts";
import type { RenamedColumnNames } from "./RenamedColumnNames.ts";

export interface RuleRefuserProps {
  table: string;
  entry: WideTableEntry;
  newColumns: NewColumnNames;
  columnNamesByTable: Map<string, string[]>;
  // Every Table entry's renames, since a brace may name another Table's column.
  renamedColumnsByTable: Map<string, RenamedColumnNames>;
}

export interface NewTableRuleRefuserProps {
  tab: string;
  newTable: WideNewTable;
  // Where the new Table sits in its alterations, as `newTables[0]`.
  at: string;
  newColumns: NewColumnNames;
  columnNamesByTable: Map<string, string[]>;
  renamedColumnsByTable: Map<string, RenamedColumnNames>;
}

interface RuleRefuserConstructorProps extends RuleRefuserProps {
  // What a refusal names: the Table, or a new Table's tab.
  refusedAs: string;
  // Where the entry sits in its alterations, ending in a dot, or "" for a top-level entry.
  pathPrefix: string;
  // The Tables the previous configs record as paired with this one, the only others a rule's brace may name.
  pairedTables: string[];
}

// Refuses a Table entry's rule naming a column neither mapped nor created by its `newColumns`, or one by its same-run new name; a brace naming a Table not paired with its own; a NUMBER_* value that isn't a number; and a handle both removed and replaced.
export class RuleRefuser {
  private refusedAs: string;
  private tableKey: string;
  private pathPrefix: string;
  private entry: WideTableEntry;
  private renamedColumns: RenamedColumnNames | undefined;
  private columnNames: string[];
  private columnNamesByTable: Map<string, string[]>;
  private pairedTables: Set<string>;
  private braceRefuser: BraceRefuser;
  private constructor({
    table,
    refusedAs,
    pathPrefix,
    entry,
    newColumns,
    columnNamesByTable,
    renamedColumnsByTable,
    pairedTables,
  }: RuleRefuserConstructorProps) {
    this.refusedAs = refusedAs;
    this.tableKey = table;
    this.pathPrefix = pathPrefix;
    this.entry = entry;
    this.columnNamesByTable = columnNamesByTable;
    this.pairedTables = new Set(pairedTables);
    this.renamedColumns = renamedColumnsByTable.get(table);
    this.columnNames = [
      ...new Set([
        ...(columnNamesByTable.get(table) ?? []),
        ...newColumns.names,
      ]),
    ];
    this.braceRefuser = new BraceRefuser({
      columnNamesByTable: new Map(columnNamesByTable).set(
        table,
        this.columnNames,
      ),
      renamedColumnsByTable,
    });
  }
  static ofTableEntry(props: RuleRefuserProps): RuleRefuser {
    return new RuleRefuser({
      ...props,
      refusedAs: props.table,
      pathPrefix: "",
      pairedTables: pairedTableKeysOf(props.table),
    });
  }
  // A new Table has only the columns its headers give, so a live Table its name matches lends it none, nor its renames, nor its pairings.
  static ofNewTable({
    tab,
    newTable,
    at,
    newColumns,
    columnNamesByTable,
    renamedColumnsByTable,
  }: NewTableRuleRefuserProps): RuleRefuser {
    const { table } = unplacedNewTable(newTable);
    const withoutLive = new Map(columnNamesByTable);
    withoutLive.delete(table);
    const withoutLiveRenames = new Map(renamedColumnsByTable);
    withoutLiveRenames.delete(table);
    return new RuleRefuser({
      table,
      refusedAs: tab,
      pathPrefix: `${at}.`,
      newColumns,
      entry: { conditionalFormats: newTable.conditionalFormats },
      columnNamesByTable: withoutLive,
      renamedColumnsByTable: withoutLiveRenames,
      pairedTables: [],
    });
  }
  get refusals(): SyncRefusal[] {
    const { refusedAs: table, tableKey, pathPrefix } = this;
    const ruleRefusals = rulesOf(this.entry).flatMap(
      ({ path: rulePath, rule }) => {
        const path = `${pathPrefix}${rulePath}`;
        return [
          ...ruleColumnNames(rule).flatMap((column) =>
            this._columnRefusals({ table, path: `${path}.columns`, column }),
          ),
          ...ruleFormulas(rule).flatMap((formula, index) => {
            const at = {
              table,
              tableKey,
              path: `${path}.condition.values[${index}]`,
              formula,
            };
            return [
              ...this.braceRefuser.formulaRefusals(at),
              ...this._unpairedBraceRefusals(at),
            ];
          }),
          ...numberRefusals({
            table,
            path: `${path}.condition.values[0]`,
            rule,
          }),
        ];
      },
    );
    return [...this._removedAndReplacedRefusals, ...ruleRefusals];
  }
  private _columnRefusals(at: ColumnNamedAt): SyncRefusal[] {
    return namedColumnRefusals(
      at,
      {
        names: this.columnNames,
        renamedColumns: this.renamedColumns,
      },
      () => ({ kind: "unknownColumn", ...at, columns: this.columnNames }),
    );
  }
  // A rule reaches another Table only by A1 address on its own rows, which only a pairing lines up; a Table no map holds is the brace refuser's.
  private _unpairedBraceRefusals({
    table,
    tableKey: ownTableKey,
    path,
    formula,
  }: FormulaBraceProps): SyncRefusal[] {
    return BraceFormula.columnsNamed({
      tableKey: ownTableKey,
      formula,
    }).flatMap(({ brace, tableKey }): SyncRefusal[] => {
      if (tableKey === ownTableKey || this.pairedTables.has(tableKey)) {
        return [];
      }
      if (!this.columnNamesByTable.has(tableKey)) return [];
      return [
        { kind: "unpairedRuleBrace", table, path, brace, braceTable: tableKey },
      ];
    });
  }
  // The update's index counts only the removals below it, so a handle in both would overwrite its neighbour.
  private get _removedAndReplacedRefusals(): SyncRefusal[] {
    const { remove = [], replace } = this.entry.conditionalFormats ?? {};
    return entriesOf(replace).flatMap(([handle]): SyncRefusal[] => {
      if (!remove.includes(handle)) return [];
      return [
        {
          kind: "removedAndReplaced",
          table: this.refusedAs,
          path: `${this.pathPrefix}${ruleReplacementLines.path({ handle })}`,
          removedAt: `${this.pathPrefix}${ruleRemovalLines.path({ handle })}`,
        },
      ];
    });
  }
}

function ruleColumnNames({ columns }: WideRule): string[] {
  if (columns === "all") return [];
  return columns;
}

// Only a custom formula's value compiles its braces; any other value is a literal.
function ruleFormulas({ condition }: WideRule): string[] {
  if (condition.type !== "CUSTOM_FORMULA") return [];
  return condition.values ?? [];
}

interface NumberRefusalsProps {
  table: string;
  path: string;
  rule: WideRule;
}

// A NUMBER_* rule sends one value, so only the first is read, as `compiledCondition` reads it.
function numberRefusals({
  table,
  path,
  rule: { condition },
}: NumberRefusalsProps): SyncRefusal[] {
  const value = condition.values?.[0];
  if (value === undefined || !numberConditionHoldsText(condition.type, value)) {
    return [];
  }
  return [
    { kind: "notANumber", table, path, conditionType: condition.type, value },
  ];
}
