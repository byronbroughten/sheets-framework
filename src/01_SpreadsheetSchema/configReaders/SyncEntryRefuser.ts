import { Val } from "@byronbroughten/utils/val";

import { apiAccessChanges, hasApiAccess } from "./apiAccessChanges.ts";
import type { IdNameMapGeneric } from "./idNameMapTypes.ts";
import {
  BraceRefuser,
  type NewTableAt,
} from "./SyncEntryRefuser/BraceRefuser.ts";
import { IdColumnRefuser } from "./SyncEntryRefuser/IdColumnRefuser.ts";
import { NewColumnNames } from "./SyncEntryRefuser/NewColumnNames.ts";
import { PairingRefuser } from "./SyncEntryRefuser/PairingRefuser.ts";
import { PlacementsRefuser } from "./SyncEntryRefuser/PlacementsRefuser.ts";
import { RenamedColumnNames } from "./SyncEntryRefuser/RenamedColumnNames.ts";
import { RuleRefuser } from "./SyncEntryRefuser/RuleRefuser.ts";
import { sheetTraits, tabTraits } from "./SyncPlanner.ts";
import {
  entriesOf,
  newColumnGroupColumnPath,
  newColumnPath,
  rulesOf,
  type WideAlterations,
  type WideNewTable,
  type WideTableEntry,
} from "./SyncPlanner/wideAlterations.ts";
import type { SyncEntry, SyncRefusal } from "./syncRunResult.ts";

export interface SyncEntryRefuserProps {
  alterations: WideAlterations;
  // The previous one: what the last sync recorded, since nothing is read yet.
  idNameMap: IdNameMapGeneric;
}

type NotSendableYet = Extract<SyncRefusal, { kind: "notSendableYet" }>;
type TraitEntry = Pick<NotSendableYet, "entry" | "name">;
type TabTraitEntry = TraitEntry & { entry: Exclude<SyncEntry, "tables"> };
type MapEntry = Extract<SyncRefusal, { kind: "noSuchTable" }>["entry"];
type NoSuchBeforeTab = Extract<SyncRefusal, { kind: "noSuchBeforeTab" }>;

// Only these traits can be sent so far; each later trait ticket takes its trait off this refusal.
export const sendableTraits = {
  table: new Set<string>([
    ...sheetTraits.table,
    "hasApiAccess",
    "anchorTable",
    "newColumns",
    "moves",
    "conditionalFormats.remove",
    "conditionalFormats.replace",
    "conditionalFormats.add",
  ]),
  column: new Set<string>([...sheetTraits.column, "canBeEmpty"]),
  // A new column's own traits: a formula or column type would need a write after the insert.
  newColumn: new Set<string>(["header", "canBeEmpty"]),
  newColumnGroup: new Set<string>(["columns", "before"]),
  tab: new Set<string>([...tabTraits, ...sheetTraits.tab, "newTables"]),
  newTab: new Set<string>([...tabTraits, "tables"]),
  newTable: new Set<string>([
    "name",
    "columns",
    "gap",
    "conditionalFormats.add",
  ]),
  newTableColumn: new Set<string>([
    "header",
    "canBeEmpty",
    "formula",
    "columnType",
  ]),
} as const;

interface TraitPath {
  level: keyof typeof sendableTraits;
  trait: string;
  // The trait as a refusal names it: `column.trait` for a column's.
  path: string;
}

// Pure: refuses what can't be planned from intended state and the previous ID-name map alone, so before any read.
export class SyncEntryRefuser {
  static init(props: SyncEntryRefuserProps): SyncEntryRefuser {
    return new SyncEntryRefuser(props);
  }

  private alterations: WideAlterations;
  private idNameMap: IdNameMapGeneric;

  constructor(props: SyncEntryRefuserProps) {
    this.alterations = props.alterations;
    this.idNameMap = props.idNameMap;
  }

  get refusals(): SyncRefusal[] {
    return withoutRepeats([
      ...this._tableRefusals,
      ...this._tabRefusals,
      ...this._newTabRefusals,
      ...new PairingRefuser({
        alterations: this.alterations,
        idNameMap: this.idNameMap,
      }).refusals,
    ]);
  }

  // Checked against the map, not the Table configs: those hold only Tables with API access.
  private get _tableRefusals(): SyncRefusal[] {
    const mapTables = Object.values(this.idNameMap.tables);
    // No type-level check that an entry names a Table with API access, for type-check cost; reconsider if the typing budget or the ID-name map's typing is revisited.
    const apiAccessNames = new Set(
      mapTables.flatMap((mapTable) => {
        if (!hasApiAccess(mapTable)) return [];
        return [mapTable.name];
      }),
    );
    const columnNamesByTable = this._columnNamesByTable;
    const renamedColumnsByTable = RenamedColumnNames.byTable(this.alterations);
    const braceRefuser = this._braceRefuser;
    const revokedTables = this._revokedTables;
    return entryRefusals({
      entry: "tables",
      mapNames: mapTables.map(({ name }) => name),
      entries: entriesOf(this.alterations.tables),
      traitRefusals: (table, entry) => {
        if (!apiAccessNames.has(table)) {
          return noApiAccessRefusals(table, entry);
        }
        const newColumns = NewColumnNames.ofTableEntry(entry);
        let idColumnRefusals: SyncRefusal[] = [];
        // Revoking access in the same run frees the ID column, since row matching then stops reading it.
        if (!revokedTables.has(table)) {
          idColumnRefusals = new IdColumnRefuser(table, entry).refusals;
        }
        return [
          ...tableTraitRefusals(table, entry),
          ...newColumns.repeatRefusals(table),
          ...new PlacementsRefuser(table, entry).refusals,
          ...idColumnRefusals,
          ...braceRefuser.tableEntryRefusals(table, entry),
          ...RuleRefuser.ofTableEntry({
            table,
            entry,
            newColumns,
            columnNamesByTable,
            renamedColumnsByTable,
          }).refusals,
        ];
      },
    });
  }
  private get _revokedTables(): Set<string> {
    const { revokedTableIds } = apiAccessChanges(
      this.alterations,
      this.idNameMap,
    );
    return new Set(
      revokedTableIds.map(
        (tableId) =>
          Val.assert(this.idNameMap.tables[tableId], `Map Table ${tableId}`)
            .name,
      ),
    );
  }
  private get _braceRefuser(): BraceRefuser {
    return new BraceRefuser({ columnNamesByTable: this._columnNamesByTable });
  }
  private get _columnNamesByTable(): Map<string, string[]> {
    return new Map(
      Object.values(this.idNameMap.tables).map(({ name, columns }) => [
        name,
        Object.keys(columns ?? {}),
      ]),
    );
  }
  private get _tabRefusals(): SyncRefusal[] {
    return entryRefusals({
      entry: "tabs",
      mapNames: Object.values(this.idNameMap.tabs).map(({ name }) => name),
      entries: entriesOf(this.alterations.tabs),
      traitRefusals: (tab, entry) => {
        const tabEntry: TabTraitEntry = { entry: "tabs", name: tab };
        return [
          ...refusedPaths(
            tabEntry,
            traitPathsAt({ level: "tab", entry, prefix: "" }),
          ),
          ...this._newTablesRefusals({
            tabEntry,
            newTables: entry.newTables ?? [],
            tablesAt: "newTables",
          }),
        ];
      },
    });
  }
  private get _newTabRefusals(): SyncRefusal[] {
    const newTabs = this.alterations.newTabs ?? [];
    // A new tab's traits go out after every addSheet, so a `before` the sheet can't resolve then fails with a write already landed.
    const beforeTabs = new Set([
      ...Object.values(this.idNameMap.tabs).map(({ name }) => name),
      ...newTabs.map(({ title }) => title),
    ]);
    return newTabs.flatMap((newTab, index) => {
      const at = `newTabs[${index}]`;
      const tab = newTab.title;
      const tabEntry: TabTraitEntry = { entry: "newTabs", name: tab };
      // addSheet is sent only with a Table to create on it.
      let tablesRefusals: SyncRefusal[] = [
        notSendableYet({ ...tabEntry, path: `${at}.tables` }),
      ];
      if (newTab.tables.length > 0) {
        tablesRefusals = this._newTablesRefusals({
          tabEntry,
          newTables: newTab.tables,
          tablesAt: `${at}.tables`,
        });
      }
      const { before } = newTab;
      const beforeRefusals: SyncRefusal[] = [];
      if (before !== undefined && !beforeTabs.has(before)) {
        beforeRefusals.push(
          noSuchBeforeTab({ table: tab, path: `${at}.before`, before }),
        );
      }
      return [
        ...refusedPaths(
          tabEntry,
          traitPathsAt({ level: "newTab", entry: newTab, prefix: `${at}.` }),
        ),
        ...beforeRefusals,
        ...tablesRefusals,
      ];
    });
  }
  private _newTablesRefusals({
    tabEntry,
    newTables,
    tablesAt,
  }: NewTablesRefusalsProps): SyncRefusal[] {
    return newTables.flatMap((newTable, index) =>
      this._newTableRefusals({
        tabEntry,
        newTable,
        at: `${tablesAt}[${index}]`,
      }),
    );
  }
  private _newTableRefusals({
    tabEntry,
    newTable,
    at,
  }: NewTableUnder): SyncRefusal[] {
    const tab = tabEntry.name;
    const newColumns = NewColumnNames.ofNewTable(newTable, at);
    return [
      ...refusedPaths(tabEntry, newTableTraitPaths(newTable, at)),
      ...newColumns.repeatRefusals(tab),
      ...IdColumnRefuser.newTableRefusals(newTable, at),
      ...this._braceRefuser.newTableRefusals({ tab, newTable, at }),
      ...RuleRefuser.ofNewTable({
        tab,
        newTable,
        at,
        newColumns,
        columnNamesByTable: this._columnNamesByTable,
        renamedColumnsByTable: RenamedColumnNames.byTable(this.alterations),
      }).refusals,
      ...ruleTextFormatPaths({
        conditionalFormats: newTable.conditionalFormats,
      }).map((path) => notSendableYet({ ...tabEntry, path: `${at}.${path}` })),
    ];
  }
}

interface NewTableUnder extends Omit<NewTableAt, "tab"> {
  tabEntry: TabTraitEntry;
}

interface NewTablesRefusalsProps {
  tabEntry: TabTraitEntry;
  newTables: WideNewTable[];
  tablesAt: string;
}

function refusedPaths(
  traitEntry: TraitEntry,
  paths: TraitPath[],
): SyncRefusal[] {
  return paths
    .filter(({ level, trait }) => !sendableTraits[level].has(trait))
    .map(({ path }) => notSendableYet({ ...traitEntry, path }));
}

function newTableTraitPaths(
  { columns, conditionalFormats, ...traits }: WideNewTable,
  at: string,
): TraitPath[] {
  return [
    ...traitPathsAt({
      level: "newTable",
      entry: { ...traits, columns },
      prefix: `${at}.`,
    }),
    ...definedKeys(conditionalFormats ?? {}).map((operation) => ({
      level: "newTable" as const,
      trait: `conditionalFormats.${operation}`,
      path: `${at}.conditionalFormats.${operation}`,
    })),
    ...columns.flatMap((column, columnIndex) =>
      traitPathsAt({
        level: "newTableColumn",
        entry: column,
        prefix: `${at}.columns[${columnIndex}].`,
      }),
    ),
  ];
}

interface EntryRefusalsProps<EN extends object> {
  entry: MapEntry;
  mapNames: string[];
  entries: [string, EN][];
  traitRefusals: (name: string, entry: EN) => SyncRefusal[];
}

function entryRefusals<EN extends object>({
  entry,
  mapNames,
  entries,
  traitRefusals,
}: EntryRefusalsProps<EN>): SyncRefusal[] {
  const names = new Set(mapNames);
  return entries.flatMap(([name, traits]) => {
    if (!names.has(name)) return [noSuchTable(entry, name)];
    return traitRefusals(name, traits);
  });
}

function noSuchTable(entry: MapEntry, name: string): SyncRefusal {
  return { kind: "noSuchTable", entry, name };
}

function notSendableYet(props: Omit<NotSendableYet, "kind">): NotSendableYet {
  return { kind: "notSendableYet", ...props };
}

function noSuchBeforeTab(
  props: Omit<NoSuchBeforeTab, "kind">,
): NoSuchBeforeTab {
  return { kind: "noSuchBeforeTab", ...props };
}

function tableTraitRefusals(
  table: string,
  entry: WideTableEntry,
): SyncRefusal[] {
  const traitEntry: TraitEntry = { entry: "tables", name: table };
  return [
    ...refusedPaths(traitEntry, [
      ...traitPaths(entry),
      ...newColumnTraitPaths(entry),
    ]),
    ...ruleTextFormatPaths(entry).map((path) =>
      notSendableYet({ ...traitEntry, path }),
    ),
  ];
}

// The Source's ConditionalFormat holds only the two colours, so a text style has nowhere to go yet.
const ruleTextFormatTraits = ["bold", "italic", "strikethrough"] as const;

function ruleTextFormatPaths(entry: WideTableEntry): string[] {
  return rulesOf(entry).flatMap(({ path: rulePath, rule: { format } }) =>
    ruleTextFormatTraits.flatMap((trait) => {
      if (format[trait] === undefined) return [];
      return [`${rulePath}.format.${trait}`];
    }),
  );
}

function newColumnTraitPaths({ newColumns }: WideTableEntry): TraitPath[] {
  return (newColumns ?? []).flatMap((item, index) => {
    const at = `${newColumnPath(index)}.`;
    return [
      ...traitPathsAt({ level: "newColumnGroup", entry: item, prefix: at }),
      ...item.columns.flatMap((column, columnIndex) =>
        traitPathsAt({
          level: "newColumn",
          entry: column,
          prefix: `${newColumnGroupColumnPath({ index, columnIndex })}.`,
        }),
      ),
    ];
  });
}

// A grant takes its own run, since a column entry needs the column IDs the grant writes; a pairing needs none, and the grant writes the config entry that records it.
function noApiAccessRefusals(
  table: string,
  entry: WideTableEntry,
): SyncRefusal[] {
  const isGrant = entry.hasApiAccess === true;
  const kind = isGrant ? "besideGrant" : "noApiAccess";
  const allowed = new Set([
    "hasApiAccess",
    ...(isGrant ? ["anchorTable"] : []),
  ]);
  return traitPaths(entry)
    .filter(({ path }) => !allowed.has(path))
    .map(({ path }) => ({ kind, table, path }));
}

function traitPaths({
  columns,
  conditionalFormats,
  ...traits
}: WideTableEntry): TraitPath[] {
  return [
    ...definedKeys(traits).map(tableTraitPath),
    // Each rule operation is its own trait, since sync sends some before others.
    ...definedKeys(conditionalFormats ?? {}).map((operation) =>
      tableTraitPath(`conditionalFormats.${operation}`),
    ),
    ...entriesOf(columns).flatMap(([column, columnEntry]) =>
      traitPathsAt({
        level: "column",
        entry: columnEntry,
        prefix: `${column}.`,
      }),
    ),
  ];
}

function tableTraitPath(trait: string): TraitPath {
  return { level: "table", trait, path: trait };
}

// `prefix` is where the entry sits in its alterations, ending in a dot, or "" for a top-level entry.
function traitPathsAt({
  level,
  entry,
  prefix,
}: {
  level: TraitPath["level"];
  entry: object;
  prefix: string;
}): TraitPath[] {
  return definedKeys(entry).map((trait) => ({
    level,
    trait,
    path: `${prefix}${trait}`,
  }));
}

function definedKeys(entry: object): string[] {
  return Object.entries(entry).flatMap(([key, value]) => {
    if (value === undefined) return [];
    return [key];
  });
}

// Alterations alone can still repeat a refusal, so each is listed once.
function withoutRepeats(refusals: SyncRefusal[]): SyncRefusal[] {
  const seen = new Set<string>();
  return refusals.filter((refusal) => {
    const key = JSON.stringify(refusal);
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}
