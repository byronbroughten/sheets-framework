import {
  newTableLines,
  ruleAdditionLines,
  ruleRemovalLines,
  ruleReplacementLines,
} from "./SyncPlanner.ts";
import {
  entriesOf,
  movePath,
  type WideAlterations,
  type WideColumnEntry,
  type WideTableEntry,
} from "./SyncPlanner/wideAlterations.ts";
import type { SyncSubject } from "./syncRunResult.ts";

// The alterations still pending once `landed` went out; the refuser lets only a Table's, a column's or a tab's trait, a `moves` group, a rule removal or replacement, or a created Table or tab through, so any other subject is a bug.
export function remainingAlterations(
  alterations: WideAlterations,
  landed: SyncSubject[],
): WideAlterations {
  const landedKeys = new Set(landed.map(landedTraitKey));
  return Object.fromEntries(
    Object.entries(alterations).flatMap(([key, value]) => {
      if (key === "tables") {
        return keepIfNotEmpty(
          key,
          remainingTables(alterations.tables, landedKeys),
        );
      }
      if (key === "tabs") {
        return keepIfNotEmpty(key, remainingTabs(alterations.tabs, landedKeys));
      }
      if (key === "newTabs") {
        return keepIfNotEmpty(
          key,
          remainingNewTabs(alterations.newTabs, landedKeys),
        );
      }
      return [[key, value]];
    }),
  );
}

function landedTraitKey(subject: SyncSubject): string {
  const { path } = subject;
  if ("tab" in subject && path !== undefined && path !== "") {
    return traitKey(tabKeyPrefix, subject.tab, path);
  }
  if (!("table" in subject) || path === undefined || path === "") {
    throw new Error(
      `A landed subject must be a Table, column or tab trait: ${JSON.stringify(subject)}`,
    );
  }
  const { column } = subject;
  if (column === undefined || column === "") {
    return traitKey(subject.table, path);
  }
  return traitKey(subject.table, column, path);
}

// Marks a tab's key, so a tab and a Table sharing a name can't collide.
const tabKeyPrefix = "tab:";

// A Table's trait is [table, trait]; a column's is [table, column, trait]; a tab's is ["tab:", tab, trait].
function traitKey(...parts: string[]): string {
  return JSON.stringify(parts);
}

function keepIfNotEmpty(key: string, record: object): [string, object][] {
  return Object.keys(record).length === 0 ? [] : [[key, record]];
}

function remainingTabs(
  tabs: WideAlterations["tabs"],
  landedKeys: Set<string>,
): Record<string, object> {
  return remainingEntries({ entries: tabs, landedKeys, prefix: tabKeyPrefix });
}

// A new tab leaves the list only once it and its Tables landed, so one that half-landed stops the next run on its taken title.
function remainingNewTabs(
  newTabs: WideAlterations["newTabs"],
  landedKeys: Set<string>,
): NonNullable<WideAlterations["newTabs"]> {
  return (newTabs ?? []).filter(
    ({ title }) =>
      ![newTableLines.tabPath, newTableLines.tableOnNewTabPath].every((path) =>
        landedKeys.has(traitKey(tabKeyPrefix, title, path)),
      ),
  );
}

function remainingTables(
  tables: WideAlterations["tables"],
  landedKeys: Set<string>,
): Record<string, WideTableEntry> {
  return Object.fromEntries(
    entriesOf(tables).flatMap(([tableName, entry]) =>
      keepIfNotEmpty(
        tableName,
        remainingTableEntry({ tableName, entry, landedKeys }),
      ),
    ),
  );
}

function remainingTableEntry({
  tableName,
  entry,
  landedKeys,
}: {
  tableName: string;
  entry: WideTableEntry;
  landedKeys: Set<string>;
}): WideTableEntry {
  return Object.fromEntries(
    Object.entries(entry).flatMap(([key, value]) => {
      if (key === "columns") {
        return keepIfNotEmpty(
          key,
          remainingColumns({ tableName, columns: entry.columns, landedKeys }),
        );
      }
      // Each group lands on its own, so only the landed ones leave the list.
      if (key === "moves") {
        const remaining = (entry.moves ?? []).filter(
          (_, index) => !landedKeys.has(traitKey(tableName, movePath(index))),
        );
        return remaining.length === 0 ? [] : [[key, remaining]];
      }
      if (key === "conditionalFormats") {
        return keepIfNotEmpty(
          key,
          remainingRuleOperations({
            tableName,
            formats: entry.conditionalFormats,
            landedKeys,
          }),
        );
      }
      return landedKeys.has(traitKey(tableName, key)) ? [] : [[key, value]];
    }),
  );
}

// A removal, replacement or add lands one rule at a time, so only the landed ones leave its list.
function remainingRuleOperations({
  tableName,
  formats,
  landedKeys,
}: {
  tableName: string;
  formats: WideTableEntry["conditionalFormats"];
  landedKeys: Set<string>;
}): NonNullable<WideTableEntry["conditionalFormats"]> {
  const { remove, replace, add, ...others } = formats ?? {};
  const remainingAdd = (add ?? []).filter(
    (_, position) =>
      !landedKeys.has(
        traitKey(tableName, ruleAdditionLines.path({ position })),
      ),
  );
  const remainingRemove = (remove ?? []).filter(
    (handle) =>
      !landedKeys.has(traitKey(tableName, ruleRemovalLines.path({ handle }))),
  );
  const remainingReplace = Object.fromEntries(
    entriesOf(replace).filter(
      ([handle]) =>
        !landedKeys.has(
          traitKey(tableName, ruleReplacementLines.path({ handle })),
        ),
    ),
  );
  return {
    ...others,
    ...(remainingRemove.length === 0 ? {} : { remove: remainingRemove }),
    ...(Object.keys(remainingReplace).length === 0
      ? {}
      : { replace: remainingReplace }),
    ...(remainingAdd.length === 0 ? {} : { add: remainingAdd }),
  };
}

function remainingColumns({
  tableName,
  columns,
  landedKeys,
}: {
  tableName: string;
  columns: WideTableEntry["columns"];
  landedKeys: Set<string>;
}): Record<string, WideColumnEntry> {
  return remainingEntries({ entries: columns, landedKeys, prefix: tableName });
}

// A tab's or a column's entries, each keeping only its traits not landed, keyed under `prefix`.
function remainingEntries({
  entries,
  landedKeys,
  prefix,
}: {
  entries: Record<string, object | undefined> | undefined;
  landedKeys: Set<string>;
  prefix: string;
}): Record<string, object> {
  return Object.fromEntries(
    entriesOf(entries).flatMap(([entryName, entry]) =>
      keepIfNotEmpty(
        entryName,
        Object.fromEntries(
          Object.entries(entry).filter(
            ([trait]) => !landedKeys.has(traitKey(prefix, entryName, trait)),
          ),
        ),
      ),
    ),
  );
}
