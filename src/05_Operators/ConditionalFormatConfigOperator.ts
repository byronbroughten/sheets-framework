import { Arr } from "@byronbroughten/utils/arr";
import { Val } from "@byronbroughten/utils/val";

import type { ModelableConditionalFormatRule } from "../00_Source/RawSource/ConditionalFormat.ts";
import { rangesShareCell } from "../00_Source/RawSource/RawSource.ts";
import { SheetIndex } from "../00_Source/RawSource/SheetIndex.ts";
import {
  BraceFormula,
  type RuleLayout,
} from "../01_SpreadsheetSchema/configReaders/BraceFormula.ts";
import { columnConfigsByName } from "../01_SpreadsheetSchema/configReaders/columnConfigsTypes.ts";
import { IntendedRule } from "../01_SpreadsheetSchema/configReaders/IntendedRule.ts";
import {
  type ConditionalFormatConfigsBase,
  makeImportLine,
} from "../01_SpreadsheetSchema/configReaders/makeConfigs.ts";
import {
  type OwnedTableRule,
  RuleRecords,
  type RuleRecordsTab,
  type RuleRecordsTable,
  type TableRuleIndex,
  type TableRuleRecord,
} from "../01_SpreadsheetSchema/configReaders/RuleRecords.ts";
import {
  type IntendedTrait,
  isColumnDeletion,
  type PlannedNewColumn,
  type PlannedRuleAddition,
  type PlannedRuleRemoval,
  type PlannedRuleReplacement,
  type PlannedRuleRespan,
  ruleAdditionLines,
  ruleRemovalLines,
  ruleReplacementLines,
  ruleRespanLines,
} from "../01_SpreadsheetSchema/configReaders/SyncPlanner.ts";
import type { WideRule } from "../01_SpreadsheetSchema/configReaders/SyncPlanner/wideAlterations.ts";
import type {
  SyncCheck,
  SyncHeldBackChange,
  SyncNoSuchRuleStop,
  SyncPlanEffect,
  SyncSendLine,
  SyncUnmodelableRuleStop,
} from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import {
  pairedTableKeysOf,
  tableConfigsByName,
} from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import { anchorTableIdOf } from "../01_SpreadsheetSchema/configReaders/tablePairings.ts";
import type { SheetRaw } from "../02_SpreadsheetRaw/SheetRaw.ts";
import type { TableRaw } from "../02_SpreadsheetRaw/TableRaw.ts";
import { SpreadsheetNamed } from "../04_SpreadsheetNamed/SpreadsheetNamed.ts";
import { ColumnConfigsOperator } from "./ColumnConfigsOperator.ts";
import type {
  MintedNewColumn,
  PlannedColumnMove,
} from "./ColumnConfigsOperator/ColumnConfigsLayoutOperator.ts";
import type { ApiTableColumns } from "./ColumnConfigsOperator/ColumnConfigsOutputOperator.ts";
import { blockMoveOf } from "./ColumnConfigsOperator/TableColumnOrder.ts";
import {
  columnNamesByColumnId,
  oneLinePerLeafFileSource,
  tablesAndTabsFileSource,
} from "./configFileSource.ts";
import type { IdColumnInsert } from "./RowIdsOperator.ts";
import { SpreadsheetBaseOperator } from "./SpreadsheetBaseOperator.ts";
import { TableConfigsOperator } from "./TableConfigsOperator.ts";

// A Table a plan deletes: its codebase name and its ID.
export interface DeletedTable {
  table: string;
  tableId: string;
}

// A removal matched on the pre-send read; `copiesLeft` is how many rules with its shared handle the send leaves on the Table.
export interface IndexedRuleRemoval extends PlannedRuleRemoval, TableRuleIndex {
  tableId: string;
  copiesLeft: number;
}

// A rule written over the one at `index`, already moved past the removals sent before it, and compiled against the planned layout.
export interface IndexedRuleUpdate {
  tableId: string;
  sheetGid: number;
  index: number;
  compiled: ModelableConditionalFormatRule;
}

// A replacement matched on the pre-send read.
export interface CompiledRuleReplacement
  extends PlannedRuleReplacement, IndexedRuleUpdate {}

// A rule ending short of its Table's last body row, stretched down to it.
export interface CompiledRuleRespan
  extends PlannedRuleRespan, IndexedRuleUpdate {}

// A brace rule recompiled on the planned layout after a column insert, delete or move.
export interface CompiledRuleRewrite extends RuleRewrite, IndexedRuleUpdate {}

// The batch's other rule sends and column changes, which a rule update compiles and indexes against.
export interface BatchRuleSends {
  removals: IndexedRuleRemoval[];
  additions: PlannedRuleAddition[];
  dropped: DroppedRule[];
  columnChanges: PlannedColumnChanges;
}

interface SentIndexProps {
  index: number;
  sheetGid: number;
  sends: BatchRuleSends;
  rulesByTable: Map<string, TableRules>;
}

interface IndexedUpdatesProps<RE extends PlannedRuleRemoval> {
  entries: RE[];
  ruleOf: (entry: RE) => WideRule;
  sends: BatchRuleSends;
  moves: PlannedColumnMove[];
}

// The run's column deletes and inserts, which move the layout a rule compiles against.
// Moves stay out of PlannedColumnChanges: replacements, additions and re-spans are sent before the move, so they compile on the layout without it.
export interface PlannedColumnChanges {
  sentTraits: IntendedTrait[];
  newColumns: MintedNewColumn[];
}

// A rule removed with the deleted column it names.
export interface ColumnChangeRemoval extends PlannedRuleRemoval {
  column: string;
}

// A rule wholly over deleted columns, which Sheets drops with them; `index` is its place on the pre-send read.
export interface DroppedRule extends ColumnChangeRemoval {
  sheetGid: number;
  index: number;
}

// A brace rule over a Table a column insert, delete or move reshapes, or a whole-Table rule an append widens; one `after` a move is sent in the move's batch.
export interface RuleRewrite extends PlannedRuleRemoval {
  record: TableRuleRecord;
  after: TableColumnChange["after"];
}

export type HandDrawnRuleCheck = Extract<SyncCheck, { kind: "handDrawnRule" }>;

// What a run's column inserts, deletes and moves leave sync to do with each rule over their Tables.
export interface ColumnChangeRules {
  removals: ColumnChangeRemoval[];
  dropped: DroppedRule[];
  rewrites: RuleRewrite[];
  checks: HandDrawnRuleCheck[];
}

export interface ColumnChangeRulesProps {
  columnChanges: PlannedColumnChanges;
  moves: PlannedColumnMove[];
  removals: PlannedRuleRemoval[];
  replacements: PlannedRuleReplacement[];
}

// What a rule update compiles and indexes against: the replacements', and the re-spans', which leave a replaced rule to its replace.
export interface CompiledRuleUpdatesProps extends BatchRuleSends {
  replacements: PlannedRuleReplacement[];
}

// `moves` names the Tables whose rules a rewrite stretches; a re-span compiles against no move.
export interface CompiledRuleRespansProps extends CompiledRuleUpdatesProps {
  moves: PlannedColumnMove[];
}

export interface CompiledRuleRewritesProps extends BatchRuleSends {
  rewrites: RuleRewrite[];
  moves: PlannedColumnMove[];
}

// The last change a Table's rewrite follows: a move, sent after the deletes, inserts and appends, outranks them.
interface TableColumnChange {
  deletedColumns: string[];
  after: Extract<SyncPlanEffect, { kind: "rulesRewritten" }>["after"];
}

interface NewColumnChangesProps {
  byTable: Map<string, TableColumnChange>;
  newColumns: PlannedColumnSends["newColumns"];
  after: Extract<TableColumnChange["after"], "insert" | "append">;
}

type RuleFate =
  | { kind: "dropped"; dropped: DroppedRule }
  | { kind: "removed"; removal: ColumnChangeRemoval }
  | { kind: "rewritten"; rewrite: RuleRewrite }
  | { kind: "handDrawn"; check: HandDrawnRuleCheck };

interface RuleFateProps {
  table: string;
  rules: TableRules;
  change: TableColumnChange;
  owned: OwnedTableRule;
}

export interface SentRuleChangesProps {
  additions: PlannedRuleAddition[];
  replacements: PlannedRuleReplacement[];
  columnChanges: PlannedColumnChanges;
}

// The adds and replaces this run sends, and those a left neighbour's column change holds back to the next run.
export interface SentRuleChanges {
  additions: PlannedRuleAddition[];
  replacements: PlannedRuleReplacement[];
  heldBack: SyncHeldBackChange[];
}

// The column changes the planner would send, before the run mints IDs or plans moves.
export interface PlannedColumnSends {
  sentTraits: IntendedTrait[];
  newColumns: PlannedNewColumn[];
}

export interface HeldBackColumnChangesProps extends PlannedColumnSends {
  moves: Pick<PlannedColumnMove, "table">[];
  idColumnInserts: Pick<IdColumnInsert, "table">[];
}

// A Table whose own column changes wait for the next run, since `shiftedBy`'s column change shifts it this run.
export interface ShiftedTable {
  table: string;
  shiftedBy: string;
}

// The Tables whose column changes shift a neighbour, and the rule layouts of every Table the check reads.
interface TableShifts {
  shifting: Set<string>;
  rulesByTable: Map<string, TableRules>;
}

interface TableShiftProps {
  rules: TableRules;
  neighbour: TableRules;
}

// An add compiled against the planned layout; `copiesAfter` is how many rules with its shared handle the Table holds once the run's sends land.
export interface CompiledRuleAddition extends PlannedRuleAddition {
  sheetGid: number;
  compiled: ModelableConditionalFormatRule;
  sharedHandle: string;
  copiesAfter: number;
}

export interface CompiledRuleAdditionsProps {
  additions: PlannedRuleAddition[];
  removals: IndexedRuleRemoval[];
  replacements: CompiledRuleReplacement[];
  columnChanges: PlannedColumnChanges;
}

// `moves` only for a rule sent after them, in the move's batch.
interface CompiledOnPlanProps {
  tableKey: string;
  rules: TableRules;
  rule: WideRule;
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

interface NeighbourShiftProps {
  table: RuleRecordsTable;
  tab: RuleRecordsTab;
  columnChanges: PlannedColumnChanges;
}

interface PlannedLayoutOfProps {
  table: string;
  layout: RuleLayout;
  columnChanges: PlannedColumnChanges;
  moves: PlannedColumnMove[];
}

interface CopiesKeptProps {
  table: string;
  sharedHandle: string;
  rules: TableRules;
  plannedTable: RuleRecordsTable;
  removals: IndexedRuleRemoval[];
  replacements: CompiledRuleReplacement[];
}

interface TableRules {
  tableId: string;
  sheetGid: number;
  tab: RuleRecordsTab;
  table: RuleRecordsTable;
  indexes: Map<string, TableRuleIndex>;
}

interface HandleEntry extends PlannedRuleRemoval {
  path: string;
}

// Reads the rules the regen's plain property get brought into Raw, so it costs no round trip of its own.
export class ConditionalFormatConfigOperator extends SpreadsheetBaseOperator {
  static init(): ConditionalFormatConfigOperator {
    return new ConditionalFormatConfigOperator(
      SpreadsheetBaseOperator.initOperatorProps(),
    );
  }

  get ss(): SpreadsheetNamed {
    return new SpreadsheetNamed(this.spreadsheetNamedProps);
  }
  get columnConfigOperator(): ColumnConfigsOperator {
    return new ColumnConfigsOperator(this.operatorProps);
  }
  get tableConfigOperator(): TableConfigsOperator {
    return new TableConfigsOperator(this.operatorProps);
  }

  newConditionalFormatConfigs(): ConditionalFormatConfigsBase {
    const apiTableColumnsByTableId =
      this.columnConfigOperator.apiTableColumnsByTableId();
    const { raw } = this.ss;
    const tabs = raw.activeSheetGids.map((sheetGid) =>
      this._ruleRecordsTab(raw.sheet(sheetGid), apiTableColumnsByTableId),
    );
    return RuleRecords.build(tabs);
  }
  // Named from the previous configs: apiTableColumnsByTableId holds only after the regen, which no longer has the Table.
  deletionEffects({
    table: tableKey,
    tableId,
  }: DeletedTable): SyncPlanEffect[] {
    const columnConfigs = Val.assert(
      columnConfigsByName()[tableKey],
      `previous column configs of ${tableKey}`,
    );
    const { sheet } = this.ss.raw.table(tableId);
    return RuleRecords.deletionEffects({
      tabName: this.schema.titleToName(sheet.title),
      rules: sheet.conditionalFormatRules(),
      table: {
        ...this._ruleRecordsTable(tableId, { tableKey, columnConfigs }),
        pairedLayouts: this._previousPairedLayouts(tableKey, sheet.sheetGid),
      },
    });
  }
  // A handle a person changed since the last sync names no rule now; deleting by a guess could take the wrong one.
  noSuchRuleStops(
    removals: PlannedRuleRemoval[],
    replacements: PlannedRuleReplacement[],
  ): SyncNoSuchRuleStop[] {
    const entries = handleEntries({ removals, replacements });
    const rulesByTable = this._tableRulesByTable(entries);
    return entries.flatMap(({ table, handle, path }): SyncNoSuchRuleStop[] => {
      // A Table a person deleted took its rules with it, so the planner drops the entry.
      const rules = rulesByTable.get(table);
      if (rules === undefined || rules.indexes.has(handle)) return [];
      return [
        { kind: "noSuchRule", table, path, handles: [...rules.indexes.keys()] },
      ];
    });
  }
  // Sync can't write a rule it can't model, so a replace would lose whatever the rule held.
  unmodelableReplaceStops(
    replacements: PlannedRuleReplacement[],
  ): SyncUnmodelableRuleStop[] {
    const rulesByTable = this._tableRulesByTable(replacements);
    return replacements.flatMap((replacement): SyncUnmodelableRuleStop[] => {
      const rule = rulesByTable
        .get(replacement.table)
        ?.indexes.get(replacement.handle);
      if (rule?.kind !== "unmodelable") return [];
      return [
        {
          kind: "unmodelableRule",
          table: replacement.table,
          path: ruleReplacementLines.path(replacement),
          handle: replacement.handle,
        },
      ];
    });
  }
  // Not compiled on a shift sync doesn't compute: the change waits for the next run, whose read has the shifted layout.
  sentRuleChanges({
    additions,
    replacements,
    columnChanges,
  }: SentRuleChangesProps): SentRuleChanges {
    const shifting = shiftingTables(columnChanges);
    if (shifting.size === 0) return { additions, replacements, heldBack: [] };
    const shifts: TableShifts = {
      shifting,
      rulesByTable: this._tableRulesByTable([
        ...additions,
        ...replacements,
        ...[...shifting].map((table) => ({ table })),
      ]),
    };
    return {
      additions: additions.filter(
        ({ table }) => shiftedByOf(table, shifts) === undefined,
      ),
      replacements: replacements.filter(
        ({ table }) => shiftedByOf(table, shifts) === undefined,
      ),
      heldBack: [
        ...additions.flatMap((addition) =>
          heldBackOf(ruleAdditionLines.sendLine(addition), shifts),
        ),
        ...replacements.flatMap((replacement) =>
          heldBackOf(ruleReplacementLines.sendLine(replacement), shifts),
        ),
      ],
    };
  }
  // A rewrite is worked out only from the column changes sent with it, so a shifted Table's column changes wait with its rewrites; left to right, so a held Table shifts no Table to its right.
  heldBackColumnChanges(props: HeldBackColumnChangesProps): ShiftedTable[] {
    // An ID insert counts its Table changed, as a move does, and holds back no neighbour: it flushes after every rule write.
    const changed = columnChangesByTable(props, [
      ...props.moves,
      ...props.idColumnInserts,
    ]);
    const shifting = shiftingTables(props);
    if (changed.size === 0 || shifting.size === 0) return [];
    const rulesByTable = this._tableRulesByTable(
      [...changed.keys(), ...shifting].map((table) => ({ table })),
    );
    const leftToRight = [...changed.keys()]
      .flatMap((table) => {
        const rules = rulesByTable.get(table);
        return rules === undefined ? [] : [{ table, rules }];
      })
      .sort(
        (a, b) =>
          a.rules.table.layout.headerTopLeft.colIndex -
          b.rules.table.layout.headerTopLeft.colIndex,
      );
    return leftToRight.reduce<ShiftedTable[]>((held, { table }) => {
      const heldTables = new Set(held.map((shifted) => shifted.table));
      const shiftedBy = shiftedByOf(table, {
        shifting: new Set(
          [...shifting].filter((other) => !heldTables.has(other)),
        ),
        rulesByTable,
      });
      if (shiftedBy !== undefined) held.push({ table, shiftedBy });
      return held;
    }, []);
  }
  // Compiled before any send, so a bad colour or brace throws with nothing sent; indexed for the flush after the removals', past the adds sent ahead of it.
  compiledRuleReplacements({
    replacements,
    ...sends
  }: CompiledRuleUpdatesProps): CompiledRuleReplacement[] {
    return this._indexedUpdates({
      entries: replacements,
      ruleOf: ({ rule }) => rule,
      sends,
      moves: [],
    });
  }
  // Every rule over a Table ending short of its last body row, as rows typed below the Table leave it; one a pending replace or remove names is left to it, one a column insert, append, delete or move rewrites is stretched by its rewrite, and one on a Table a neighbour's change shifts waits for the next run, as a held-back add does.
  compiledRuleRespans({
    replacements,
    moves,
    ...sends
  }: CompiledRuleRespansProps): CompiledRuleRespan[] {
    const { removals, columnChanges } = sends;
    const rulesByTable = this._tableRulesByTable(this._identifiedTables());
    const reshapedGids = reshapedSheetGids(rulesByTable, columnChanges);
    const changedTables = columnChangesByTable(columnChanges, moves);
    const shifts: TableShifts = {
      shifting: shiftingTables(columnChanges),
      rulesByTable,
    };
    const named = namedRuleKeys([...removals, ...replacements]);
    return [...rulesByTable].flatMap(([table, rules]) => {
      const { tableId, sheetGid, tab } = rules;
      if (reshapedGids.has(sheetGid)) return [];
      if (shiftedByOf(table, shifts) !== undefined) return [];
      const change = changedTables.get(table);
      return RuleRecords.shortRules(tab, rules.table).flatMap(
        ({ handle, index, record, endRowIndex }): CompiledRuleRespan[] => {
          if (named.has(ruleKey({ table, handle }))) return [];
          if (change !== undefined && isRewrittenBy(change, record)) return [];
          const { compiled, plannedTable } = compiledOnPlan({
            tableKey: table,
            rules,
            rule: IntendedRule.ofRecord(record),
            columnChanges,
            moves: [],
          });
          return [
            {
              table,
              handle,
              fromRow: endRowIndex,
              toRow: plannedTable.layout.endRowIndex,
              tableId,
              sheetGid,
              index: this._sentIndex({ index, sheetGid, sends, rulesByTable }),
              compiled,
            },
          ];
        },
      );
    });
  }
  // Every rule over a Table a column insert, delete or move reshapes, and every whole-Table rule over one a column append widens; one a pending replace or remove names is left to it.
  columnChangeRules({
    columnChanges,
    moves,
    removals,
    replacements,
  }: ColumnChangeRulesProps): ColumnChangeRules {
    const changes = columnChangesByTable(columnChanges, moves);
    const rulesByTable = this._tableRulesByTable(
      [...changes.keys()].map((table) => ({ table })),
    );
    const named = namedRuleKeys([...removals, ...replacements]);
    const fates = [...rulesByTable].flatMap(([table, rules]) => {
      const change = Val.assert(
        changes.get(table),
        `column change of ${table}`,
      );
      return RuleRecords.tableRules(rules.tab, rules.table).flatMap(
        (owned): RuleFate[] => {
          if (named.has(ruleKey({ table, handle: owned.handle }))) return [];
          if (!isRewrittenBy(change, owned.record)) return [];
          return [ruleFate({ table, rules, change, owned })];
        },
      );
    });
    return {
      removals: fates.flatMap((fate) =>
        fate.kind === "removed" ? [fate.removal] : [],
      ),
      dropped: fates.flatMap((fate) =>
        fate.kind === "dropped" ? [fate.dropped] : [],
      ),
      rewrites: fates.flatMap((fate) =>
        fate.kind === "rewritten" ? [fate.rewrite] : [],
      ),
      checks: fates.flatMap((fate) =>
        fate.kind === "handDrawn" ? [fate.check] : [],
      ),
    };
  }
  // Compiled before any send, so a bad brace throws with nothing sent; indexed for the flush after the column changes, past the rules they drop, which a move's batch leaves where they were (sheets-behaviour.md, Scratch217K).
  compiledRuleRewrites({
    rewrites,
    moves,
    ...sends
  }: CompiledRuleRewritesProps): CompiledRuleRewrite[] {
    return this._indexedUpdates({
      entries: rewrites,
      ruleOf: ({ record }) => IntendedRule.ofRecord(record),
      sends,
      moves,
    });
  }
  // A moved Table's delete or insert still leaves its rules past the Table, where the move's band insert can't carry them, so those rewrites also go in the first flush; its append moves none, so the move's rewrite alone widens them.
  reshapeRewrites(
    rewrites: RuleRewrite[],
    columnChanges: PlannedColumnChanges,
  ): RuleRewrite[] {
    const reshaped = columnChangesByTable(columnChanges, []);
    return rewrites.filter(({ table, after }) => {
      const reshape = reshaped.get(table)?.after;
      if (reshape === undefined) return false;
      return after !== "move" || reshape !== "append";
    });
  }
  // Compiled before any send, so a bad colour or brace throws with nothing sent.
  compiledRuleAdditions({
    additions,
    removals,
    replacements,
    columnChanges,
  }: CompiledRuleAdditionsProps): CompiledRuleAddition[] {
    const rulesByTable = this._tableRulesByTable(additions);
    const compiledAdditions = additions.map((addition) => {
      const rules = Val.assert(
        rulesByTable.get(addition.table),
        `rules of ${addition.table}`,
      );
      const { compiled, plannedTable } = compiledOnPlan({
        tableKey: addition.table,
        rules,
        rule: addition.rule,
        columnChanges,
        moves: [],
      });
      // Named on the planned layout, as the refetch names it: a column the run deletes would move a read-layout name.
      const sharedHandle = RuleRecords.sharedHandleOf(compiled, plannedTable);
      return {
        ...addition,
        sheetGid: rules.sheetGid,
        compiled,
        sharedHandle,
        copiesKept: copiesKeptOf({
          table: addition.table,
          sharedHandle,
          rules,
          plannedTable,
          removals,
          replacements,
        }),
      };
    });
    return compiledAdditions.map(({ copiesKept, ...compiledAddition }) => ({
      ...compiledAddition,
      copiesAfter:
        copiesKept + addedCopyCount(compiledAdditions, compiledAddition),
    }));
  }
  // Read before any send, so only the rules live before the run count; an add outranks each one sharing a cell with it.
  addedFirstEffects(
    additions: CompiledRuleAddition[],
  ): Map<CompiledRuleAddition, SyncPlanEffect[]> {
    const rulesByTable = this._tableRulesByTable(additions);
    return new Map(
      additions.map((addition) => [
        addition,
        addedFirstEffectsOf(rulesByTable.get(addition.table), addition),
      ]),
    );
  }
  // Each at index 0, last first, so the list's first rule ends first and every rule already there stays below them.
  addRules(additions: CompiledRuleAddition[]): this {
    for (const { sheetGid, compiled } of [...additions].reverse()) {
      this.ss.raw.sheet(sheetGid).addConditionalFormatRuleFirst(compiled);
    }
    return this;
  }
  // By copies on the refetched layout: an add equal to a rule already there gives it a second copy, not a new handle.
  additionsDidntLand(additions: CompiledRuleAddition[]): SyncSendLine[] {
    const rulesByTable = this._tableRulesByTable(additions);
    return additions.flatMap((addition): SyncSendLine[] => {
      if (refetchedCopyCount(rulesByTable, addition) >= addition.copiesAfter) {
        return [];
      }
      const { subject, what } = ruleAdditionLines.sendLine(addition);
      return [{ subject, what: `${what}; Sheets didn't add it` }];
    });
  }
  // Queued for the flush after the removals', so the index skips the stale check the removals' flush set.
  replaceRules(updates: IndexedRuleUpdate[]): this {
    for (const { sheetGid, index, compiled } of updates) {
      this.ss.raw
        .sheet(sheetGid)
        .updateConditionalFormatRuleReindexed(index, compiled);
    }
    return this;
  }
  // By the compiled rule's handle on the refetched layout: compile then read back needn't give the intended rule's text.
  replacementsDidntLand(
    replacements: CompiledRuleReplacement[],
  ): SyncSendLine[] {
    const rulesByTable = this._tableRulesByTable(replacements);
    return replacements.flatMap((replacement): SyncSendLine[] => {
      if (refetchedCopyCount(rulesByTable, replacement) > 0) return [];
      const { subject, what } = ruleReplacementLines.sendLine(replacement);
      return [{ subject, what: `${what}; Sheets kept the old one` }];
    });
  }
  // By handle, which a rule keeps whatever its end row: one still short on the refetch kept its old span.
  respansDidntLand(respans: CompiledRuleRespan[]): SyncSendLine[] {
    const rulesByTable = this._tableRulesByTable(respans);
    return respans.flatMap((respan): SyncSendLine[] => {
      const rules = rulesByTable.get(respan.table);
      if (rules === undefined) return [];
      const isStillShort = RuleRecords.shortRules(rules.tab, rules.table).some(
        ({ handle }) => handle === respan.handle,
      );
      if (!isStillShort) return [];
      const { subject, what } = ruleRespanLines.sendLine(respan);
      return [{ subject, what: `${what}; Sheets kept its old span` }];
    });
  }
  // Indexed on the read the stops were matched on, so every handle names a rule.
  indexedRuleRemovals(removals: PlannedRuleRemoval[]): IndexedRuleRemoval[] {
    const rulesByTable = this._tableRulesByTable(removals);
    return removals.map((removal) => {
      const { tableId, indexes } = Val.assert(
        rulesByTable.get(removal.table),
        `rules of ${removal.table}`,
      );
      const ruleIndex = Val.assert(
        indexes.get(removal.handle),
        `rule ${removal.handle} on ${removal.table}`,
      );
      const { sharedHandle } = ruleIndex;
      const removedCopies = removals.filter(
        (other) =>
          other.table === removal.table &&
          indexes.get(other.handle)?.sharedHandle === sharedHandle,
      ).length;
      return {
        ...removal,
        ...ruleIndex,
        tableId,
        copiesLeft: copyCount(indexes, sharedHandle) - removedCopies,
      };
    });
  }
  removeRules(removals: IndexedRuleRemoval[]): this {
    for (const { tableId, index } of removals) {
      this.ss.raw
        .table(tableId)
        .sheet.removeConditionalFormatRuleByIndex(index);
    }
    return this;
  }
  // By copies, not handle: removing one of two equal rules renames the other to the removed one's handle, and a same-handle add of the run leaves one more.
  removalsDidntLand(
    removals: IndexedRuleRemoval[],
    additions: CompiledRuleAddition[],
  ): SyncSendLine[] {
    const rulesByTable = this._tableRulesByTable(removals);
    return removals.flatMap((removal): SyncSendLine[] => {
      const indexes = rulesByTable.get(removal.table)?.indexes ?? new Map();
      const copiesLeft =
        removal.copiesLeft + addedCopyCount(additions, removal);
      if (copyCount(indexes, removal.sharedHandle) <= copiesLeft) {
        return [];
      }
      const { subject, what } = ruleRemovalLines.sendLine(removal);
      return [{ subject, what: `${what}; Sheets kept it` }];
    });
  }
  toFileSource(): string {
    return [
      makeImportLine(["makeConditionalFormatConfigs"]),
      ``,
      `export const conditionalFormatConfigs = makeConditionalFormatConfigs(${tablesAndTabsFileSource(
        this.newConditionalFormatConfigs(),
        oneLinePerLeafFileSource,
      )});`,
      ``,
    ].join("\n");
  }

  private _ruleRecordsTab(
    sheet: SheetRaw,
    apiTableColumnsByTableId: Map<string, ApiTableColumns>,
  ): RuleRecordsTab {
    const tables = sheet.tableIds.flatMap((tableId) => {
      const apiTableColumns = apiTableColumnsByTableId.get(tableId);
      if (apiTableColumns === undefined) return [];
      return [this._ruleRecordsTable(tableId, apiTableColumns)];
    });
    return {
      tabName: this.schema.titleToName(sheet.title),
      sheetGid: sheet.sheetGid,
      tables: this._withPairedLayouts(tables),
      rules: sheet.conditionalFormatRules(),
    };
  }
  // Paired as the regen's table configs record it, so a brace read back names a pairing the configs hold.
  private _withPairedLayouts(tables: RuleRecordsTable[]): RuleRecordsTable[] {
    const { pairings } = this.configSyncState.apiAccessSync;
    return tables.map((table) => {
      const anchorTableId = anchorTableIdOf(table.tableId, pairings);
      const paired = tables.filter(
        (other) =>
          other.tableId === anchorTableId ||
          anchorTableIdOf(other.tableId, pairings) === table.tableId,
      );
      if (paired.length === 0) return table;
      return {
        ...table,
        pairedLayouts: new Map(
          paired.map((other) => [other.tableKey, other.layout]),
        ),
      };
    });
  }
  // Paired and keyed as the previous configs record it, as the deleted Table's own rule records were; the paired Table's columns are the regen's, since it stays live and may have gained one since.
  private _previousPairedLayouts(
    tableKey: string,
    sheetGid: number,
  ): Map<string, RuleLayout> {
    const apiTableColumnsByTableId =
      this.columnConfigOperator.identifiedApiTableColumnsByTableId();
    return new Map(
      pairedTableKeysOf(tableKey).flatMap(
        (pairedKey): [string, RuleLayout][] => {
          const tableId = tableConfigsByName()[pairedKey]?.tableId;
          if (tableId === undefined) return [];
          if (!this.ss.raw.tableIdIsActive(tableId)) return [];
          if (this.ss.raw.table(tableId).sheetGid !== sheetGid) return [];
          const apiTableColumns = apiTableColumnsByTableId.get(tableId);
          if (apiTableColumns === undefined) return [];
          const { layout } = this._ruleRecordsTable(tableId, {
            tableKey: pairedKey,
            columnConfigs: apiTableColumns.columnConfigs,
          });
          return [[pairedKey, layout]];
        },
      ),
    );
  }
  private _ruleRecordsTable(
    tableId: string,
    { tableKey, columnConfigs }: ApiTableColumns,
  ): RuleRecordsTable {
    const table = this.ss.raw.table(tableId);
    const columnNamesById = columnNamesByColumnId(columnConfigs);
    const columnNamesLeftToRight = table.fullTableColIndexes.map((colIndex) =>
      columnNameAt({ table, colIndex, columnNamesById }),
    );
    return {
      tableKey,
      tableId,
      layout: {
        headerTopLeft: {
          rowIndex: table.startRowIndex,
          colIndex: table.startColumnIndex,
        },
        endRowIndex: table.endRowIndex,
        columnNamesLeftToRight,
      },
    };
  }
  private _indexedUpdates<RE extends PlannedRuleRemoval>({
    entries,
    ruleOf,
    sends,
    moves,
  }: IndexedUpdatesProps<RE>): (RE & IndexedRuleUpdate)[] {
    const rulesByTable = this._tableRulesByTable([
      ...entries,
      ...sends.additions,
    ]);
    return entries.map((entry) => {
      const rules = Val.assert(
        rulesByTable.get(entry.table),
        `rules of ${entry.table}`,
      );
      const { tableId, sheetGid, indexes } = rules;
      const { index } = Val.assert(
        indexes.get(entry.handle),
        `rule ${entry.handle} on ${entry.table}`,
      );
      const { compiled } = compiledOnPlan({
        tableKey: entry.table,
        rules,
        rule: ruleOf(entry),
        columnChanges: sends.columnChanges,
        moves,
      });
      return {
        ...entry,
        tableId,
        sheetGid,
        index: this._sentIndex({ index, sheetGid, sends, rulesByTable }),
        compiled,
      };
    });
  }
  // By the previous configs' name, the one a plan subject and tableIdOf take; _tableRulesByTable skips a Table no longer live, but needs the regen to identify one for its rule layout.
  private _identifiedTables(): Pick<PlannedRuleRemoval, "table">[] {
    const apiTableColumnsByTableId =
      this.columnConfigOperator.identifiedApiTableColumnsByTableId();
    return Object.entries(tableConfigsByName()).flatMap(
      ([table, { tableId }]) => {
        if (!apiTableColumnsByTableId.has(tableId)) return [];
        return [{ table }];
      },
    );
  }
  // The pre-send read's index once the removals' flush lands.
  private _sentIndex({
    index,
    sheetGid,
    sends: { removals, additions, dropped },
    rulesByTable,
  }: SentIndexProps): number {
    const removedAbove = removals.filter(
      (removal) =>
        removal.index < index &&
        this.ss.raw.table(removal.tableId).sheetGid === sheetGid,
    ).length;
    // Sheets drops these with their columns, ahead of the updates in the same batch.
    const droppedAbove = dropped.filter(
      (rule) => rule.index < index && rule.sheetGid === sheetGid,
    ).length;
    // The flusher sends a batch's adds before its updates, and each add goes in at index 0.
    const addedAbove = additions.filter(
      (addition) => rulesByTable.get(addition.table)?.sheetGid === sheetGid,
    ).length;
    return index - removedAbove - droppedAbove + addedAbove;
  }
  // Named as the regen names them, so a handle matches the one the configs record; one tab walk per Table.
  private _tableRulesByTable(
    entries: Pick<PlannedRuleRemoval, "table">[],
  ): Map<string, TableRules> {
    const rulesByTable = new Map<string, TableRules>();
    if (entries.length === 0) return rulesByTable;
    const apiTableColumnsByTableId =
      this.columnConfigOperator.identifiedApiTableColumnsByTableId();
    for (const table of new Set(entries.map((entry) => entry.table))) {
      const tableId = this.tableConfigOperator.tableIdOf(table);
      if (!this.ss.raw.tableIdIsActive(tableId)) continue;
      const tab = this._ruleRecordsTab(
        this.ss.raw.table(tableId).sheet,
        apiTableColumnsByTableId,
      );
      rulesByTable.set(table, {
        tableId,
        sheetGid: tab.sheetGid,
        tab,
        table: Val.assert(
          tab.tables.find((candidate) => candidate.tableId === tableId),
          `rule layout of ${table}`,
        ),
        indexes: RuleRecords.ruleIndexesByHandle(tab, tableId),
      });
    }
    return rulesByTable;
  }
}

function compiledOnPlan({
  tableKey,
  rules,
  rule,
  columnChanges,
  moves,
}: CompiledOnPlanProps): CompiledOnPlan {
  const pairedTables = plannedPairedTablesOf({
    tableKey,
    rules,
    columnChanges,
    moves,
  });
  const plannedTable: RuleRecordsTable = {
    ...rules.table,
    layout: plannedLayoutOf({
      table: tableKey,
      layout: rules.table.layout,
      columnChanges,
      moves,
    }),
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
function plannedPairedTablesOf({
  tableKey,
  rules,
  columnChanges,
  moves,
}: Omit<CompiledOnPlanProps, "rule">): PlannedPairedTable[] {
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
    const layout = plannedLayoutOf({
      table: previousKey,
      layout: other.layout,
      columnChanges,
      moves,
    });
    const shift = neighbourShiftOf({
      table: other,
      tab: rules.tab,
      columnChanges,
    });
    return [
      {
        previousKey,
        readKey: other.tableKey,
        layout: shiftedLayout(layout, shift),
      },
    ];
  });
}

// A neighbour's delete or insert goes into the whole tab, so it moves the Table, which its own column changes leave where it was.
function neighbourShiftOf({
  table,
  tab,
  columnChanges,
}: NeighbourShiftProps): number {
  const previousKeysById = new Map(
    Object.entries(tableConfigsByName()).map(([key, { tableId }]) => [
      tableId,
      key,
    ]),
  );
  return tab.tables.reduce((shift, neighbour) => {
    const previousKey = previousKeysById.get(neighbour.tableId);
    if (previousKey === undefined) return shift;
    const isLeft = isLeftNeighbour({
      neighbourLayout: neighbour.layout,
      layout: table.layout,
    });
    if (!isLeft) return shift;
    const planned = plannedLayoutOf({
      table: previousKey,
      layout: neighbour.layout,
      columnChanges,
      moves: [],
    });
    const widthChange =
      planned.columnNamesLeftToRight.length -
      neighbour.layout.columnNamesLeftToRight.length;
    return shift + widthChange;
  }, 0);
}

function shiftedLayout(layout: RuleLayout, shift: number): RuleLayout {
  if (shift === 0) return layout;
  const { rowIndex, colIndex } = layout.headerTopLeft;
  return {
    ...layout,
    headerTopLeft: { rowIndex, colIndex: SheetIndex.col(colIndex + shift) },
  };
}

function plannedLayoutOf({
  table,
  layout,
  columnChanges: { sentTraits, newColumns },
  moves,
}: PlannedLayoutOfProps): RuleLayout {
  const changed = IntendedRule.plannedLayout({
    layout,
    deletedColumns: deletedColumnsOf(sentTraits, table),
    newColumns: newColumns.filter((newColumn) => newColumn.table === table),
  });
  // Each move's indexes are Table-relative, on the layout the one before leaves.
  const columnNames = moves.reduce(
    (names, move) =>
      move.table === table ? Arr.moveBlock(names, blockMoveOf(move)) : names,
    changed.columnNamesLeftToRight,
  );
  return { ...changed, columnNamesLeftToRight: columnNames };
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

// The tabs where the run deletes a Table, a column or the tab itself: Sheets drops or moves rules there, so a pre-send index could name another rule.
function reshapedSheetGids(
  rulesByTable: Map<string, TableRules>,
  { sentTraits }: PlannedColumnChanges,
): Set<number> {
  const gids = sentTraits.flatMap((intended) => {
    if (intended.trait !== "isDeleted") return [];
    if (intended.kind === "tab") {
      return [...rulesByTable.values()].flatMap(({ tab, sheetGid }) =>
        tab.tabName === intended.tab ? [sheetGid] : [],
      );
    }
    const rules = rulesByTable.get(intended.table);
    return rules === undefined ? [] : [rules.sheetGid];
  });
  return new Set(gids);
}

// An append inserts its column into the tab too, so it shifts a Table to its right; a move's gap insert and vacated delete cancel out there.
function shiftingTables({
  sentTraits,
  newColumns,
}: PlannedColumnSends): Set<string> {
  const deleting = sentTraits.flatMap((intended) =>
    intended.kind === "column" && isColumnDeletion(intended)
      ? [intended.table]
      : [],
  );
  return new Set([...deleting, ...newColumns.map(({ table }) => table)]);
}

// The first Table whose column change shifts `table`'s columns this run.
function shiftedByOf(
  table: string,
  { shifting, rulesByTable }: TableShifts,
): string | undefined {
  const rules = rulesByTable.get(table);
  if (rules === undefined) return undefined;
  return [...shifting].find((other) => {
    const neighbour = rulesByTable.get(other);
    return (
      other !== table &&
      neighbour !== undefined &&
      isShiftedBy({ rules, neighbour })
    );
  });
}

function heldBackOf(
  { subject }: SyncSendLine,
  shifts: TableShifts,
): SyncHeldBackChange[] {
  if (!("table" in subject)) return [];
  const shiftedBy = shiftedByOf(subject.table, shifts);
  if (shiftedBy === undefined) return [];
  return [{ subject, shiftedBy }];
}

// A neighbour to the left on the same tab sharing any of the Table's rows; one sharing only some is refused when its change is gathered.
function isShiftedBy({ rules, neighbour }: TableShiftProps): boolean {
  if (neighbour.sheetGid !== rules.sheetGid) return false;
  return isLeftNeighbour({
    neighbourLayout: neighbour.table.layout,
    layout: rules.table.layout,
  });
}

function isLeftNeighbour({
  neighbourLayout,
  layout,
}: LeftNeighbourProps): boolean {
  return (
    neighbourLayout.headerTopLeft.colIndex < layout.headerTopLeft.colIndex &&
    neighbourLayout.headerTopLeft.rowIndex < layout.endRowIndex &&
    layout.headerTopLeft.rowIndex < neighbourLayout.endRowIndex
  );
}

// An append leaves every rule where it was, so it counts only on a Table no insert or delete reshapes, where it widens the whole-Table rules alone; a move, flushed last, names the change on a Table it touches.
function columnChangesByTable(
  { sentTraits, newColumns }: PlannedColumnSends,
  moves: Pick<PlannedColumnMove, "table">[],
): Map<string, TableColumnChange> {
  const deletes = sentTraits.reduce((byTable, intended) => {
    if (intended.kind !== "column" || !isColumnDeletion(intended)) {
      return byTable;
    }
    const change = byTable.get(intended.table) ?? {
      deletedColumns: [],
      after: "delete",
    };
    change.deletedColumns.push(intended.column);
    byTable.set(intended.table, change);
    return byTable;
  }, new Map<string, TableColumnChange>());
  const inserts = withNewColumnChanges({
    byTable: deletes,
    newColumns,
    after: "insert",
  });
  const appends = withNewColumnChanges({
    byTable: inserts,
    newColumns,
    after: "append",
  });
  return moves.reduce((byTable, { table }) => {
    const deletedColumns = byTable.get(table)?.deletedColumns ?? [];
    byTable.set(table, { deletedColumns, after: "move" });
    return byTable;
  }, appends);
}

// An insert names a `before` and an append doesn't; a Table already changed keeps its change.
function withNewColumnChanges({
  byTable,
  newColumns,
  after,
}: NewColumnChangesProps): Map<string, TableColumnChange> {
  return newColumns.reduce((changed, { table, before }) => {
    const isInsert = before !== undefined;
    if (isInsert !== (after === "insert") || changed.has(table)) return changed;
    changed.set(table, { deletedColumns: [], after });
    return changed;
  }, byTable);
}

// An append moves no rule's ranges, so it leaves every rule but a whole-Table one as it was.
function isRewrittenBy(
  { after }: TableColumnChange,
  record: OwnedTableRule["record"],
): boolean {
  if (after !== "append") return true;
  return record.kind !== "unmodelable" && record.columns === "all";
}

function namedRuleKeys(entries: PlannedRuleRemoval[]): Set<string> {
  return new Set(
    entries.map(({ table, handle }) => ruleKey({ table, handle })),
  );
}

function ruleKey({ table, handle }: { table: string; handle: string }): string {
  return JSON.stringify([table, handle]);
}

// Dropped before removed, since Sheets takes a rule wholly over deleted columns itself, and handDrawn before either reads a record it can't.
function ruleFate({ table, rules, change, owned }: RuleFateProps): RuleFate {
  const { handle, index, rule, record } = owned;
  const { layout } = rules.table;
  const deletedByColIndex = new Map(
    change.deletedColumns.map((column) => [
      layout.headerTopLeft.colIndex +
        layout.columnNamesLeftToRight.indexOf(column),
      column,
    ]),
  );
  const droppedColumn = columnDroppedUnder(rule, deletedByColIndex);
  if (droppedColumn !== undefined) {
    return {
      kind: "dropped",
      dropped: {
        table,
        handle,
        column: droppedColumn,
        sheetGid: rules.sheetGid,
        index,
      },
    };
  }
  if (record.kind === "unmodelable") {
    return {
      kind: "handDrawn",
      check: {
        kind: "handDrawnRule",
        table,
        tab: rules.tab.tabName,
        ...RuleRecords.ruleText(rule),
        handle,
        cause: `couldn't be rewritten, and the ${change.after} may leave it pointing at the wrong column`,
      },
    };
  }
  const namedColumn = recordColumnNames(table, record).find((column) =>
    change.deletedColumns.includes(column),
  );
  if (namedColumn !== undefined) {
    return { kind: "removed", removal: { table, handle, column: namedColumn } };
  }
  return {
    kind: "rewritten",
    rewrite: { table, handle, record, after: change.after },
  };
}

// The deleted column at the rule's first cell, when every range lies inside deleted columns.
function columnDroppedUnder(
  rule: OwnedTableRule["rule"],
  deletedByColIndex: Map<number, string>,
): string | undefined {
  const isDropped = rule.ranges.every(
    ({ startColumnIndex, endColumnIndex }) => {
      if (startColumnIndex === undefined || endColumnIndex === undefined) {
        return false;
      }
      for (
        let colIndex = startColumnIndex;
        colIndex < endColumnIndex;
        colIndex++
      ) {
        if (!deletedByColIndex.has(colIndex)) return false;
      }
      return true;
    },
  );
  if (!isDropped) return undefined;
  const startColumnIndex = Val.assert(
    rule.ranges[0]?.startColumnIndex,
    "first column of a rule's first range",
  );
  return deletedByColIndex.get(startColumnIndex);
}

// The columns a rule covers and the ones its formula reads.
function recordColumnNames(table: string, record: TableRuleRecord): string[] {
  const covered = record.columns === "all" ? [] : record.columns;
  if (record.condition.type !== "CUSTOM_FORMULA") return covered;
  const read = BraceFormula.columnsNamed({
    tableKey: table,
    formula: record.condition.formula,
  }).flatMap(({ tableKey, columnName }) =>
    tableKey === table ? [columnName] : [],
  );
  return [...covered, ...read];
}

// The read's copies, less those the run removes or replaces away, plus the replacements that compile to it.
function copiesKeptOf({
  table,
  sharedHandle,
  rules,
  plannedTable,
  removals,
  replacements,
}: CopiesKeptProps): number {
  const removedCopies = removals.filter(
    (removal) =>
      removal.table === table && removal.sharedHandle === sharedHandle,
  ).length;
  const tableReplacements = replacements.filter(
    (replacement) => replacement.table === table,
  );
  const replacedAway = tableReplacements.filter(
    (replacement) =>
      rules.indexes.get(replacement.handle)?.sharedHandle === sharedHandle,
  ).length;
  const replacedInto = tableReplacements.filter(
    (replacement) =>
      RuleRecords.sharedHandleOf(replacement.compiled, plannedTable) ===
      sharedHandle,
  ).length;
  return (
    copyCount(rules.indexes, sharedHandle) -
    removedCopies -
    replacedAway +
    replacedInto
  );
}

// The run's adds on the rule's Table under its shared handle, named on the planned layout.
function addedCopyCount(
  additions: Pick<CompiledRuleAddition, "table" | "sharedHandle">[],
  { table, sharedHandle }: Pick<CompiledRuleAddition, "table" | "sharedHandle">,
): number {
  return additions.filter(
    (addition) =>
      addition.table === table && addition.sharedHandle === sharedHandle,
  ).length;
}

// Named on the refetched layout; 0 for a Table the refetch no longer has.
function refetchedCopyCount(
  rulesByTable: Map<string, TableRules>,
  { table, compiled }: Pick<CompiledRuleAddition, "table" | "compiled">,
): number {
  const rules = rulesByTable.get(table);
  if (rules === undefined) return 0;
  return copyCount(
    rules.indexes,
    RuleRecords.sharedHandleOf(compiled, rules.table),
  );
}

function addedFirstEffectsOf(
  rules: TableRules | undefined,
  addition: CompiledRuleAddition,
): SyncPlanEffect[] {
  if (rules === undefined) return [];
  const outranks = [...rules.indexes].flatMap(([handle, { index }]) => {
    const rule = Val.assert(rules.tab.rules[index], `rule ${handle}`);
    const isSharingCell = rule.ranges.some((range) =>
      addition.compiled.ranges.some((added) =>
        rangesShareCell({ left: range, right: added }),
      ),
    );
    return isSharingCell ? [handle] : [];
  });
  if (outranks.length === 0) return [];
  return [{ kind: "addedFirst", outranks }];
}

// eslint-disable-next-line style/parameter-shape -- the pair is assignable one way only, yet the removal and replacement types are structurally related, so a call could pass the two lists in the wrong order and compile.
function handleEntries({
  removals,
  replacements,
}: {
  removals: PlannedRuleRemoval[];
  replacements: PlannedRuleReplacement[];
}): HandleEntry[] {
  return [
    ...removals.map(({ table, handle }) => ({
      table,
      handle,
      path: ruleRemovalLines.path({ handle }),
    })),
    ...replacements.map(({ table, handle }) => ({
      table,
      handle,
      path: ruleReplacementLines.path({ handle }),
    })),
  ];
}

function copyCount(
  indexes: Map<string, TableRuleIndex>,
  sharedHandle: string,
): number {
  return [...indexes.values()].filter(
    (rule) => rule.sharedHandle === sharedHandle,
  ).length;
}

interface ColumnNameAtProps {
  table: TableRaw;
  colIndex: number;
  columnNamesById: Map<string, string>;
}

// Undefined for a column with no ID: a run that mints none leaves it out of the configs.
function columnNameAt({
  table,
  colIndex,
  columnNamesById,
}: ColumnNameAtProps): string | undefined {
  const columnId = table.columnResolver.columnIdAt(colIndex);
  if (columnId === "") return undefined;
  return Val.assert(
    columnNamesById.get(columnId),
    `column name at column index ${colIndex} of ${table.name}`,
  );
}
