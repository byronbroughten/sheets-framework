import { Val } from "@byronbroughten/utils/val";

import { HeldFlushRefusal } from "../00_Source/RawSource/HeldFlushRefusal.ts";
import { PartialTableRefusal } from "../00_Source/RawSource/PartialTableRefusal.ts";
import {
  defaultDropdownStyleReset,
  type DropdownStyleReset,
} from "../00_Source/RawSource/RawSource.ts";
import { RuleFlushRefusal } from "../00_Source/RawSource/RuleFlushRefusal.ts";
import { SnapshotWriteFailure } from "../00_Source/RawSource/SnapshotWriteFailure.ts";
import { actionRowRefusals } from "../01_SpreadsheetSchema/configReaders/actionRowRefusals.ts";
import {
  type ApiAccessChanges,
  apiAccessChanges,
  withApiAccessReadings,
} from "../01_SpreadsheetSchema/configReaders/apiAccessChanges.ts";
import { columnConfigsByName } from "../01_SpreadsheetSchema/configReaders/columnConfigsTypes.ts";
import { installedConfigs } from "../01_SpreadsheetSchema/configReaders/configRegister.ts";
import type {
  ConfigSnapshot,
  ConfigSnapshots,
} from "../01_SpreadsheetSchema/configReaders/configSnapshots.ts";
import {
  didntLandOf,
  groupMovesDidntLand,
  hasLanded,
} from "../01_SpreadsheetSchema/configReaders/didntLand.ts";
import {
  type EnteredDataReads,
  enteredDataReads,
} from "../01_SpreadsheetSchema/configReaders/enteredDataReads.ts";
import {
  type FlushStoppedOutcome,
  heldStoppedOutcome,
  refusedStoppedOutcome,
  snapshotStoppedOutcome,
} from "../01_SpreadsheetSchema/configReaders/flushStoppedOutcome.ts";
import {
  type IdNameMapGeneric,
  tableIdsByName,
} from "../01_SpreadsheetSchema/configReaders/idNameMapTypes.ts";
import type { PendingAlterations } from "../01_SpreadsheetSchema/configReaders/intendedState.ts";
import {
  type DeletedTab,
  OutsideReferences,
} from "../01_SpreadsheetSchema/configReaders/OutsideReferences.ts";
import { remainingAlterations } from "../01_SpreadsheetSchema/configReaders/remainingAlterations.ts";
import { SyncEntryRefuser } from "../01_SpreadsheetSchema/configReaders/SyncEntryRefuser.ts";
import { SyncNameRewriter } from "../01_SpreadsheetSchema/configReaders/SyncNameRewriter.ts";
import {
  columnGroupMoveLines,
  deletedTableOf,
  deletedTabOf,
  isSheetTrait,
  newColumnLines,
  type PlanProps,
  ruleAdditionLines,
  ruleRespanLines,
  SyncPlanner,
  type SyncPlannerResult,
  type TabsByTable,
  type TraitReadings,
} from "../01_SpreadsheetSchema/configReaders/SyncPlanner.ts";
import type {
  ForcedTrait,
  SyncCreatedColumn,
  SyncCreatedTable,
  SyncDuplicateRowIds,
  SyncHeldBackChange,
  SyncNotice,
  SyncOutsideReferencesCheck,
  SyncPlanEffect,
  SyncPlanItem,
  SyncRunFrame,
  SyncRunResult,
  SyncSendLine,
  SyncSubject,
  SyncTabGoneNotice,
  SyncTableGoneNotice,
  SyncTableSubject,
  SyncTypedTraitChange,
} from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import {
  SyncRunResultBuilder,
  type SyncRunSendStop,
} from "../01_SpreadsheetSchema/configReaders/SyncRunResultBuilder.ts";
import { withPairingReadings } from "../01_SpreadsheetSchema/configReaders/tablePairings.ts";
import { typedTraitChanges } from "../01_SpreadsheetSchema/configReaders/typedTraitChanges.ts";
import type { PlannedTrait } from "../01_SpreadsheetSchema/snapshotTraits.ts";
import { tableLayout } from "../01_SpreadsheetSchema/tableLayout.ts";
import {
  SpreadsheetBaseNamed,
  type SpreadsheetNamedProps,
} from "../04_SpreadsheetNamed/ClassBases/SpreadsheetBaseNamed.ts";
import { SpreadsheetNamed } from "../04_SpreadsheetNamed/SpreadsheetNamed.ts";
import {
  ColumnConfigsOperator,
  namesAtTableCreation,
} from "./ColumnConfigsOperator.ts";
import type {
  MintedNewColumn,
  PlannedColumnMove,
} from "./ColumnConfigsOperator/ColumnConfigsLayoutOperator.ts";
import {
  type BatchRuleSends,
  type ColumnChangeRules,
  type CompiledRuleAddition,
  type CompiledRuleReplacement,
  type CompiledRuleRespan,
  type CompiledRuleRewrite,
  ConditionalFormatConfigOperator,
  type IndexedRuleRemoval,
  type ShiftedTable,
} from "./ConditionalFormatConfigOperator.ts";
import {
  alterationsFileSource,
  idNameMapFileSource,
} from "./configFileSource.ts";
import {
  type DuplicateRowIds,
  duplicateRowIdsEntry,
  type IdColumnInsert,
  type MintedIdColumn,
  RowIdsOperator,
} from "./RowIdsOperator.ts";
import { SpreadsheetBaseOperator } from "./SpreadsheetBaseOperator.ts";
import { IdNameMapBuilderOperator } from "./SyncCoordinator/IdNameMapBuilderOperator.ts";
import { TabConfigOperator } from "./TabConfigOperator.ts";
import {
  type MintedNewTable,
  TableConfigsOperator,
} from "./TableConfigsOperator.ts";
import { ValueConfigsOperator } from "./ValueConfigsOperator.ts";

export interface ConfigRegeneration {
  tableConfigs: string;
  tabConfigs: string;
  conditionalFormatConfigs: string;
  retiredIdPrefixes: string;
  columnConfigs: string;
  valueConfigs: string;
  idNameMap: string;
  // Absent unless an alteration landed, so a run that sent nothing leaves alterations.ts untouched.
  alterations?: string;
}

// Pending alterations alone until claims arrive.
export interface SyncIntendedState {
  alterations: PendingAlterations;
}

export interface SyncRunProps {
  // A bare run plans but sends nothing; --send sends.
  isSending: boolean;
  intendedState: SyncIntendedState;
  previousIdNameMap: IdNameMapGeneric;
  frame: SyncRunFrame;
  // Each --force flag of this run alone; never read from a file.
  forcedTraits: ForcedTrait[];
  // Set by the Node half, whose host withholds a dry run's flushes, so an unstopped dry run flushes for the gate to judge.
  isHostWithholding?: boolean;
  // The app's setting, which a column type's plan item names; unset is the default.
  dropdownStyleReset?: DropdownStyleReset;
  // Called just before a send's first flush with the trait records its snapshot holds; a forced trait, which the send leaves to version history, has none.
  onTraitsPlanned?: (traits: PlannedTrait[]) => void;
}

interface Regeneration {
  files: ConfigRegeneration;
  // The configs the files record, beside the ones the run started from.
  configs: ConfigSnapshots;
  changes: SyncTypedTraitChange[];
  notes: string[];
  didntLand: SyncSendLine[];
  createdColumns: SyncCreatedColumn[];
  createdTables: SyncCreatedTable[];
}

// What a plan's flush writes, and the cells read before it so the gate can judge them.
interface AppliedPlan {
  accessChanges: ApiAccessChanges;
  sentTraits: SyncPlannerResult["sentTraits"];
  newColumns: MintedNewColumn[];
  newTables: MintedNewTable[];
  newTabTraits: SyncPlannerResult["newTabTraits"];
  columnMoves: PlannedColumnMove[];
  ruleRemovals: IndexedRuleRemoval[];
  ruleReplacements: CompiledRuleReplacement[];
  ruleAdditions: CompiledRuleAddition[];
  ruleRespans: CompiledRuleRespan[];
  // The column deletes' and inserts' rewrites, on the layout they leave: a moved Table's are sent again in moveRuleRewrites, after its move.
  reshapeRuleRewrites: CompiledRuleRewrite[];
  moveRuleRewrites: CompiledRuleRewrite[];
  idColumnInserts: IdColumnInsert[];
  reads: EnteredDataReads;
}

// An applied plan with the IDs its application minted, ready to flush.
interface FlushedPlan extends AppliedPlan {
  idColumns: MintedIdColumn[];
}

interface AppliedIds {
  idPlan: SyncPlanItem[];
  idColumns: MintedIdColumn[];
}

interface RefetchProps {
  configTraits: TraitReadings;
  plan: SyncPlannerResult;
  sent: SyncSubject[];
  previous: ConfigSnapshot;
  accessChanges: ApiAccessChanges;
  newColumns: MintedNewColumn[];
  newTables: MintedNewTable[];
  ruleRemovals: IndexedRuleRemoval[];
  ruleReplacements: CompiledRuleReplacement[];
  ruleAdditions: CompiledRuleAddition[];
  ruleRespans: CompiledRuleRespan[];
}

interface RegenerationProps {
  notes: string[];
  sent: SyncSubject[];
  previous: ConfigSnapshot;
}

// A flush that stopped the send, and whether the run still writes its files from a refetch.
interface FlushStop {
  outcome: FlushStoppedOutcome;
  shouldWriteFiles: boolean;
}

interface FlushResult {
  stop: FlushStop | undefined;
  notices: SyncNotice[];
}

interface DeletionEffectsProps {
  planned: SyncPlannerResult;
  deletedTables: Set<string>;
  deletedTabs: Set<string>;
  previousIdNameMap: IdNameMapGeneric;
}

// No files on a refused run: the run writes every file or none.
export interface SyncRun {
  result: SyncRunResult;
  files?: ConfigRegeneration;
}

/**
 * Runs sync: refuses what intended state alone can't plan, reads the live
 * Tables and the ID columns, plans the three-way comparison against the
 * previous configs and each new column and Table, stopping on a new column
 * whose header its Table already has, a new Table or tab whose name a live one
 * already gives, or a deletion on a Table whose rows share a row ID. On
 * an unstopped --send it mints each new column's and Table's IDs, sends the
 * plan, any missing column IDs, Fill Row IDs checkboxes, the blank row IDs of
 * every API-access Table and new columns at a Table's end in one flush, then
 * its column deletions and the new columns placed before another in a flush
 * of their own, its moves, then its new tabs and Tables, refetches, then
 * emits every generated config file, the ID-name map and the remaining
 * alterations, or none. Every run that refreshes the
 * ID-name map rewrites the pending entries naming a renamed Table, column or
 * tab, a bare or stopped run included. A bare run sends nothing but still
 * refreshes the configs from its read; on a host that withholds, it then
 * flushes the plan for the host's entered-data gate to judge. Before either
 * flush it reads the cells a deletion or a formula would overwrite, so the
 * gate judges them rather than holding them unread. A send the
 * gate refuses writes no files.
 * Config maintenance is this Operator family, not Raw or Named.
 * docs/generated-data.md
 */
export class SyncCoordinator extends SpreadsheetBaseOperator {
  // Generation's own state, so the sync's refusals judge the live Tables in place of the configs it replaces.
  static init(): SyncCoordinator {
    const props = SpreadsheetBaseNamed.initSpreadsheetNamedProps();
    props.spreadsheetStateIdentified.isRegeneratingConfigs = true;
    return new SyncCoordinator(props);
  }

  constructor(props: SpreadsheetNamedProps) {
    super({
      ...props,
      configSyncState: SpreadsheetBaseOperator.initConfigSyncState(),
    });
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
  get tabConfigOperator(): TabConfigOperator {
    return new TabConfigOperator(this.operatorProps);
  }
  get conditionalFormatConfigOperator(): ConditionalFormatConfigOperator {
    return new ConditionalFormatConfigOperator(this.operatorProps);
  }
  get valueConfigOperator(): ValueConfigsOperator {
    return new ValueConfigsOperator(this.operatorProps);
  }
  get rowIdsOperator(): RowIdsOperator {
    return new RowIdsOperator(this.operatorProps);
  }
  get idNameMapBuilder(): IdNameMapBuilderOperator {
    return new IdNameMapBuilderOperator(this.operatorProps);
  }

  run(props: SyncRunProps): SyncRun {
    const { alterations } = props.intendedState;
    const tabsOfTables = tabsByTable(props.previousIdNameMap);
    const dropdownStyleReset =
      props.dropdownStyleReset ?? defaultDropdownStyleReset;
    const planner = SyncPlanner.init({
      alterations,
      tabsByTable: tabsOfTables,
      forcedTraits: props.forcedTraits,
      dropdownStyleReset,
    });
    const refusals = [
      ...SyncEntryRefuser.init({
        alterations,
        idNameMap: props.previousIdNameMap,
      }).refusals,
      ...planner.refusals,
      ...actionRowRefusals(alterations, columnConfigsByName()),
    ];
    const resultBuilder = SyncRunResultBuilder.init(props);
    if (refusals.length > 0) {
      return { result: resultBuilder.refused(refusals) };
    }
    const accessChanges = apiAccessChanges(
      alterations,
      props.previousIdNameMap,
    );
    this._readLive();
    // The ID-prefix guard runs before the column-ID write it guards.
    this.tableConfigOperator.validateIdPrefixesUnchanged();
    this.rowIdsOperator.fetchIdColumns(accessChanges.grants);
    const duplicateRowIds = partitionedDuplicateRowIds(
      this.rowIdsOperator.duplicateRowIds(accessChanges.grants),
      // The alterations' part alone: a sheet stop joins before the plan's sent traits exist.
      enteredDataReads({
        alterations,
        sentTraits: [],
        idNameMap: props.previousIdNameMap,
      }),
    );
    const checkboxPlan = this.rowIdsOperator.checkboxPlan();
    const plannedIdColumnInserts = this.rowIdsOperator.idColumnInserts({
      ...accessChanges,
      dropdownStyleReset,
    });
    const readings = this._traitReadings();
    const plannedSends = planner.plan({
      ...withPairingReadings(
        withApiAccessReadings({
          readings,
          previousIdNameMap: props.previousIdNameMap,
          liveTableIds: new Set(this.ss.raw.activeTableIds),
        }),
        props.previousIdNameMap,
      ),
      sheetStops: [
        ...this.tableConfigOperator.grantHeadRowStops(accessChanges.grants),
        ...duplicateRowIds.touched,
        ...this.columnConfigOperator.headerTakenStops(planner.newColumns),
        ...this.columnConfigOperator.beforeFirstColumnStops(planner.newColumns),
        ...this.tableConfigOperator.newTableStops(planner.newTables),
        ...this.conditionalFormatConfigOperator.noSuchRuleStops(
          planner.ruleRemovals,
          planner.ruleReplacements,
        ),
        ...this.conditionalFormatConfigOperator.unmodelableReplaceStops(
          planner.ruleReplacements,
        ),
      ],
    });
    const deletedTables = deletionsOf(plannedSends.plan, deletedTableOf);
    const deletedTabs = deletionsOf(plannedSends.plan, deletedTabOf);
    const plannedWithDeletions = this._withDeletionEffects({
      planned: plannedSends,
      deletedTables,
      deletedTabs,
      previousIdNameMap: props.previousIdNameMap,
    });
    // Planned from the live read rather than an alteration, so a stopped run holds none back.
    const shiftedTables = plannedWithDeletions.isStopped
      ? []
      : this.conditionalFormatConfigOperator.heldBackColumnChanges({
          sentTraits: plannedWithDeletions.sentTraits,
          newColumns: plannedWithDeletions.newColumns,
          moves: plannedWithDeletions.columnGroupMoves,
          idColumnInserts: plannedIdColumnInserts,
        });
    const withDeletions = withoutColumnChangesOf(
      plannedWithDeletions,
      shiftedTables,
    );
    const { sent: idColumnInserts, heldBack: heldBackIdColumnInserts } =
      partitionedIdColumnInserts(plannedIdColumnInserts, {
        shiftedTables,
        deletedTables,
      });
    const notices: SyncNotice[] = [
      ...goneNotices({
        tabsGone: this.tabConfigOperator.goneTabNotices(
          props.previousIdNameMap,
        ),
        tablesGone: this.tableConfigOperator.goneTableNotices(
          props.previousIdNameMap,
        ),
        tabsByTable: tabsOfTables,
      }),
      ...this.rowIdsOperator.idFirstNotices(),
      ...this.rowIdsOperator.idColumnGoneNotices(idColumnInserts),
      ...duplicateRowIds.untouched,
      ...this.tableConfigOperator.companionLengthDriftNotices(
        props.previousIdNameMap,
      ),
    ];
    if (deletedTables.size > 0 || deletedTabs.size > 0) {
      notices.push(OutsideReferences.uncheckedNotice);
    }
    const isApplying = props.isSending && !withDeletions.isStopped;
    // An unstopped dry run records the live readings: configTraits carry sends it won't make.
    this.columnConfigOperator.recordCanBeEmpty(
      props.isSending || withDeletions.isStopped
        ? withDeletions.configTraits
        : readings.live,
    );
    const newColumns = this.columnConfigOperator.mintColumnIds(
      withDeletions.newColumns,
    );
    const newTables = this.tableConfigOperator.mintNewTables(
      withDeletions.newTables,
      namesAtTableCreation(withDeletions.sentTraits, withDeletions.newTables),
    );
    const columnChanges = { sentTraits: withDeletions.sentTraits, newColumns };
    // Planned from the live read rather than an alteration, so a stopped run holds none back.
    const plannedRuleChanges = {
      additions: withDeletions.ruleAdditions,
      replacements: withDeletions.ruleReplacements,
    };
    const sentRuleChanges = withDeletions.isStopped
      ? { ...plannedRuleChanges, heldBack: [] }
      : this.conditionalFormatConfigOperator.sentRuleChanges({
          ...plannedRuleChanges,
          columnChanges,
        });
    const heldBackChanges = [
      ...heldBackColumnChangesOf(withDeletions.plan, shiftedTables),
      ...heldBackIdColumnInserts,
      ...sentRuleChanges.heldBack,
    ];
    const isHeldBack = isHeldBackOf(heldBackChanges);
    const sentRuleAdditions = sentRuleChanges.additions;
    const sentRuleReplacements = sentRuleChanges.replacements;
    const columnMoves = this.columnConfigOperator.planColumnMoves({
      sent: withDeletions.sentTraits,
      minted: newColumns,
      groupMoves: withDeletions.columnGroupMoves,
    });
    // Planned from the live read rather than an alteration, so a stopped run plans none.
    const columnChangeRules = withDeletions.isStopped
      ? noColumnChangeRules
      : this.conditionalFormatConfigOperator.columnChangeRules({
          columnChanges,
          moves: columnMoves,
          removals: withDeletions.ruleRemovals,
          replacements: withDeletions.ruleReplacements,
        });
    // In the first flush, so no column delete lands under a rule reading the column: what Sheets does to that rule is unmeasured.
    const ruleRemovals =
      this.conditionalFormatConfigOperator.indexedRuleRemovals([
        ...withDeletions.ruleRemovals,
        ...columnChangeRules.removals.map(({ table, handle }) => ({
          table,
          handle,
        })),
      ]);
    const ruleSends: BatchRuleSends = {
      removals: ruleRemovals,
      additions: sentRuleAdditions,
      dropped: columnChangeRules.dropped,
      columnChanges,
    };
    const ruleReplacements =
      this.conditionalFormatConfigOperator.compiledRuleReplacements({
        ...ruleSends,
        replacements: sentRuleReplacements,
      });
    const ruleAdditions =
      this.conditionalFormatConfigOperator.compiledRuleAdditions({
        additions: sentRuleAdditions,
        removals: ruleRemovals,
        replacements: ruleReplacements,
        columnChanges,
      });
    // Planned from the live read rather than an alteration, so a stopped run plans none.
    const ruleRespans = withDeletions.isStopped
      ? []
      : this.conditionalFormatConfigOperator.compiledRuleRespans({
          ...ruleSends,
          replacements: withDeletions.ruleReplacements,
          moves: columnMoves,
        });
    const moveRuleRewrites =
      this.conditionalFormatConfigOperator.compiledRuleRewrites({
        ...ruleSends,
        rewrites: columnChangeRules.rewrites.filter(
          ({ after }) => after === "move",
        ),
        moves: columnMoves,
      });
    const reshapeRuleRewrites =
      this.conditionalFormatConfigOperator.compiledRuleRewrites({
        ...ruleSends,
        rewrites: this.conditionalFormatConfigOperator.reshapeRewrites(
          columnChangeRules.rewrites,
          columnChanges,
        ),
        moves: [],
      });
    const planned: SyncPlannerResult = {
      ...withDeletions,
      plan: [
        ...withColumnChangeRuleEffects({
          plan: this._withAddedFirstEffects(
            withDeletions.plan.filter(({ subject }) => !isHeldBack(subject)),
            ruleAdditions,
          ),
          rules: columnChangeRules,
          newColumns,
        }),
        ...ruleRespans.map((respan) => ruleRespanLines.planItem(respan)),
      ],
      checks: [...withDeletions.checks, ...columnChangeRules.checks],
    };
    const applied: AppliedPlan = {
      accessChanges,
      sentTraits: planned.sentTraits,
      newColumns,
      newTables,
      newTabTraits: planned.newTabTraits,
      columnMoves,
      ruleRemovals,
      ruleReplacements,
      ruleAdditions,
      ruleRespans,
      reshapeRuleRewrites,
      moveRuleRewrites,
      idColumnInserts,
      reads: enteredDataReads({
        alterations,
        sentTraits: planned.sentTraits,
        idNameMap: props.previousIdNameMap,
      }),
    };
    // Grants join here only on an unstopped send; a dry run applies them after its files are built, so its configs never record a Table with no column IDs.
    // Column IDs only on an unstopped send: one minted by any other run would reach the configs but never the sheet.
    let appliedIds: AppliedIds = { idPlan: [], idColumns: [] };
    if (isApplying) {
      props.onTraitsPlanned?.(
        this.columnConfigOperator.snapshotTraits(planned.sentTraits),
      );
      appliedIds = this._applyPlanFillingIds(applied);
    }
    const { idPlan, idColumns } = appliedIds;
    const notes = this._recordUntypedColumns();
    let refetchedStop: FlushStoppedOutcome | undefined;
    if (isApplying) {
      const { stop: stopped, notices: flushNotices } = this._flushUnlessStopped(
        { ...applied, idColumns },
        props.previousIdNameMap,
      );
      notices.push(...flushNotices);
      // No files: column IDs already recorded would reach the configs but not the sheet.
      if (stopped !== undefined && !stopped.shouldWriteFiles) {
        return {
          result: resultBuilder.flushStopped({
            planned,
            outcome: stopped.outcome,
            rowIds: { plan: [...checkboxPlan, ...idPlan], notices },
          }),
        };
      }
      // A refused rule flush still writes the files, from a refetch that reads what landed before it.
      refetchedStop = stopped?.outcome;
    }
    const [sent, metSubjects] = isApplying
      ? [subjectsOf(planned.plan), subjectsOf(planned.alreadyMet)]
      : [[], []];
    const { tableConfigs, valueConfigs } = installedConfigs();
    const previous: ConfigSnapshot = {
      idNameMap: props.previousIdNameMap,
      tableConfigs,
      columnConfigs: columnConfigsByName(),
      valueConfigs,
    };
    let regeneration: Regeneration;
    // A fresh read, since Raw's state has no reset; only a sent sheet trait, a moved group, a new column, ID column or Table or a removed, replaced, added, re-spanned or rewritten rule changes what it would read.
    if (
      isApplying &&
      (planned.sentTraits.some(isSheetTrait) ||
        planned.columnGroupMoves.length > 0 ||
        applied.newColumns.length > 0 ||
        idColumns.length > 0 ||
        applied.newTables.length > 0 ||
        applied.ruleRemovals.length > 0 ||
        applied.ruleReplacements.length > 0 ||
        applied.ruleAdditions.length > 0 ||
        applied.ruleRespans.length > 0 ||
        applied.reshapeRuleRewrites.length > 0 ||
        applied.moveRuleRewrites.length > 0)
    ) {
      regeneration = SyncCoordinator.init()._refetchedRegeneration({
        configTraits: planned.configTraits,
        plan: planned,
        sent,
        previous,
        accessChanges,
        newColumns: applied.newColumns,
        newTables: applied.newTables,
        ruleRemovals: applied.ruleRemovals,
        ruleReplacements: applied.ruleReplacements,
        ruleAdditions: applied.ruleAdditions,
        ruleRespans: applied.ruleRespans,
      });
    } else {
      regeneration = this._regeneration({ notes, sent, previous });
    }
    const { files, changes, didntLand, createdColumns, createdTables } =
      regeneration;
    // Before a withheld flush queues IDs of its own; a run that sent nothing never refetched, so this read is the one the files came from.
    const rowIdsPlan = [...checkboxPlan];
    if (isApplying) {
      rowIdsPlan.push(...idPlan);
    } else {
      rowIdsPlan.push(
        ...this.rowIdsOperator.fillPlan(),
        ...this.rowIdsOperator.idColumnPlan(idColumnInserts),
      );
    }
    // After the files are strings, so the host's gate judges what a send would write and the configs never see it.
    if (props.isHostWithholding && !props.isSending && !planned.isStopped) {
      // Its filled IDs are already in rowIdsPlan, from fillPlan's read.
      const withheld = this._applyPlanFillingIds(applied);
      notices.push(
        ...this._flushExistingTables({
          ...applied,
          idColumns: withheld.idColumns,
        }),
      );
      this._flushNewTables(applied.newTables);
      this._flushIdColumnTypes(withheld.idColumns);
    }
    const landed = [...sent.filter(hasLanded(didntLand)), ...metSubjects];
    const nameRewriter = SyncNameRewriter.init({
      alterations: remainingAlterations(alterations, landed),
      configs: regeneration.configs,
      sent,
      landed,
    });
    if (landed.length > 0 || nameRewriter.rewrites.length > 0) {
      files.alterations = alterationsFileSource(nameRewriter.alterations);
    }
    let sendStop: SyncRunSendStop | undefined;
    if (refetchedStop !== undefined) {
      sendStop = {
        outcome: refetchedStop,
        unlanded: unlandedRowIds(refetchedStop, rowIdsPlan),
      };
    }
    return {
      result: resultBuilder.ran({
        planned,
        notes: regeneration.notes,
        typedTraitChanges: changes,
        didntLand,
        createdColumns,
        createdTables,
        rowIds: { plan: rowIdsPlan, notices },
        nameRewriter,
        heldBackChanges,
        sendStop,
      }),
      files,
    };
  }

  // A pure planner can't read the rules a deleted Table takes with it, or the formulas outside a deleted Table or tab that read it, so the run fills them in from its live read.
  private _withDeletionEffects({
    planned,
    deletedTables,
    deletedTabs,
    previousIdNameMap,
  }: DeletionEffectsProps): SyncPlannerResult {
    if (deletedTables.size === 0 && deletedTabs.size === 0) return planned;
    const tableIds = tableIdsByName(previousIdNameMap);
    const checks = OutsideReferences.checks({
      deletedTables,
      deletedTabs: [...deletedTabs].map((tab) =>
        this._deletedTabOfMap(previousIdNameMap, tab),
      ),
      formulaColumns: this.columnConfigOperator.formulaColumns(),
    });
    const plan = planned.plan.map((item) => {
      const tab = deletedTabOf(item.subject);
      if (tab !== undefined) {
        return {
          ...item,
          effects: [...item.effects, ...referenceEffects(checks, { tab })],
        };
      }
      const table = deletedTableOf(item.subject);
      if (table === undefined) return item;
      // The entry refuser and the planner already hold the Table to the map and the live sheet.
      const tableId = Val.assert(tableIds.get(table), `Table ID of ${table}`);
      const ruleEffects = this.conditionalFormatConfigOperator.deletionEffects({
        table,
        tableId,
      });
      return {
        ...item,
        effects: [
          ...item.effects,
          ...ruleEffects,
          ...referenceEffects(checks, { table }),
        ],
      };
    });
    return { ...planned, plan, checks: [...planned.checks, ...checks] };
  }
  // The entry refuser and the planner already hold the tab to the map; its Tables' Sheets names come from the live read, the one source holding a Table without API access by its live name.
  private _deletedTabOfMap(
    { tables, tabs }: IdNameMapGeneric,
    tab: string,
  ): DeletedTab {
    const { raw } = this.ss;
    const mapTab = Val.assert(
      Object.values(tabs).find(({ name }) => name === tab),
      `the ID-name map's tab ${tab}`,
    );
    return {
      tab,
      title: mapTab.title,
      tables: mapTab.tableIds.map((tableId) => {
        const tableKey = Val.assert(
          tables[tableId],
          `the ID-name map's Table ${tableId}`,
        ).name;
        // A Table already gone from the sheet has no live name, and no live formula can name it.
        if (!raw.tableIdIsActive(tableId)) {
          return { tableKey, tableName: tableKey };
        }
        return { tableKey, tableName: raw.table(tableId).name };
      }),
    };
  }
  // A pure planner can't read the live rules an add goes in ahead of, so the run fills them in from its live read.
  private _withAddedFirstEffects(
    plan: SyncPlanItem[],
    additions: CompiledRuleAddition[],
  ): SyncPlanItem[] {
    if (additions.length === 0) return plan;
    const effectsByAddition =
      this.conditionalFormatConfigOperator.addedFirstEffects(additions);
    return plan.map((item) => {
      const { subject } = item;
      if (!("table" in subject)) return item;
      const addition = additions.find(
        ({ table, position }) =>
          subject.table === table &&
          subject.path === ruleAdditionLines.path({ position }),
      );
      if (addition === undefined) return item;
      const effects = effectsByAddition.get(addition) ?? [];
      return { ...item, effects: [...item.effects, ...effects] };
    });
  }
  // The untyped-column notes come from the refetch, since a rename changes the headers and Table names they cite.
  private _refetchedRegeneration({
    configTraits,
    plan,
    sent,
    previous,
    accessChanges,
    newColumns,
    newTables,
    ruleRemovals,
    ruleReplacements,
    ruleAdditions,
    ruleRespans,
  }: RefetchProps): Regeneration {
    // Recorded before the read, so its head-row fetch covers granted Tables, created ones among them, and skips revoked ones.
    this.tableConfigOperator.recordApiAccessChanges({
      ...accessChanges,
      grants: [
        ...accessChanges.grants,
        ...newTables.map(({ tableId, table }) => ({ tableId, table })),
      ],
    });
    this._readLive();
    this.columnConfigOperator.recordCanBeEmpty(configTraits);
    const { live } = this._traitReadings();
    const traitsDidntLand = [
      ...didntLandOf({ sentTraits: plan.sentTraits, plan: plan.plan, live }),
      ...groupMovesDidntLand(plan.columnGroupMoves, live),
    ];
    const notes = this._recordUntypedColumns();
    const columns = this.columnConfigOperator.landedColumns(newColumns);
    const tables = this.columnConfigOperator.landedTables(newTables);
    const rulesDidntLand = [
      ...this.conditionalFormatConfigOperator.removalsDidntLand(
        ruleRemovals,
        ruleAdditions,
      ),
      ...this.conditionalFormatConfigOperator.replacementsDidntLand(
        ruleReplacements,
      ),
      ...this.conditionalFormatConfigOperator.additionsDidntLand(ruleAdditions),
      ...this.conditionalFormatConfigOperator.respansDidntLand(ruleRespans),
    ];
    return {
      ...this._regeneration({ notes, sent, previous }),
      didntLand: [
        ...traitsDidntLand,
        ...columns.didntLand,
        ...tables.didntLand,
        ...rulesDidntLand,
      ],
      createdColumns: columns.createdColumns,
      createdTables: tables.createdTables,
    };
  }
  private _regeneration({
    notes,
    sent,
    previous,
  }: RegenerationProps): Regeneration {
    this.valueConfigOperator.fetchAfterColumnConfigSynced();
    const configs: ConfigSnapshots = {
      previous,
      regenerated: {
        idNameMap: this.idNameMapBuilder.idNameMap(),
        tableConfigs: this.tableConfigOperator.newTableConfigs(),
        columnConfigs: this.columnConfigOperator.newColumnConfigs(),
        valueConfigs: this.valueConfigOperator.newValueConfigs(),
      },
    };
    return {
      files: this._configFiles(configs.regenerated.idNameMap),
      configs,
      changes: typedTraitChanges({ ...configs, sent }),
      notes,
      didntLand: [],
      createdColumns: [],
      createdTables: [],
    };
  }
  private _traitReadings(): PlanProps {
    const { previous, live } = this.columnConfigOperator.traitReadings();
    const tabs = this.tabConfigOperator.traitReadings();
    return {
      previous: { ...previous, tabs: tabs.previous },
      live: { ...live, tabs: tabs.live },
    };
  }
  private _readLive(): void {
    this.ss.fetchAllSheetProperties({ shouldIncludeConditionalFormats: true });
    this.tableConfigOperator.validateHeadRowsClear();
    this.tableConfigOperator.validateHeadersInZone();
    this.columnConfigOperator.fetchHeadRows();
  }
  private _applyPlanFillingIds({
    accessChanges,
    sentTraits,
    newColumns,
    ruleRemovals,
    idColumnInserts,
    reads,
  }: AppliedPlan): AppliedIds {
    this._readEnteredData(reads);
    // Indexed by the pre-send read, before any write here can stale the sheet's rule indexes.
    this.conditionalFormatConfigOperator.removeRules(ruleRemovals);
    // Before the access changes, so it sends what the pre-send read planned.
    this.rowIdsOperator.addCheckboxes();
    this._applyApiAccessChanges(accessChanges);
    // After the access changes, so a Table granted in this send has its blank IDs filled; it writes only blank cells, so the entered-data gate holds nothing.
    const filledIds = this.rowIdsOperator.fillBlankIds();
    const idColumns = this.rowIdsOperator.mintIdColumns(idColumnInserts);
    this.columnConfigOperator
      .addMissingColumnIds()
      .appendColumns(newColumns)
      .updateHeaders(sentTraits)
      .updateGroupHeadings(sentTraits)
      .updateColumnTypes(sentTraits)
      .updateFormulas(sentTraits);
    this.tableConfigOperator
      .updateTableNames(sentTraits)
      .deleteTables(sentTraits);
    this.tabConfigOperator.updateTabTraits(sentTraits).deleteTabs(sentTraits);
    return {
      idPlan: [
        ...filledIds,
        ...this.rowIdsOperator.mintedIdColumnPlan(idColumns),
      ],
      idColumns,
    };
  }
  // The cells the host's entered-data gate judges; a Table or tab gone from the sheet has none to read.
  private _readEnteredData({
    tabGids,
    tableIds,
    columns,
  }: EnteredDataReads): void {
    const { raw, identified } = this.ss;
    for (const sheetGid of tabGids) {
      if (raw.gidIsActive(sheetGid)) raw.fetchSheetUsedGrid(sheetGid);
    }
    for (const tableId of tableIds) {
      if (!raw.tableIdIsActive(tableId)) continue;
      const table = raw.table(tableId);
      for (const colIndex of table.fullTableColIndexes) {
        table.column(colIndex).gatherFetchFull();
      }
    }
    for (const { tableId, columnId } of columns) {
      if (!raw.tableIdIsActive(tableId)) continue;
      const table = identified.table(tableId);
      if (!table.columnResolver.hasColumnId(columnId)) continue;
      table.column(columnId).raw.gatherFetchFull();
    }
    identified.fetchAllGathered();
  }
  // The Node host's gate refuses a held flush by throwing, as Google refuses a batch over part of a Table or over a rule's value, and the host stops before a flush whose snapshot file it couldn't write; any other error goes on up.
  private _flushUnlessStopped(
    applied: FlushedPlan,
    previousIdNameMap: IdNameMapGeneric,
  ): FlushResult {
    // Outside the try, so a later flush's stop still reports what the ID columns' landed flush left visible.
    let notices: SyncNotice[] = [];
    let untyped = applied.idColumns;
    try {
      notices = this._flushExistingTables(applied);
      this._flushNewTables(applied.newTables);
      this._refetchIdColumnTables(applied.idColumns);
      this._flushIdColumnTypes(applied.idColumns);
      untyped = [];
      this._flushNewTabTraits(applied.newTabTraits, previousIdNameMap);
      return { stop: undefined, notices };
    } catch (error) {
      const stop = this._flushStopOf(error);
      return { stop, notices: [...notices, ...untypedNotices(stop, untyped)] };
    }
  }
  private _flushStopOf(error: unknown): FlushStop {
    if (error instanceof HeldFlushRefusal) {
      return { outcome: heldStoppedOutcome(error), shouldWriteFiles: false };
    }
    if (error instanceof SnapshotWriteFailure) {
      return {
        outcome: snapshotStoppedOutcome(error),
        shouldWriteFiles: false,
      };
    }
    if (
      error instanceof PartialTableRefusal ||
      error instanceof RuleFlushRefusal
    ) {
      return {
        outcome: refusedStoppedOutcome(
          this.ss.raw.landedFlushCount,
          error.message,
        ),
        shouldWriteFiles: error instanceof RuleFlushRefusal,
      };
    }
    throw error;
  }
  // Column deletes and inserts with the replaced, re-spanned, rewritten and added rules compiled against the layout they leave, then moves with the moved Tables' rewrites, then ID-column inserts, then their fills and hides, each flush alone: every later write is indexed by the layout the one before leaves.
  private _flushExistingTables({
    sentTraits,
    newColumns,
    ruleReplacements,
    ruleAdditions,
    ruleRespans,
    reshapeRuleRewrites,
    moveRuleRewrites,
    columnMoves,
    idColumns,
  }: FlushedPlan): SyncNotice[] {
    this.ss.batchUpdateGSheets();
    this.columnConfigOperator.updateDeletionsAndInserts(sentTraits, newColumns);
    this.conditionalFormatConfigOperator
      .replaceRules([
        ...ruleReplacements,
        ...ruleRespans,
        ...reshapeRuleRewrites,
      ])
      .addRules(ruleAdditions);
    this.ss.batchUpdateGSheets();
    this.columnConfigOperator.moveColumns(columnMoves);
    this.conditionalFormatConfigOperator.replaceRules(moveRuleRewrites);
    this.ss.batchUpdateGSheets();
    // After every rule write, so a neighbour's rules land on the layout they were compiled for and Sheets shifts them with the insert; a Table's own rules shift with it too, and a shifted Table's insert was held back.
    if (idColumns.length === 0) return [];
    this.rowIdsOperator.insertIdColumns(idColumns);
    this.ss.batchUpdateGSheets();
    this.rowIdsOperator.fillIdColumns(idColumns);
    const notices = this.rowIdsOperator.hideIdColumns(idColumns);
    this.ss.batchUpdateGSheets();
    return notices;
  }
  // After the ID columns' inserts, so a new Table is placed on the layout they leave.
  private _flushNewTables(newTables: MintedNewTable[]): void {
    if (newTables.length === 0) return;
    this.tableConfigOperator.createTables(newTables);
    this.ss.batchUpdateGSheets();
  }
  // The type resends each Table's dropdown rules as this send's renames left them; a sheet-properties read leaves the rules out, so the ID columns' Tables take a programmatic-facts read of their head rows, the one read that asks for them.
  private _refetchIdColumnTables(idColumns: MintedIdColumn[]): void {
    if (idColumns.length === 0) return;
    this.ss.fetchAllSheetProperties();
    this.columnConfigOperator.fetchHeadRowsOf(
      idColumns.map(({ tableId }) => tableId),
    );
  }
  // After every flush that writes cells: the gate judges a flush by the last reads, and the only cells the send's refetch before this one reads are the ID columns' Tables' head rows.
  private _flushIdColumnTypes(idColumns: MintedIdColumn[]): void {
    if (idColumns.length === 0) return;
    this.rowIdsOperator.typeIdColumns(idColumns);
    this.ss.batchUpdateGSheets();
  }
  // After every addSheet, so a `before` may name any tab the run created; only on a send, since a refetch can't find a tab a dry run withheld.
  // Raw has no sheet state for a tab before its addSheet lands, so the sheet properties are refetched to reach it.
  private _flushNewTabTraits(
    newTabTraits: SyncPlannerResult["newTabTraits"],
    previousIdNameMap: IdNameMapGeneric,
  ): void {
    if (newTabTraits.length === 0) return;
    this.ss.fetchAllSheetProperties();
    this.tabConfigOperator.updateNewTabTraits(newTabTraits, previousIdNameMap);
    this.ss.batchUpdateGSheets();
  }
  private _applyApiAccessChanges(accessChanges: ApiAccessChanges): void {
    this.tableConfigOperator.recordApiAccessChanges(accessChanges);
    if (accessChanges.grants.length === 0) return;
    this.tableConfigOperator.validateHeadRowsClear();
    this.columnConfigOperator.fetchHeadRowsOf(
      accessChanges.grants.map(({ tableId }) => tableId),
    );
  }
  private _recordUntypedColumns(): string[] {
    const untypedColumnsSummary = this.columnConfigOperator
      .recordUntypedColumns()
      .untypedColumnsSummary();
    if (untypedColumnsSummary === undefined) return [];
    return [untypedColumnsSummary];
  }
  private _configFiles(idNameMap: IdNameMapGeneric): ConfigRegeneration {
    return {
      tableConfigs: this.tableConfigOperator.toFileSource(),
      tabConfigs: this.tabConfigOperator.toFileSource(),
      conditionalFormatConfigs:
        this.conditionalFormatConfigOperator.toFileSource(),
      retiredIdPrefixes: this.tableConfigOperator.retiredIdPrefixesFileSource(),
      columnConfigs: this.columnConfigOperator.toFileSource(),
      valueConfigs: this.valueConfigOperator.toFileSource(),
      idNameMap: idNameMapFileSource(idNameMap),
    };
  }
}

const noColumnChangeRules: ColumnChangeRules = {
  removals: [],
  dropped: [],
  rewrites: [],
  checks: [],
};

interface ColumnChangeRuleEffectsProps {
  plan: SyncPlanItem[];
  rules: ColumnChangeRules;
  newColumns: MintedNewColumn[];
}

function subjectsOf(lines: { subject: SyncSubject }[]): SyncSubject[] {
  return lines.map(({ subject }) => subject);
}

function isHeldBackOf(
  heldBackChanges: SyncHeldBackChange[],
): (subject: SyncSubject) => boolean {
  const keys = new Set(
    heldBackChanges.map(({ subject }) => subjectKey(subject)),
  );
  return (subject) => "table" in subject && keys.has(subjectKey(subject));
}

// By the Table, column and path a plan line and its alterations.ts entry share.
function subjectKey({ table, column, path }: SyncTableSubject): string {
  return JSON.stringify([table, column, path]);
}

// Every new column of a held Table waits, appends too: they share one subject path, so an append's landing would drop the held insert from alterations.ts.
function withoutColumnChangesOf(
  planned: SyncPlannerResult,
  shiftedTables: ShiftedTable[],
): SyncPlannerResult {
  if (shiftedTables.length === 0) return planned;
  const held = new Set(shiftedTables.map(({ table }) => table));
  return {
    ...planned,
    sentTraits: planned.sentTraits.filter(
      (intended) =>
        intended.kind !== "column" ||
        intended.trait !== "isDeleted" ||
        !held.has(intended.table),
    ),
    newColumns: planned.newColumns.filter(({ table }) => !held.has(table)),
    columnGroupMoves: planned.columnGroupMoves.filter(
      ({ table }) => !held.has(table),
    ),
  };
}

// The plan lines of each held Table's column deletes, new columns and moves, one per alterations.ts entry.
function heldBackColumnChangesOf(
  plan: SyncPlanItem[],
  shiftedTables: ShiftedTable[],
): SyncHeldBackChange[] {
  const shiftedByOfTable = new Map(
    shiftedTables.map(({ table, shiftedBy }) => [table, shiftedBy]),
  );
  const heldBack = plan.flatMap(({ subject }): SyncHeldBackChange[] => {
    if (!("table" in subject)) return [];
    const shiftedBy = shiftedByOfTable.get(subject.table);
    if (shiftedBy === undefined || !isColumnChangeSubject(subject)) return [];
    return [{ subject, shiftedBy }];
  });
  return [
    ...new Map(
      heldBack.map((change) => [subjectKey(change.subject), change]),
    ).values(),
  ];
}

function isColumnChangeSubject(subject: SyncTableSubject): boolean {
  return (
    isDeletedColumn(subject) ||
    newColumnLines.isSubject(subject) ||
    columnGroupMoveLines.isSubject(subject)
  );
}

// Each deleted column's item lists the rules going with it; a Table's rewrites go on its first move item when it moves, else its first delete item, else its first insert's, else its first append's.
function withColumnChangeRuleEffects({
  plan,
  rules: { removals, dropped, rewrites },
  newColumns,
}: ColumnChangeRuleEffectsProps): SyncPlanItem[] {
  const rewrittenTables = new Set(rewrites.map(({ table }) => table));
  const movedTables = new Set(
    rewrites.flatMap(({ table, after }) => (after === "move" ? [table] : [])),
  );
  const rewriteItems = new Set(
    [...rewrittenTables].flatMap((table) => {
      const ofTable = plan.filter(
        ({ subject }) => "table" in subject && subject.table === table,
      );
      if (movedTables.has(table)) {
        const move = ofTable.find(({ subject }) =>
          columnGroupMoveLines.isSubject(subject),
        );
        return move === undefined ? [] : [move];
      }
      const ofTableNewColumns = newColumns.filter(
        (newColumn) => newColumn.table === table,
      );
      const rewriteNewColumn =
        ofTableNewColumns.find(({ before }) => before !== undefined) ??
        ofTableNewColumns[0];
      const rewriteNewColumnWhat =
        rewriteNewColumn === undefined
          ? undefined
          : newColumnLines.sendLine(rewriteNewColumn).what;
      const item =
        ofTable.find(({ subject }) => isDeletedColumn(subject)) ??
        ofTable.find(
          ({ subject, what }) =>
            newColumnLines.isSubject(subject) && what === rewriteNewColumnWhat,
        );
      return item === undefined ? [] : [item];
    }),
  );
  return plan.map((item) => {
    const { subject } = item;
    if (!("table" in subject)) return item;
    const effects: SyncPlanEffect[] = [];
    if (isDeletedColumn(subject)) {
      const handles = [...removals, ...dropped].flatMap(
        ({ table, column, handle }) =>
          table === subject.table && column === subject.column ? [handle] : [],
      );
      if (handles.length > 0) effects.push({ kind: "rulesRemoved", handles });
    }
    if (rewriteItems.has(item)) {
      const ofTable = rewrites.filter(({ table }) => table === subject.table);
      effects.push({
        kind: "rulesRewritten",
        table: subject.table,
        count: ofTable.length,
        after: Val.assert(ofTable[0], `rewrites of ${subject.table}`).after,
      });
    }
    if (effects.length === 0) return item;
    return { ...item, effects: [...item.effects, ...effects] };
  });
}

function isDeletedColumn(subject: SyncSubject): boolean {
  return (
    "table" in subject &&
    subject.column !== undefined &&
    subject.path === "isDeleted"
  );
}

// Each Table's tab by name, from the previous map, since nothing is read before the refusals.
function tabsByTable({ tables, tabs }: IdNameMapGeneric): TabsByTable {
  return Object.values(tables).reduce<TabsByTable>(
    (byTable, { name, sheetGid }) => {
      byTable[name] = tabs[String(sheetGid)]?.name;
      return byTable;
    },
    {},
  );
}

interface PartitionedDuplicateRowIds {
  touched: SyncDuplicateRowIds[];
  untouched: SyncDuplicateRowIds[];
}

// A touched Table's duplicates stop the run; an untouched one's are noticed.
function partitionedDuplicateRowIds(
  duplicates: DuplicateRowIds[],
  reads: EnteredDataReads,
): PartitionedDuplicateRowIds {
  const touchedTables = new Set([
    ...reads.tableIds,
    ...reads.columns.map(({ tableId }) => tableId),
  ]);
  const touchedTabs = new Set(reads.tabGids);
  const partitioned: PartitionedDuplicateRowIds = {
    touched: [],
    untouched: [],
  };
  for (const duplicate of duplicates) {
    const { tableId, sheetGid } = duplicate;
    const isTouched = touchedTables.has(tableId) || touchedTabs.has(sheetGid);
    partitioned[isTouched ? "touched" : "untouched"].push(
      duplicateRowIdsEntry(duplicate),
    );
  }
  return partitioned;
}

// Each Table or tab the plan deletes, as deletedOf names it.
function deletionsOf(
  plan: SyncPlanItem[],
  deletedOf: (subject: SyncSubject) => string | undefined,
): Set<string> {
  return new Set(plan.flatMap(({ subject }) => deletedOf(subject) ?? []));
}

interface UnsentTables {
  shiftedTables: ShiftedTable[];
  deletedTables: Set<string>;
}

interface PartitionedIdColumnInserts {
  sent: IdColumnInsert[];
  heldBack: SyncHeldBackChange[];
}

// A held Table's ID insert waits with its other column changes; a deleted Table takes no insert.
function partitionedIdColumnInserts(
  inserts: IdColumnInsert[],
  { shiftedTables, deletedTables }: UnsentTables,
): PartitionedIdColumnInserts {
  const inserted = new Set(inserts.map(({ table }) => table));
  const held = new Set(shiftedTables.map(({ table }) => table));
  return {
    sent: inserts.filter(
      ({ table }) => !held.has(table) && !deletedTables.has(table),
    ),
    heldBack: shiftedTables.flatMap(({ table, shiftedBy }) => {
      if (!inserted.has(table)) return [];
      return [
        { subject: { table, column: tableLayout.idColumnName }, shiftedBy },
      ];
    }),
  };
}

interface GoneNoticesProps {
  tabsGone: SyncTabGoneNotice[];
  tablesGone: SyncTableGoneNotice[];
  tabsByTable: TabsByTable;
}

// Each gone tab's line comes just before its own Tables' lines, then the Tables gone from a live tab.
function goneNotices({
  tabsGone,
  tablesGone,
  tabsByTable,
}: GoneNoticesProps): SyncNotice[] {
  const goneTabs = new Set(tabsGone.map(({ tab }) => tab));
  const fromLiveTabs = tablesGone.filter(({ table }) => {
    const tab = tabsByTable[table];
    return tab === undefined || !goneTabs.has(tab);
  });
  return [
    ...tabsGone.flatMap((tabGone) => [
      tabGone,
      ...tablesGone.filter(({ table }) => tabsByTable[table] === tabGone.tab),
    ]),
    ...fromLiveTabs,
  ];
}

// A stop past the first flush may have landed an ID column's insert, which no later run types.
function untypedNotices(
  { outcome }: FlushStop,
  untyped: MintedIdColumn[],
): SyncNotice[] {
  if (outcome.kind === "stoppedBeforeSending") return [];
  return untyped.map(({ table }) => ({ kind: "idColumnUntyped", table }));
}

// The Row ID sends ride the first flush, so they landed unless the stop came at it.
function unlandedRowIds(
  outcome: FlushStoppedOutcome,
  rowIdsPlan: SyncPlanItem[],
): SyncPlanItem[] {
  if (outcome.kind === "stoppedBeforeSending") return rowIdsPlan;
  return [];
}

// A check's subject is the bare Table or tab its plan line deletes.
function referenceEffects(
  checks: SyncOutsideReferencesCheck[],
  deleted: { table: string } | { tab: string },
): SyncPlanEffect[] {
  const check = checks.find(({ subject }) =>
    "tab" in deleted
      ? "tab" in subject && subject.tab === deleted.tab
      : "table" in subject && subject.table === deleted.table,
  );
  if (check === undefined) return [];
  return [OutsideReferences.effect(check)];
}
