import { Val } from "@byronbroughten/utils/val";

import {
  type ApiAccessChanges,
  apiAccessChanges,
  hasApiAccess,
} from "../apiAccessChanges.ts";
import type { IdNameMapGeneric, IdNameMapTable } from "../idNameMapTypes.ts";
import {
  entriesOf,
  type WideAlterations,
  type WideTableEntry,
} from "../SyncPlanner/wideAlterations.ts";
import type { SyncRefusal } from "../syncRunResult.ts";
import { recordedAnchors } from "../tablePairings.ts";

interface PairingRefuserProps {
  alterations: WideAlterations;
  idNameMap: IdNameMapGeneric;
}

type UnpairableAnchor = Extract<SyncRefusal, { kind: "unpairableAnchor" }>;

// A pairing is recorded on its companion's config, so both Tables must be in the configs after the run, and with no way yet to remove one, a recorded anchor can't leave them.
export class PairingRefuser {
  private alterations: WideAlterations;
  private idNameMap: IdNameMapGeneric;

  constructor(props: PairingRefuserProps) {
    this.alterations = props.alterations;
    this.idNameMap = props.idNameMap;
  }

  get refusals(): SyncRefusal[] {
    return [...this._unpairableRefusals, ...this._anchorLeavingRefusals];
  }

  private get _unpairableRefusals(): SyncRefusal[] {
    const inConfigs = this._inConfigsAfterRun;
    const leaving = this._leavingPaths;
    return this._entries.flatMap(([table, { anchorTable }]) => {
      const companion = this._mapTables.get(table);
      if (anchorTable === undefined || companion === undefined) return [];
      const reason = unpairableReason({
        table,
        anchorTable,
        companion,
        anchor: this._mapTables.get(anchorTable),
        inConfigs,
        isCompanionLeaving: leaving.has(table),
      });
      if (reason === undefined) return [];
      return [
        {
          kind: "unpairableAnchor",
          table,
          path: "anchorTable",
          anchor: anchorTable,
          reason,
        },
      ];
    });
  }
  private get _anchorLeavingRefusals(): SyncRefusal[] {
    const leaving = this._leavingPaths;
    return [...this._keptRecordedAnchors].flatMap(
      ([companion, anchor]): SyncRefusal[] => {
        const path = leaving.get(anchor);
        if (path === undefined) return [];
        return [
          { kind: "anchorLeavesConfigs", table: anchor, path, companion },
        ];
      },
    );
  }
  // Less those this run re-pairs, whose new anchor the unpairable check judges.
  private get _keptRecordedAnchors(): Map<string, string> {
    const anchors = recordedAnchors(this.idNameMap);
    for (const [table, { anchorTable }] of this._entries) {
      if (anchorTable !== undefined) anchors.delete(table);
    }
    return anchors;
  }
  // Each Table this run takes out of the configs, by the path that does it.
  private get _leavingPaths(): Map<string, string> {
    const paths = new Map<string, string>();
    for (const tableId of this._accessChanges.revokedTableIds) {
      const { name } = Val.assert(
        this.idNameMap.tables[tableId],
        `Map Table ${tableId}`,
      );
      paths.set(name, "hasApiAccess");
    }
    for (const [table, { isDeleted }] of this._entries) {
      if (isDeleted === true) paths.set(table, "isDeleted");
    }
    return paths;
  }
  // A Table granted in this run counts, as its grant writes its config entry.
  private get _inConfigsAfterRun(): Set<string> {
    const leaving = this._leavingPaths;
    const names = [
      ...[...this._mapTables.values()]
        .filter(hasApiAccess)
        .map(({ name }) => name),
      ...this._accessChanges.grants.map(({ table }) => table),
    ];
    return new Set(names.filter((name) => !leaving.has(name)));
  }
  private get _accessChanges(): ApiAccessChanges {
    return apiAccessChanges({
      alterations: this.alterations,
      idNameMap: this.idNameMap,
    });
  }
  private get _mapTables(): Map<string, IdNameMapTable> {
    return new Map(
      Object.values(this.idNameMap.tables).map((mapTable) => [
        mapTable.name,
        mapTable,
      ]),
    );
  }
  private get _entries(): [string, WideTableEntry][] {
    return entriesOf(this.alterations.tables);
  }
}

interface UnpairableReasonProps {
  table: string;
  anchorTable: string;
  companion: IdNameMapTable;
  anchor: IdNameMapTable | undefined;
  inConfigs: Set<string>;
  isCompanionLeaving: boolean;
}

function unpairableReason({
  table,
  anchorTable,
  companion,
  anchor,
  inConfigs,
  isCompanionLeaving,
}: UnpairableReasonProps): UnpairableAnchor["reason"] | undefined {
  if (anchorTable === table) return "itself";
  if (isCompanionLeaving) return "companionLeaves";
  if (anchor === undefined || !inConfigs.has(anchorTable)) {
    return "notInConfigs";
  }
  if (anchor.sheetGid !== companion.sheetGid) return "otherTab";
  return undefined;
}
