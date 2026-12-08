import type { ColumnConfigsGeneric } from "./makeConfigs.ts";
import {
  entriesOf,
  type WideAlterations,
} from "./SyncPlanner/wideAlterations.ts";
import type { SyncRefusal } from "./syncRunResult.ts";

type ActionRowCellTaken = Extract<SyncRefusal, { kind: "actionRowCellTaken" }>;

interface ActionRowRefusalsProps {
  alterations: WideAlterations;
  // The previous ones, since nothing is read yet.
  columnConfigs: ColumnConfigsGeneric;
}

// Pure, from the previous configs, so a level-2 group heading never replaces an action control: the planner would see the configs and the sheet agree and send over it.
export function actionRowRefusals({
  alterations,
  columnConfigs,
}: ActionRowRefusalsProps): ActionRowCellTaken[] {
  return entriesOf(alterations.tables).flatMap(([table, entry]) =>
    entriesOf(entry.columns).flatMap(([column, columnEntry]) => {
      if (columnEntry.groupHeading2 === undefined) return [];
      const actionRowCell = columnConfigs[table]?.[column]?.actionRowCell;
      if (actionRowCell?.kind !== "checkbox") return [];
      return [
        {
          kind: "actionRowCellTaken" as const,
          table,
          path: `${column}.groupHeading2`,
          column,
        },
      ];
    }),
  );
}
