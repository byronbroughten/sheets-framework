import type { GoogleRequest } from "../../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type { TabTable } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import { columnPropertiesRequest } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/operationRequests.ts";
import type { TableColumnPropertiesUpdate } from "../../00_Source/RawSource/RawSource.ts";
import type { SnapshotTrait } from "../../01_SpreadsheetSchema/snapshotTraits.ts";
import {
  liveColumnAt,
  liveColumnType,
  tableColIndexOf,
} from "./liveTableColumns.ts";
import type { CurrentTab } from "./SnapshotColumnRestorer.ts";

// A restored trait and where its column stands now.
export interface RestoredColumnTrait {
  trait: SnapshotTrait;
  colIndex: number;
}

export interface ColumnPropertiesWriteProps {
  tab: CurrentTab;
  table: TabTable;
  // The Table's restored traits, its headers included.
  restored: RestoredColumnTrait[];
}

export function columnPropertiesWrite(
  props: ColumnPropertiesWriteProps,
): GoogleRequest {
  return columnPropertiesRequest(
    props.table.tableId,
    columnPropertiesUpdates(props),
  );
}

// The Table's full column list, as a partial one replaces the columns it leaves out: each restored type and header swapped in, every other column as it stands; a null type or rule is left out, as the forward send leaves it out.
export function columnPropertiesUpdates({
  tab,
  table,
  restored,
}: ColumnPropertiesWriteProps): TableColumnPropertiesUpdate[] {
  const { range } = table;
  return Array.from(
    { length: range.endColumnIndex - range.startColumnIndex },
    (_, offset): TableColumnPropertiesUpdate => {
      const colIndex = range.startColumnIndex + offset;
      const traits = restored.flatMap((entry) =>
        entry.colIndex === colIndex ? [entry.trait] : [],
      );
      const { type, rule } =
        traitOf(traits, "columnType")?.before ??
        liveColumnType(table, colIndex);
      return {
        columnIndex: tableColIndexOf(range, colIndex),
        // A recreated column has no live properties, so its name comes from its header cell.
        columnName:
          traitOf(traits, "header")?.before ??
          liveColumnAt(table, colIndex)?.columnName ??
          String(tab.columns[colIndex]?.[range.startRowIndex] ?? ""),
        ...(type !== null ? { columnType: type } : {}),
        ...(rule !== null ? { dataValidationRule: rule } : {}),
      };
    },
  );
}

type TraitKind = SnapshotTrait["trait"];
type TraitOf<TK extends TraitKind> = Extract<SnapshotTrait, { trait: TK }>;

function traitOf<TK extends TraitKind>(
  traits: SnapshotTrait[],
  kind: TK,
): TraitOf<TK> | undefined {
  return traits.find((trait): trait is TraitOf<TK> => trait.trait === kind);
}
