import type { TabTable } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import { columnPropertiesRequest } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/operationRequests.ts";
import type { TableColumnPropertiesUpdate } from "../../00_Source/RawSource/RawSource.ts";
import type { ColumnTypeBaseline } from "../../01_SpreadsheetSchema/columnBaseline.ts";
import type { SnapshotTrait } from "../../01_SpreadsheetSchema/snapshotTraits.ts";
import type { CurrentTab } from "./SnapshotColumnRestorer.ts";
import { liveColumnType } from "./SnapshotTraitRestorer.ts";

type GoogleRequest = GoogleAppsScript.Sheets.Schema.Request;

// A restored trait and where its column stands now.
export interface RestoredColumnTrait {
  trait: SnapshotTrait;
  colIndex: number;
}

export interface ColumnTypesWriteProps {
  tab: CurrentTab;
  table: TabTable;
  // The Table's restored traits, its headers included.
  restored: RestoredColumnTrait[];
}

// The Table's full column list, as a partial one replaces the columns it leaves out: each restored type and header swapped in, every other column as it stands; a null type or rule is left out, as the forward send leaves it out.
export function columnTypesWrite({
  tab,
  table,
  restored,
}: ColumnTypesWriteProps): GoogleRequest {
  const { startColumnIndex, endColumnIndex, startRowIndex } = table.range;
  const columns = Array.from(
    { length: endColumnIndex - startColumnIndex },
    (_, columnIndex): TableColumnPropertiesUpdate => {
      const colIndex = startColumnIndex + columnIndex;
      const traits = restored.flatMap((entry) =>
        entry.colIndex === colIndex ? [entry.trait] : [],
      );
      const { type, rule } =
        columnTypeBefore(traits) ?? liveColumnType(table, columnIndex);
      return {
        columnIndex,
        columnName:
          headerBefore(traits) ??
          liveColumnName(table, columnIndex) ??
          String(tab.columns[colIndex]?.[startRowIndex] ?? ""),
        ...(type !== null ? { columnType: type } : {}),
        ...(rule !== null ? { dataValidationRule: rule } : {}),
      };
    },
  );
  return columnPropertiesRequest(table.tableId, columns);
}

function columnTypeBefore(
  traits: SnapshotTrait[],
): ColumnTypeBaseline | undefined {
  for (const trait of traits) {
    if (trait.trait === "columnType") return trait.before;
  }
  return undefined;
}

function headerBefore(traits: SnapshotTrait[]): string | undefined {
  for (const trait of traits) {
    if (trait.trait === "header") return trait.before;
  }
  return undefined;
}

// A recreated column has no live properties, so its name comes from its header cell.
function liveColumnName(
  table: TabTable,
  columnIndex: number,
): string | undefined {
  return table.columnProperties.find(
    (column) => column.columnIndex === columnIndex,
  )?.columnName;
}
