import { type SubType } from "@byronbroughten/utils/obj";

import { columnConfigsByName } from "../01_SpreadsheetSchema/configReaders/columnConfigsTypes.ts";
import {
  configTableNames,
  type TableConfigs,
  tableConfigsByName,
} from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import { tableLayout } from "../01_SpreadsheetSchema/tableLayout.ts";

export type SheetNameWithIdColumn = keyof SubType<
  TableConfigs,
  { hasIdColumn: true }
>;

export type SheetNameWithNameColumn = keyof SubType<
  TableConfigs,
  { hasNameColumn: true }
>;

export type SheetNameWithIdAndNameColumn = SheetNameWithIdColumn &
  SheetNameWithNameColumn;

interface TableNameGroups {
  hasIdColumn: SheetNameWithIdColumn[];
}
export type TnGroupName = keyof TableNameGroups;

export type SheetNameByGroup<GN extends TnGroupName> =
  TableNameGroups[GN][number];

export function isInTnGroup<GN extends TnGroupName>(
  groupName: GN,
  sn: string,
): sn is SheetNameByGroup<GN> {
  return tableConfigsByName()[sn]?.[groupName] === true;
}

// A deleted ID column keeps hasIdColumn until sync adds it back, so its column config is checked too.
export function tableNamesWithIdColumn(): SheetNameWithIdColumn[] {
  return configTableNames()
    .filter((tableName) => isInTnGroup("hasIdColumn", tableName))
    .filter(
      (tableName) =>
        columnConfigsByName()[tableName]?.[tableLayout.idColumnName] !==
        undefined,
    );
}
