import { lazy } from "@byronbroughten/utils/lazy";
import { Obj } from "@byronbroughten/utils/obj";
import { Val } from "@byronbroughten/utils/val";

import {
  type Configs,
  type ConfigSetBase,
  installedConfigs,
} from "./configRegister.ts";
import type { TableConfigsBase, TableConfigStored } from "./makeConfigs.ts";

export type TableConfigs = Configs["tableConfigs"];
export type TableNameSimple = keyof TableConfigs & string;
export function configTableNames(): TableNameSimple[] {
  return Obj.keys(tableConfigs()) as TableNameSimple[];
}
export type TableName<TN extends TableNameSimple = TableNameSimple> = TN;
export interface TableConfig extends TableConfigStored {
  tableKey: string;
}

export function getTableTraitByName<
  TN extends TableNameSimple,
  TK extends keyof TableConfig,
>(tableKey: TN, key: TK): TableConfig[TK] {
  if (key === "tableKey") {
    return tableKey as unknown as TableConfig[TK];
  }
  const config: TableConfigStored = tableConfigs()[tableKey];
  return config[key as keyof TableConfigStored] as TableConfig[TK];
}

export const tableConfigsByTableId = lazy(() =>
  Obj.toKeyedMap({
    obj: tableConfigs(),
    idField: "tableId",
    nameField: "tableKey",
  }),
);

// Undefined for a Table no pairing makes a companion.
export function anchorTableOf(
  tableKey: TableNameSimple,
): TableNameSimple | undefined {
  return anchorTableKeyOf(tableKey) as TableNameSimple | undefined;
}

export function tablesArePaired({
  first,
  second,
}: {
  first: TableNameSimple;
  second: TableNameSimple;
}): boolean {
  return anchorTableOf(first) === second || anchorTableOf(second) === first;
}

// By an arbitrary name, as sync reads the previous configs, where an entry may be absent.
export function anchorTableKeyOf(tableKey: string): string | undefined {
  const anchorTableId = tableConfigsByName()[tableKey]?.anchorTableId;
  if (anchorTableId === undefined) return undefined;
  return tableConfigsByTableId().get(anchorTableId)?.tableKey;
}

// By an arbitrary name, as sync reads the previous configs: the Table's anchor and every companion recording it as theirs.
export function pairedTableKeysOf(tableKey: string): string[] {
  const companions = Object.keys(tableConfigsByName()).filter(
    (other) => anchorTableKeyOf(other) === tableKey,
  );
  const anchorTable = anchorTableKeyOf(tableKey);
  if (anchorTable === undefined) return companions;
  return [anchorTable, ...companions];
}

export function previousAnchorTableIdOf(tableId: string): string | undefined {
  const tableKey = tableConfigsByTableId().get(tableId)?.tableKey;
  if (tableKey === undefined) return undefined;
  return tableConfigsByName()[tableKey]?.anchorTableId;
}

export const tableKeysByGid = lazy(() =>
  configTableNames().reduce((byGid, tableKey) => {
    const sheetGid = getTableTraitByName(tableKey, "sheetGid");
    byGid.set(sheetGid, [...(byGid.get(sheetGid) ?? []), tableKey]);
    return byGid;
  }, new Map<number, TableNameSimple[]>()),
);

export function loneTableKeyOnGid(
  sheetGid: number,
): TableNameSimple | undefined {
  const [tableKey, ...otherKeys] = tableKeysByGid().get(sheetGid) ?? [];
  return otherKeys.length === 0 ? tableKey : undefined;
}

// A sheet may hold several Tables, so a GID names a config only when its sheet records one.
export function loneTableConfigOnGid(
  sheetGid: number,
): TableConfig | undefined {
  const tableKey = loneTableKeyOnGid(sheetGid);
  if (tableKey === undefined) return undefined;
  return tableConfigsByTableId().get(getTableTraitByName(tableKey, "tableId"));
}

export function getTableTraitByGid<TK extends keyof TableConfig>(
  sheetGid: number,
  key: TK,
): TableConfig[TK] {
  return Val.assert(
    loneTableConfigOnGid(sheetGid),
    `The one Table config for sheet gid ${sheetGid}`,
  )[key];
}

// The generated literal read by an arbitrary name, where an entry may be absent.
export function tableConfigsByName(): TableConfigsBase {
  return tableConfigs();
}

// By the previous configs' name, the one an alteration addresses a Table by.
export function previousTableIdOf(tableKey: string): string {
  return Val.assert(
    tableConfigsByName()[tableKey],
    `previous Table ${tableKey}`,
  ).tableId;
}

export function configRetiredIdPrefixes(): readonly string[] {
  const configs: ConfigSetBase = installedConfigs();
  return configs.retiredIdPrefixes ?? [];
}

function tableConfigs(): TableConfigs {
  return installedConfigs().tableConfigs;
}
