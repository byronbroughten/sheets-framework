import { lazy } from "@byronbroughten/utils/lazy";
import {
  type FlattenTwoLevels,
  type KeyedMap,
  Obj,
} from "@byronbroughten/utils/obj";
import { Str } from "@byronbroughten/utils/str";
import { Val } from "@byronbroughten/utils/val";

import type {
  CodebaseNameDelimiter,
  NotEmpty,
} from "../../00_Source/CellValues/cellValues.ts";
import { type Configs, installedConfigs } from "./configRegister.ts";
import type {
  ColumnConfigsGeneric,
  ColumnConfigStored,
} from "./makeConfigs.ts";
import { configTableNames, type TableNameSimple } from "./tableConfigsTypes.ts";
import {
  type Value,
  type ValueName,
  type ValueSchema,
} from "./valueSchemas.ts";

export type ColumnConfigs = Configs["columnConfigs"];

// The generated literal read by an arbitrary name, where an entry may be absent.
export function columnConfigsByName(): ColumnConfigsGeneric {
  return columnConfigs();
}

function columnConfigs(): ColumnConfigs {
  return installedConfigs().columnConfigs;
}

// The codebase name the regen gives a column for its header.
export function columnNameOfHeader(header: string): string {
  return Str.sentenceToCamelCase(header);
}

export type ColumnName<TN extends TableNameSimple = TableNameSimple> =
  TN extends TableNameSimple ? keyof ColumnConfigs[TN] : never;

// Distributes over TN; indexing a union of sheets by a union of column names collapses to never.
type ColumnConfigField<
  TN extends TableNameSimple,
  CN extends ColumnName<TN>,
  FK extends keyof ColumnConfigStored,
> = TN extends TableNameSimple
  ? CN extends keyof ColumnConfigs[TN]
    ? ColumnConfigs[TN][CN][FK & keyof ColumnConfigs[TN][CN]]
    : never
  : never;

export type ColumnValueName<
  TN extends TableNameSimple,
  CN extends ColumnName<TN>,
> = ColumnConfigField<TN, CN, "valueName">;

export type ColumnIsFormula<
  TN extends TableNameSimple,
  CN extends ColumnName<TN>,
> = ColumnConfigField<TN, CN, "isFormula">;

export type ColumnCanBeEmpty<
  TN extends TableNameSimple,
  CN extends ColumnName<TN>,
> = ColumnConfigField<TN, CN, "canBeEmpty">;

export type ColumnNameFiltered<
  TN extends TableNameSimple,
  VN extends ValueName = ValueName,
  IF extends boolean = boolean,
> = TN extends TableNameSimple
  ? {
      [CN in ColumnName<TN>]: ColumnValueName<TN, CN> extends VN
        ? ColumnIsFormula<TN, CN> extends IF
          ? CN
          : never
        : never;
    }[ColumnName<TN>] &
      ColumnName<TN>
  : never;

export interface ColumnConfig<
  VN extends ValueName = ValueName,
> extends ColumnConfigStored<VN> {
  columnName: string;
}
export type ColumnConfigAt<
  TN extends TableNameSimple,
  CN extends ColumnName<TN>,
> = ColumnConfig<ColumnValueName<TN, CN>>;

export type ColumnValueSchema<
  TN extends TableNameSimple,
  CN extends ColumnName<TN>,
> = ValueSchema<ColumnValueName<TN, CN>>;

export type ColumnValue<
  TN extends TableNameSimple,
  CN extends ColumnName<TN>,
> = Value<ColumnValueName<TN, CN>>;

// What the column's own Empty value allowed box declares the unmarked read to mean.
export type ColumnValueDeclared<
  TN extends TableNameSimple,
  CN extends ColumnName<TN>,
> =
  ColumnCanBeEmpty<TN, CN> extends true
    ? ColumnValue<TN, CN>
    : NotEmpty<ColumnValue<TN, CN>>;

export type SheetDataValues<
  TN extends TableNameSimple,
  CS extends ColumnName<TN> = ColumnName<TN>,
> = {
  [CN in CS]: ColumnValue<TN, CN>;
};

export type SheetDataValuesNotEmpty<
  TN extends TableNameSimple,
  CS extends ColumnName<TN> = ColumnName<TN>,
> = {
  [CN in CS]: NotEmpty<ColumnValue<TN, CN>>;
};

export type SheetDataValuesDeclared<
  TN extends TableNameSimple,
  CS extends ColumnName<TN> = ColumnName<TN>,
> = {
  [CN in CS]: ColumnValueDeclared<TN, CN>;
};

// Every writable column but the generated id: the bag a complete append must fill.
export type SheetDataValuesAll<TN extends TableNameSimple> = SheetDataValues<
  TN,
  Exclude<ColumnNameFiltered<TN, ValueName, false>, "id">
>;

export function getSheetColumnNames<TN extends TableNameSimple>(
  tableName: TN,
): ColumnName<TN>[] {
  return Obj.keys(columnConfigs()[tableName]) as unknown as ColumnName<TN>[];
}

// columnConfig isn't actually very unique. The only unique
export function getColumnTraitByName<
  TN extends TableNameSimple,
  CN extends ColumnName<TN>,
  TK extends keyof ColumnConfigAt<TN, CN>,
>({
  tableName,
  columnName,
  key,
}: {
  tableName: TN;
  columnName: CN;
  key: TK;
}): ColumnConfigAt<TN, CN>[TK] {
  if (key === "columnName") {
    return columnName as ColumnConfigAt<TN, CN>[TK];
  }
  return (columnConfigs()[tableName][columnName] as ColumnConfigAt<TN, CN>)[
    key
  ];
}

export type TableColumnConfigsById = KeyedMap<
  Record<string, ColumnConfigStored>,
  "columnId",
  "columnName"
>;

type ColumnConfigsByTableAndColId = Map<
  TableNameSimple,
  TableColumnConfigsById
>;
function makeColumnConfigsByTableAndColId(): ColumnConfigsByTableAndColId {
  return configTableNames().reduce((attrs, tableName) => {
    attrs.set(
      tableName,
      Obj.toKeyedMap({
        obj: columnConfigs()[tableName],
        idField: "columnId",
        nameField: "columnName",
      }),
    );
    return attrs;
  }, new Map() as ColumnConfigsByTableAndColId);
}

const columnConfigsByTableAndColId = lazy(makeColumnConfigsByTableAndColId);

export function getColumnTraitById<TK extends keyof ColumnConfig>({
  tableName,
  columnId,
  key,
}: {
  tableName: TableNameSimple;
  columnId: string;
  key: TK;
}): ColumnConfig[TK] {
  const colTraits = Val.assert(
    columnConfigsByTableAndColId().get(tableName)?.get(columnId),
    `column attributes for Table ${tableName}, columnId=${columnId}`,
  );
  return colTraits[key];
}
export function getTableColumnIds(
  tableName: TableNameSimple,
): MapIterator<string> {
  return Val.assert(
    columnConfigsByTableAndColId().get(tableName),
    `column attributes for Table ${tableName}`,
  ).keys();
}

export type MakeColumnFullName<
  TN extends TableNameSimple,
  CN extends ColumnName<TN>,
> = `${TN}${CodebaseNameDelimiter}${CN & string}`;

type ColumnConfigsFlatParts = FlattenTwoLevels<
  ColumnConfigs,
  CodebaseNameDelimiter,
  "tableName",
  "columnName"
>;
// One object, not the intersection of one per Table: every full-name lookup reads it, at a fraction of the cost.
type ColumnConfigsFlat = {
  [FN in keyof ColumnConfigsFlatParts]: ColumnConfigsFlatParts[FN];
};
type ColumnFullNameAll = keyof ColumnConfigsFlat & string;

// Repeats ColumnNameFiltered's test: one shared predicate cost the app ~20k instantiations (type-check-cost.md, #268).
type ColumnFullNameFiltered<VN extends ValueName, IF extends boolean> = keyof {
  [
    FN in ColumnFullNameAll as ColumnConfigsFlat[FN]["valueName"] extends VN
      ? ColumnConfigsFlat[FN]["isFormula"] extends IF
        ? FN
        : never
      : never
  ]: 1;
} &
  string;

// Absolute addressing: one correlated key, so a filtered subset of columns is expressible.
export type ColumnFullName<
  VN extends ValueName = ValueName,
  IF extends boolean = boolean,
> = [ValueName] extends [VN]
  ? [boolean] extends [IF]
    ? ColumnFullNameAll
    : ColumnFullNameFiltered<VN, IF>
  : ColumnFullNameFiltered<VN, IF>;

export type TableNameOf<FN extends ColumnFullName> =
  ColumnConfigsFlat[FN]["tableName"];
export type ColumnNameOf<FN extends ColumnFullName> =
  ColumnConfigsFlat[FN]["columnName"] & ColumnName<TableNameOf<FN>>;
export type ValueNameOf<FN extends ColumnFullName> =
  ColumnConfigsFlat[FN]["valueName"];
export type ValueOf<FN extends ColumnFullName> = Value<ValueNameOf<FN>>;
