import { describe, expect, it, vi } from "vitest";

import { installedConfigs } from "../01_SpreadsheetSchema/configReaders/configRegister.ts";
import type { TableNameSimple } from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import { assertType, type IsExactly } from "../testSupport/typeAssertions.ts";
import {
  isInTnGroup,
  type SheetNameWithIdAndNameColumn,
  type SheetNameWithIdColumn,
  type SheetNameWithNameColumn,
  tableNamesWithIdColumn,
} from "./TableNameGroups.ts";

describe("SheetNameWithIdColumn", () => {
  it("names log, the exclusion checks' exemplar, as a Table", () => {
    assertType<IsExactly<Extract<TableNameSimple, "log">, "log">>(true);
  });

  it("includes a sheet that declares an id column and excludes one that doesn't", () => {
    assertType<IsExactly<Extract<SheetNameWithIdColumn, "item">, "item">>(true);
    assertType<IsExactly<Extract<SheetNameWithIdColumn, "log">, never>>(true);
  });

  it("agrees at runtime with the type it is derived from", () => {
    expect(isInTnGroup("hasIdColumn", "item")).toBe(true);
    expect(isInTnGroup("hasIdColumn", "log")).toBe(false);
  });
});

describe("tableNamesWithIdColumn", () => {
  it("leaves out a Table whose deleted ID column sync hasn't added back", () => {
    const { columnConfigs } = installedConfigs();
    const { id: _id, ...withoutId } = columnConfigs.item;
    expect(tableNamesWithIdColumn()).toContain("item");

    const itemSpy = vi
      .spyOn(columnConfigs, "item", "get")
      .mockReturnValue(withoutId as typeof columnConfigs.item);

    expect(tableNamesWithIdColumn()).not.toContain("item");
    itemSpy.mockRestore();
  });
});

describe("SheetNameWithNameColumn", () => {
  it("includes a sheet whose header row has the Name header and excludes one that doesn't", () => {
    assertType<IsExactly<Extract<SheetNameWithNameColumn, "item">, "item">>(
      true,
    );
    assertType<IsExactly<Extract<SheetNameWithNameColumn, "log">, never>>(true);
  });
});

describe("SheetNameWithIdAndNameColumn", () => {
  it("excludes a sheet with an id column but no name column, and one with neither", () => {
    assertType<
      IsExactly<
        Extract<SheetNameWithIdAndNameColumn, "item" | "valueTypes" | "log">,
        "item"
      >
    >(true);
  });
});
