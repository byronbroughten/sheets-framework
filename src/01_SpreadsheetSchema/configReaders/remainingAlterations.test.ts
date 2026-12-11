import { describe, expect, it } from "vitest";

import { remainingAlterations } from "./remainingAlterations.ts";
import type { WideAlterations } from "./SyncPlanner/wideAlterations.ts";

function landedTrait({
  table,
  column,
  path,
}: {
  table: string;
  column: string;
  path: string;
}) {
  return { table, column, path };
}

describe("remainingAlterations", () => {
  it("removes a landed column trait and keeps the rest", () => {
    const alterations: WideAlterations = {
      tables: {
        item: {
          columns: {
            note: { canBeEmpty: false, header: "Note" },
            count: { canBeEmpty: true },
          },
        },
        unit: { columns: { size: { canBeEmpty: false } } },
      },
    };
    expect(
      remainingAlterations(alterations, [
        landedTrait({ table: "item", column: "note", path: "canBeEmpty" }),
        landedTrait({ table: "unit", column: "size", path: "canBeEmpty" }),
      ]),
    ).toEqual({
      tables: {
        item: {
          columns: {
            note: { header: "Note" },
            count: { canBeEmpty: true },
          },
        },
      },
    });
  });

  it("drops emptied columns, Tables and the tables key", () => {
    const alterations: WideAlterations = {
      tables: {
        item: { columns: { note: { canBeEmpty: false } } },
      },
    };
    expect(
      remainingAlterations(alterations, [
        landedTrait({ table: "item", column: "note", path: "canBeEmpty" }),
      ]),
    ).toEqual({});
  });

  it("keeps a Table's other traits when its columns empty", () => {
    const alterations: WideAlterations = {
      tables: {
        item: {
          name: "thing",
          columns: { note: { canBeEmpty: false } },
        },
      },
    };
    expect(
      remainingAlterations(alterations, [
        landedTrait({ table: "item", column: "note", path: "canBeEmpty" }),
      ]),
    ).toEqual({ tables: { item: { name: "thing" } } });
  });

  it("keeps the original key order and other keys", () => {
    const alterations: WideAlterations = {
      tabs: { itemTab: { hidden: true } },
      tables: {
        b: { columns: { y: { canBeEmpty: true }, x: { header: "X" } } },
        a: { name: "aa", columns: { z: { canBeEmpty: true } } },
      },
    };
    const remaining = remainingAlterations(alterations, [
      landedTrait({ table: "b", column: "y", path: "canBeEmpty" }),
    ]);
    expect(Object.keys(remaining)).toEqual(["tabs", "tables"]);
    expect(Object.keys(remaining.tables ?? {})).toEqual(["b", "a"]);
    expect(Object.keys(remaining.tables?.a ?? {})).toEqual(["name", "columns"]);
  });

  it("doesn't mutate its input", () => {
    const alterations: WideAlterations = {
      tables: { item: { columns: { note: { canBeEmpty: false } } } },
    };
    remainingAlterations(alterations, [
      landedTrait({ table: "item", column: "note", path: "canBeEmpty" }),
    ]);
    expect(alterations).toEqual({
      tables: { item: { columns: { note: { canBeEmpty: false } } } },
    });
  });

  it("removes a landed hasApiAccess, and the entry once it is empty", () => {
    const alterations = remainingAlterations(
      {
        tables: {
          item: { hasApiAccess: true },
          log: { hasApiAccess: false, name: "journal" },
        },
      },
      [
        { table: "item", path: "hasApiAccess" },
        { table: "log", path: "hasApiAccess" },
      ],
    );
    expect(alterations).toEqual({ tables: { log: { name: "journal" } } });
  });

  it("removes a landed Table trait, keeping the Table's columns", () => {
    const remaining = remainingAlterations(
      {
        tables: {
          item: { name: "Stock", columns: { note: { header: "Remark" } } },
        },
      },
      [{ table: "item", path: "name" }],
    );
    expect(remaining).toEqual({
      tables: { item: { columns: { note: { header: "Remark" } } } },
    });
  });

  it("throws on a landed subject that isn't a Table, column or tab trait", () => {
    expect(() => remainingAlterations({}, [{ table: "item" }])).toThrow(
      "Table, column or tab trait",
    );
    expect(() => remainingAlterations({}, [{ tab: "itemTab" }])).toThrow(
      "Table, column or tab trait",
    );
  });
});
