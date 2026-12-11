import { describe, expect, it } from "vitest";

import type { ColumnTypeBaseline } from "../columnBaseline.ts";
import type { BraceConfigs } from "./BraceFormula.ts";
import type { ColumnConfigStored } from "./makeConfigs.ts";
import { previousTraitTables } from "./previousTraitTables.ts";
import { SyncPlanner, type TraitReadings } from "./SyncPlanner.ts";

function column({
  columnId,
  header,
  columnType,
}: {
  columnId: string;
  header: string;
  columnType?: ColumnTypeBaseline;
}) {
  return {
    columnId,
    header,
    valueName: "string",
    isFormula: false,
    canBeEmpty: true,
    customDefaultValue: null,
    columnType,
  };
}

function table({
  tableId,
  tableName,
  sheetGid,
}: {
  tableId: string;
  tableName: string;
  sheetGid: number;
}) {
  return {
    tableId,
    tableName,
    sheetGid,
    idPrefix: tableId,
    hasIdColumn: true,
    hasNameColumn: false,
  };
}

function rangeDropdown(value: string): ColumnTypeBaseline {
  return {
    type: "DROPDOWN",
    rule: { condition: "ONE_OF_RANGE", values: [value] },
  };
}

const listDropdown: ColumnTypeBaseline = {
  type: "DROPDOWN",
  rule: { condition: "ONE_OF_LIST", values: ["High", "Size[cm]"] },
};

// Keyed by installed Table keys, so an alteration on them type-checks; the item Table's name rule names the log Table's Rent column.
function configsWithNameRule(nameType: ColumnTypeBaseline): BraceConfigs {
  return {
    tableConfigs: {
      log: table({ tableId: "log", tableName: "Unit_list", sheetGid: 1 }),
      item: table({ tableId: "item", tableName: "Items", sheetGid: 2 }),
    },
    columnConfigs: {
      log: { rent: column({ columnId: "c:log:rent", header: "Rent" }) },
      item: {
        name: column({
          columnId: "c:itm:name",
          header: "Name",
          columnType: nameType,
        }),
        priority: column({
          columnId: "c:itm:priority",
          header: "Priority",
          columnType: listDropdown,
        }),
      },
    },
  };
}

function itemColumnTypes(configs: BraceConfigs): Record<string, unknown> {
  const columns = previousTraitTables(configs).item?.columns ?? {};
  return Object.fromEntries(
    Object.entries(columns).map(([columnName, reading]) => [
      columnName,
      reading?.columnType,
    ]),
  );
}

describe("previousTraitTables", () => {
  it("records a list rule and a rule in brace form", () => {
    const braced = rangeDropdown("=${log[rent]}");

    expect(itemColumnTypes(configsWithNameRule(braced))).toEqual({
      name: braced,
      priority: listDropdown,
    });
  });

  it("records no column type for a rule written before rules were braced", () => {
    const oldForm = configsWithNameRule(rangeDropdown("=Unit_list[Rent]"));

    expect(itemColumnTypes(oldForm)).toEqual({
      name: undefined,
      priority: listDropdown,
    });
  });

  it("takes live's rule as the baseline for an old-form rule, so an alteration sends without a conflict", () => {
    const previous: TraitReadings = {
      tables: previousTraitTables(
        configsWithNameRule(rangeDropdown("=Unit_list[Rent]")),
      ),
      tabs: {},
    };
    const live: TraitReadings = {
      tables: {
        ...previous.tables,
        item: {
          traits: {},
          columns: {
            name: {
              header: "Name",
              columnType: rangeDropdown("=${log[rent]}"),
            },
          },
        },
      },
      tabs: {},
    };
    const intended = rangeDropdown("=${log[rent]}*2");

    const result = SyncPlanner.init({
      alterations: {
        tables: { item: { columns: { name: { columnType: intended } } } },
      },
      tabsByTable: {},
      forcedTraits: [],
      dropdownStyleReset: "ask",
    }).plan({ previous, live });

    expect(result.stops).toEqual([]);
    expect(result.plan).toHaveLength(1);
  });
});

describe("previousTraitTables group headings", () => {
  const nameSubject = { table: "item", column: "name" };

  function configsWithHeadings(
    headings: Pick<ColumnConfigStored, "groupHeading1" | "actionRowCell">,
  ): BraceConfigs {
    return {
      tableConfigs: {
        item: table({ tableId: "item", tableName: "Items", sheetGid: 2 }),
      },
      columnConfigs: {
        item: {
          name: {
            ...column({ columnId: "c:itm:name", header: "Name" }),
            ...headings,
          },
        },
      },
    };
  }

  function nameHeadings(configs: BraceConfigs): Record<string, unknown> {
    const reading = previousTraitTables(configs).item?.columns.name;
    return {
      groupHeading1: reading?.groupHeading1,
      groupHeading2: reading?.groupHeading2,
    };
  }

  it("reads each recorded heading, a blank cell as blank and a checkbox by name", () => {
    expect(
      nameHeadings(
        configsWithHeadings({
          groupHeading1: "Counts",
          actionRowCell: { kind: "groupHeading2", text: "Due" },
        }),
      ),
    ).toEqual({ groupHeading1: "Counts", groupHeading2: "Due" });
    expect(
      nameHeadings(
        configsWithHeadings({ groupHeading1: null, actionRowCell: null }),
      ),
    ).toEqual({ groupHeading1: "", groupHeading2: "" });
    expect(
      nameHeadings(
        configsWithHeadings({ actionRowCell: { kind: "checkbox" } }),
      ),
    ).toEqual({ groupHeading1: undefined, groupHeading2: "(checkbox)" });
  });

  it("meets a heading the configs and the sheet already hold, sending nothing for it", () => {
    const previous: TraitReadings = {
      tables: previousTraitTables(
        configsWithHeadings({
          groupHeading1: "Counts",
          actionRowCell: { kind: "groupHeading2", text: "Due" },
        }),
      ),
      tabs: {},
    };

    const result = SyncPlanner.init({
      alterations: {
        tables: {
          item: {
            columns: {
              name: { groupHeading1: "Counts", groupHeading2: "Due" },
            },
          },
        },
      },
      tabsByTable: {},
      forcedTraits: [],
      dropdownStyleReset: "ask",
    }).plan({ previous, live: previous });

    expect(result.plan).toEqual([]);
    expect(result.sentTraits).toEqual([]);
    expect(result.alreadyMet).toEqual([
      {
        subject: { ...nameSubject, path: "groupHeading1" },
        what: "already Counts",
      },
      {
        subject: { ...nameSubject, path: "groupHeading2" },
        what: "already Due",
      },
    ]);
  });
});
