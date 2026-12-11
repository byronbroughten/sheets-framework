import { describe, expect, it } from "vitest";

import type { ColumnTypeBaseline } from "../columnBaseline.ts";
import type { IdNameMapGeneric } from "./idNameMapTypes.ts";
import {
  SyncEntryRefuser,
  type SyncEntryRefuserProps,
} from "./SyncEntryRefuser.ts";

const idNameMap: IdNameMapGeneric = {
  tables: {
    "t:itm:aaaaaaa": {
      name: "item",
      sheetGid: 1,
      columns: { name: "c:itm:bbbbbbb", count: "c:itm:ccccccc" },
    },
    // A Table with no API access still has its entry in the map.
    "t:log:ddddddd": { name: "log", sheetGid: 2 },
  },
  tabs: {
    "1": { name: "items", title: "Items", tableIds: ["t:itm:aaaaaaa"] },
    "2": { name: "logs", title: "Logs", tableIds: ["t:log:ddddddd"] },
  },
};

function refusals(props: Partial<SyncEntryRefuserProps>) {
  return SyncEntryRefuser.init({
    alterations: {},
    idNameMap,
    ...props,
  }).refusals;
}

describe("SyncEntryRefuser, a Table or tab that no longer exists", () => {
  it("refuses a tables entry the map holds no Table named", () => {
    expect(
      refusals({
        alterations: {
          tables: {
            vendor: { columns: { name: { canBeEmpty: true } } },
          },
        },
      }),
    ).toEqual([{ kind: "noSuchTable", entry: "tables", name: "vendor" }]);
  });

  it("refuses a tabs entry the map holds no tab named", () => {
    expect(
      refusals({ alterations: { tabs: { vendors: { hidden: true } } } }),
    ).toEqual([{ kind: "noSuchTable", entry: "tabs", name: "vendors" }]);
  });

  it("names only the missing Table for an entry with other traits too", () => {
    expect(
      refusals({
        alterations: { tables: { vendor: { name: "supplier" } } },
      }),
    ).toEqual([{ kind: "noSuchTable", entry: "tables", name: "vendor" }]);
  });

  it("refuses each missing entry beside the ones that exist", () => {
    expect(
      refusals({
        alterations: {
          tables: {
            vendor: { isDeleted: true },
            item: { columns: { name: { canBeEmpty: false } } },
          },
          tabs: { gone: {} },
        },
      }),
    ).toEqual([
      { kind: "noSuchTable", entry: "tables", name: "vendor" },
      { kind: "noSuchTable", entry: "tabs", name: "gone" },
    ]);
  });
});

describe("SyncEntryRefuser, a new tab's before", () => {
  function newTabOf({ title, before }: { title: string; before: string }) {
    return {
      title,
      before,
      tables: [{ name: `${title} Log`, columns: [{ header: "Note" }] }],
    };
  }

  it("lets through a before naming a mapped tab or another new tab's title", () => {
    expect(
      refusals({
        alterations: {
          newTabs: [
            newTabOf({ title: "Ledger", before: "items" }),
            newTabOf({ title: "Payments", before: "Ledger" }),
          ],
        },
      }),
    ).toEqual([]);
  });

  it("refuses a before naming neither, by its path and the name", () => {
    expect(
      refusals({
        alterations: {
          newTabs: [
            newTabOf({ title: "Ledger", before: "items" }),
            newTabOf({ title: "Payments", before: "ledger" }),
          ],
        },
      }),
    ).toEqual([
      {
        kind: "noSuchBeforeTab",
        table: "Payments",
        path: "newTabs[1].before",
        before: "ledger",
      },
    ]);
  });
});

describe("SyncEntryRefuser, traits not sendable yet", () => {
  it("lets a Table's name and a column's header and canBeEmpty through", () => {
    expect(
      refusals({
        alterations: {
          tables: {
            item: {
              name: "Stock",
              columns: {
                name: { header: "Mine", canBeEmpty: true },
                count: { canBeEmpty: false },
              },
            },
          },
        },
      }),
    ).toEqual([]);
  });

  it("lets a column's type and dropdown rule through", () => {
    expect(
      refusals({
        alterations: {
          tables: {
            item: {
              columns: {
                name: {
                  columnType: {
                    type: "DROPDOWN",
                    rule: { condition: "ONE_OF_LIST", values: ["a", "b"] },
                  },
                },
                count: { columnType: { type: "CURRENCY", rule: null } },
              },
            },
          },
        },
      }),
    ).toEqual([]);
  });

  it("lets a moves group through", () => {
    expect(
      refusals({
        alterations: {
          tables: {
            item: { moves: [{ columns: ["count"], before: "name" }] },
          },
        },
      }),
    ).toEqual([]);
  });

  it("lets a column's deletion through", () => {
    expect(
      refusals({
        alterations: {
          tables: { item: { columns: { count: { isDeleted: true } } } },
        },
      }),
    ).toEqual([]);
  });

  it("lets a Table's name, deleted, new columns and conditional formats through", () => {
    expect(
      refusals({
        alterations: {
          tables: {
            item: {
              name: "thing",
              isDeleted: true,
              newColumns: [{ columns: [{ header: "New" }] }],
              conditionalFormats: { add: [], remove: [] },
            },
          },
        },
      }),
    ).toEqual([]);
  });

  it("lets a new column's header, position and empty value allowed through, refusing its other traits", () => {
    expect(
      refusals({
        alterations: {
          tables: {
            item: {
              newColumns: [
                {
                  columns: [{ header: "New", canBeEmpty: true }],
                  before: "count",
                },
                {
                  columns: [
                    {
                      header: "Total",
                      formula: "=1",
                      columnType: { type: "TEXT", rule: null },
                    },
                  ],
                },
              ],
            },
          },
        },
      }),
    ).toEqual([
      {
        kind: "notSendableYet",
        entry: "tables",
        name: "item",
        path: "newColumns[1].columns[0].formula",
      },
      {
        kind: "notSendableYet",
        entry: "tables",
        name: "item",
        path: "newColumns[1].columns[0].columnType",
      },
    ]);
  });

  it("lets a tab's traits and new Tables through", () => {
    expect(
      refusals({
        alterations: {
          tabs: {
            items: {
              title: "Things",
              color: "#ff0000",
              before: "items",
              frozenRows: 2,
              frozenColumns: 1,
              hidden: true,
              newTables: [
                {
                  name: "Extra",
                  columns: [{ header: "Note", canBeEmpty: true }],
                  gap: 1,
                },
              ],
            },
          },
        },
      }),
    ).toEqual([]);
  });

  it("lets a new Table's column formula, type and rule adds through", () => {
    expect(
      refusals({
        alterations: {
          tabs: {
            items: {
              newTables: [
                {
                  name: "Extra",
                  columns: [
                    { header: "Note" },
                    {
                      header: "Count",
                      formula: "=1",
                      columnType: { type: "NUMBER", rule: null },
                    },
                  ],
                  conditionalFormats: {
                    add: [
                      {
                        columns: "all",
                        condition: { type: "NOT_BLANK" },
                        format: {},
                      },
                    ],
                  },
                },
              ],
            },
          },
        },
      }),
    ).toEqual([]);
  });

  it("refuses a new Table's rule text style by the tab's path", () => {
    expect(
      refusals({
        alterations: {
          tabs: {
            items: {
              newTables: [
                {
                  name: "Extra",
                  columns: [{ header: "Note" }],
                  conditionalFormats: {
                    add: [
                      {
                        columns: "all",
                        condition: { type: "NOT_BLANK" },
                        format: { bold: true },
                      },
                    ],
                  },
                },
              ],
            },
          },
        },
      }),
    ).toEqual([
      {
        kind: "notSendableYet",
        entry: "tabs",
        name: "items",
        path: "newTables[0].conditionalFormats.add[0].format.bold",
      },
    ]);
  });

  it("lets a new tab's title, traits and Tables through", () => {
    expect(
      refusals({
        alterations: {
          newTabs: [
            {
              title: "Vendors",
              color: "#ff0000",
              before: "items",
              frozenRows: 1,
              frozenColumns: 1,
              hidden: true,
              tables: [
                {
                  name: "Vendor",
                  columns: [
                    { header: "Name" },
                    { header: "Rate", formula: "=1" },
                  ],
                },
              ],
            },
          ],
        },
      }),
    ).toEqual([]);
  });

  it("lets several new Tables on one tab through, and refuses a new tab with none", () => {
    const table = { name: "Extra", columns: [{ header: "Note" }] };
    expect(
      refusals({
        alterations: {
          tabs: { items: { newTables: [table, table] } },
          newTabs: [
            { title: "Vendors", tables: [table, table] },
            { title: "Empty", tables: [] },
          ],
        },
      }),
    ).toEqual([
      {
        kind: "notSendableYet",
        entry: "newTabs",
        name: "Empty",
        path: "newTabs[1].tables",
      },
    ]);
  });

  it("refuses a later new Table's unsendable traits at its own index", () => {
    const table = { name: "Extra", columns: [{ header: "Note" }] };
    const bold = {
      ...table,
      conditionalFormats: {
        add: [
          {
            columns: "all" as const,
            condition: { type: "NOT_BLANK" as const },
            format: { bold: true },
          },
        ],
      },
    };
    expect(
      refusals({
        alterations: { tabs: { items: { newTables: [table, bold] } } },
      }),
    ).toEqual([
      {
        kind: "notSendableYet",
        entry: "tabs",
        name: "items",
        path: "newTables[1].conditionalFormats.add[0].format.bold",
      },
    ]);
  });

  it("refuses nothing for no intended state", () => {
    expect(refusals({})).toEqual([]);
  });
});

describe("SyncEntryRefuser, a formula's braces", () => {
  function formulaRefusals(formula: string) {
    return refusals({
      alterations: { tables: { item: { columns: { count: { formula } } } } },
    });
  }

  it("lets a formula through whose braces all name a column in the map", () => {
    expect(
      formulaRefusals('=${@name}&" "&COUNTA(${name})&"${nothing}"'),
    ).toEqual([]);
  });

  it("refuses a brace naming no column of its Table, listing the Table's columns", () => {
    expect(formulaRefusals("=${@nam}*2")).toEqual([
      {
        kind: "unknownBrace",
        table: "item",
        path: "count.formula",
        brace: "${@nam}",
        braceTable: "item",
        columns: ["name", "count"],
      },
    ]);
  });

  it("refuses a brace naming no Table, with no columns to list", () => {
    expect(formulaRefusals("=SUM(${vendor[@cost]})")).toEqual([
      {
        kind: "unknownBraceTable",
        table: "item",
        path: "count.formula",
        brace: "${vendor[@cost]}",
        braceTable: "vendor",
      },
    ]);
  });

  it("refuses a misplaced @, which reads as no brace", () => {
    expect(formulaRefusals("=${@item[name]}")).toEqual([
      {
        kind: "malformedBrace",
        table: "item",
        path: "count.formula",
        brace: "${@item[name]}",
      },
    ]);
  });

  it("refuses a brace naming a column of a Table without API access, whose map entry holds none", () => {
    expect(formulaRefusals("=${log[when]}")).toEqual([
      {
        kind: "unknownBrace",
        table: "item",
        path: "count.formula",
        brace: "${log[when]}",
        braceTable: "log",
        columns: [],
      },
    ]);
  });
});

describe("SyncEntryRefuser, a rule's columns and braces", () => {
  function ruleRefusals(columns: string[], formula: string) {
    return refusals({
      alterations: {
        tables: {
          item: {
            newColumns: [
              { columns: [{ header: "Late fee" }] },
              { columns: [{ header: "Ref" }] },
              { columns: [{ header: "ref" }] },
            ],
            conditionalFormats: {
              add: [
                {
                  columns,
                  condition: { type: "CUSTOM_FORMULA", values: [formula] },
                  format: { backgroundColor: "#000000" },
                },
              ],
            },
          },
        },
      },
    });
  }

  // The fixture's two ref headers are refused themselves, beside whatever a rule's names add.
  const repeated = {
    kind: "repeatedNewColumn",
    table: "item",
    path: "newColumns[2].columns[0].header",
    firstPath: "newColumns[1].columns[0].header",
    column: "ref",
  };

  it("lets through a rule naming mapped columns and ones the run's newColumns create", () => {
    expect(ruleRefusals(["name", "lateFee"], "=${@lateFee}>${@count}")).toEqual(
      [repeated],
    );
  });

  it("refuses a column or brace naming neither, listing both kinds of column", () => {
    const columns = ["name", "count", "lateFee", "ref"];
    expect(ruleRefusals(["lateFees"], "=${@cost}>0")).toEqual([
      repeated,
      {
        kind: "unknownColumn",
        table: "item",
        path: "conditionalFormats.add[0].columns",
        column: "lateFees",
        columns,
      },
      {
        kind: "unknownBrace",
        table: "item",
        path: "conditionalFormats.add[0].condition.values[0]",
        brace: "${@cost}",
        braceTable: "item",
        columns,
      },
    ]);
  });

  it("leaves a column or brace naming a repeated new header to the repeat's refusal", () => {
    expect(ruleRefusals(["ref"], "=${@ref}>0")).toEqual([repeated]);
  });

  it("checks a replace's rule by its handle's path", () => {
    expect(
      refusals({
        alterations: {
          tables: {
            item: {
              conditionalFormats: {
                replace: {
                  "name | =TRUE": {
                    columns: ["cost"],
                    condition: {
                      type: "CUSTOM_FORMULA",
                      values: ["=${name}>0"],
                    },
                    format: {},
                  },
                },
              },
            },
          },
        },
      }),
    ).toEqual([
      {
        kind: "unknownColumn",
        table: "item",
        path: 'conditionalFormats.replace["name | =TRUE"].columns',
        column: "cost",
        columns: ["name", "count"],
      },
    ]);
  });
});

describe("SyncEntryRefuser, a NUMBER_* rule's value", () => {
  function numberRuleRefusals(type: string, values: string[]) {
    return refusals({
      alterations: {
        tables: {
          item: {
            conditionalFormats: {
              add: [
                { columns: ["count"], condition: { type, values }, format: {} },
              ],
            },
          },
        },
      },
    });
  }

  it("lets through a number, however written", () => {
    expect(numberRuleRefusals("NUMBER_EQ", ["0"])).toEqual([]);
    expect(numberRuleRefusals("NUMBER_GREATER", ["1.50"])).toEqual([]);
    expect(numberRuleRefusals("NUMBER_LESS", [" -2 "])).toEqual([]);
  });

  it("refuses a value that isn't a number, at its condition.values[0] path", () => {
    for (const value of ["Yes", "TRUE", "FALSE", "", "  ", "1,5", "Infinity"]) {
      expect(numberRuleRefusals("NUMBER_EQ", [value])).toEqual([
        {
          kind: "notANumber",
          table: "item",
          path: "conditionalFormats.add[0].condition.values[0]",
          conditionType: "NUMBER_EQ",
          value,
        },
      ]);
    }
  });

  it("leaves a TEXT_EQ value and a custom formula alone", () => {
    expect(numberRuleRefusals("TEXT_EQ", ["TRUE"])).toEqual([]);
    expect(numberRuleRefusals("CUSTOM_FORMULA", ["=TRUE"])).toEqual([]);
  });

  it("checks a replace's rule and a new Table's rule by their paths", () => {
    expect(
      refusals({
        alterations: {
          tables: {
            item: {
              conditionalFormats: {
                replace: {
                  "count | >0": {
                    columns: ["count"],
                    condition: { type: "NUMBER_GREATER", values: ["Yes"] },
                    format: {},
                  },
                },
              },
            },
          },
          newTabs: [
            {
              title: "Orders",
              tables: [
                {
                  name: "order",
                  columns: [{ header: "Ref" }],
                  conditionalFormats: {
                    add: [
                      {
                        columns: ["ref"],
                        condition: { type: "NUMBER_LESS", values: ["FALSE"] },
                        format: {},
                      },
                    ],
                  },
                },
              ],
            },
          ],
        },
      }),
    ).toEqual([
      {
        kind: "notANumber",
        table: "item",
        path: 'conditionalFormats.replace["count | >0"].condition.values[0]',
        conditionType: "NUMBER_GREATER",
        value: "Yes",
      },
      {
        kind: "notANumber",
        table: "Orders",
        path: "newTabs[0].tables[0].conditionalFormats.add[0].condition.values[0]",
        conditionType: "NUMBER_LESS",
        value: "FALSE",
      },
    ]);
  });
});

describe("SyncEntryRefuser, entries that can't all hold", () => {
  const rule = {
    columns: ["name"],
    condition: { type: "NOT_BLANK" },
    format: { backgroundColor: "#000000" },
  };

  it("refuses a new column whose header gives the column name an earlier one's does, naming both", () => {
    expect(
      refusals({
        alterations: {
          tables: {
            item: {
              newColumns: [
                { columns: [{ header: "Ref" }] },
                { columns: [{ header: "Note" }] },
                { columns: [{ header: "ref" }] },
              ],
            },
          },
        },
      }),
    ).toEqual([
      {
        kind: "repeatedNewColumn",
        table: "item",
        path: "newColumns[2].columns[0].header",
        firstPath: "newColumns[0].columns[0].header",
        column: "ref",
      },
    ]);
  });

  it("refuses a rule handle both removed and replaced, naming both", () => {
    expect(
      refusals({
        alterations: {
          tables: {
            item: {
              conditionalFormats: {
                remove: ["other", "name | =TRUE"],
                replace: { "name | =TRUE": rule },
              },
            },
          },
        },
      }),
    ).toEqual([
      {
        kind: "removedAndReplaced",
        table: "item",
        path: 'conditionalFormats.replace["name | =TRUE"]',
        removedAt: 'conditionalFormats.remove["name | =TRUE"]',
      },
    ]);
  });

  function renamedRuleRefusals(columns: string[], formula: string) {
    return refusals({
      alterations: {
        tables: {
          item: {
            columns: { count: { header: "Total" } },
            conditionalFormats: {
              add: [
                {
                  columns,
                  condition: { type: "CUSTOM_FORMULA", values: [formula] },
                  format: {},
                },
              ],
            },
          },
        },
      },
    });
  }

  it("refuses a rule naming a column by the name a rename in the same run gives it", () => {
    const renamed = {
      kind: "renamedColumn",
      table: "item",
      column: "total",
      oldName: "count",
    };
    expect(renamedRuleRefusals(["total"], "=${@total}>0")).toEqual([
      { ...renamed, path: "conditionalFormats.add[0].columns" },
      { ...renamed, path: "conditionalFormats.add[0].condition.values[0]" },
    ]);
  });

  it("refuses a brace naming another Table's column by the name its rename in the same run gives it", () => {
    expect(
      refusals({
        alterations: {
          tables: { item: { columns: { count: { header: "Total" } } } },
          newTabs: [
            {
              title: "Orders",
              tables: [
                {
                  name: "order",
                  columns: [{ header: "Ref" }],
                  conditionalFormats: {
                    add: [
                      {
                        columns: ["ref"],
                        condition: {
                          type: "CUSTOM_FORMULA",
                          values: ["=${item[@total]}>0"],
                        },
                        format: {},
                      },
                    ],
                  },
                },
              ],
            },
          ],
        },
      }),
    ).toEqual([
      {
        kind: "renamedColumn",
        table: "Orders",
        path: "newTabs[0].tables[0].conditionalFormats.add[0].condition.values[0]",
        column: "total",
        oldName: "count",
      },
      // A new Table is paired with none, so a rule on it reaches no other Table.
      {
        kind: "unpairedRuleBrace",
        table: "Orders",
        path: "newTabs[0].tables[0].conditionalFormats.add[0].condition.values[0]",
        brace: "${item[@total]}",
        braceTable: "item",
      },
    ]);
  });

  it("refuses a new tab's new Table whose headers repeat a column name, naming both paths", () => {
    expect(
      refusals({
        alterations: {
          newTabs: [
            {
              title: "Orders",
              tables: [
                {
                  name: "order",
                  columns: [{ header: "Ref" }, { header: "ref" }],
                },
              ],
            },
          ],
        },
      }),
    ).toEqual([
      {
        kind: "repeatedNewColumn",
        table: "Orders",
        path: "newTabs[0].tables[0].columns[1].header",
        firstPath: "newTabs[0].tables[0].columns[0].header",
        column: "ref",
      },
    ]);
  });

  it("lets through a rule naming a renamed column by its old name", () => {
    expect(renamedRuleRefusals(["count"], "=${@count}>0")).toEqual([]);
  });

  it("reads a name two renames swap as the old name it still is", () => {
    expect(
      refusals({
        alterations: {
          tables: {
            item: {
              columns: {
                name: { header: "Count" },
                count: { header: "Name" },
              },
              conditionalFormats: { add: [rule] },
            },
          },
        },
      }),
    ).toEqual([]);
  });
});

describe("SyncEntryRefuser, API access", () => {
  it("lets a grant and a revoke through", () => {
    expect(
      refusals({
        alterations: {
          tables: {
            log: { hasApiAccess: true },
            item: { hasApiAccess: false },
          },
        },
      }),
    ).toEqual([]);
  });

  it("refuses every entry on a Table without API access, other than a grant", () => {
    expect(
      refusals({
        alterations: {
          tables: {
            log: {
              name: "journal",
              columns: { x: { canBeEmpty: true } },
            },
          },
        },
      }),
    ).toEqual([
      { kind: "noApiAccess", table: "log", path: "name" },
      { kind: "noApiAccess", table: "log", path: "x.canBeEmpty" },
    ]);
  });

  it("refuses any other entry on a Table being granted, and allows other Tables' entries beside it", () => {
    expect(
      refusals({
        alterations: {
          tables: {
            log: {
              hasApiAccess: true,
              columns: { x: { canBeEmpty: true } },
            },
            item: { columns: { name: { canBeEmpty: true } } },
          },
        },
      }),
    ).toEqual([{ kind: "besideGrant", table: "log", path: "x.canBeEmpty" }]);
  });
});

describe("SyncEntryRefuser, an API-access Table's ID column", () => {
  const idColumnMap: IdNameMapGeneric = {
    ...idNameMap,
    tables: {
      ...idNameMap.tables,
      "t:itm:aaaaaaa": {
        name: "item",
        sheetGid: 1,
        columns: {
          id: "c:itm:eeeeeee",
          name: "c:itm:bbbbbbb",
          count: "c:itm:ccccccc",
        },
      },
    },
  };

  function idColumnRefusals(alterations: SyncEntryRefuserProps["alterations"]) {
    return refusals({ alterations, idNameMap: idColumnMap });
  }

  it("refuses deleting it", () => {
    expect(
      idColumnRefusals({
        tables: { item: { columns: { id: { isDeleted: true } } } },
      }),
    ).toEqual([
      {
        kind: "idColumnAltered",
        table: "item",
        path: "id.isDeleted",
        alteration: "deletes",
      },
    ]);
  });

  it("refuses setting its formula or header", () => {
    expect(
      idColumnRefusals({
        tables: { item: { columns: { id: { formula: "=1", header: "Key" } } } },
      }).filter(({ kind }) => kind === "idColumnAltered"),
    ).toEqual([
      {
        kind: "idColumnAltered",
        table: "item",
        path: "id.formula",
        alteration: "overwrites",
      },
      {
        kind: "idColumnAltered",
        table: "item",
        path: "id.header",
        alteration: "overwrites",
      },
    ]);
  });

  it.each([
    ["another type", { type: "DOUBLE", rule: null }],
    ["no type, removing it", { type: null, rule: null }],
    [
      "the text type with a rule",
      { type: "TEXT", rule: { condition: "TEXT_CONTAINS", values: ["x"] } },
    ],
  ])("refuses setting its column type to %s", (_, columnType) => {
    expect(
      idColumnRefusals({
        tables: { item: { columns: { id: { columnType } } } },
      }).filter(({ kind }) => kind === "idColumnAltered"),
    ).toEqual([
      {
        kind: "idColumnAltered",
        table: "item",
        path: "id.columnType",
        alteration: "overwrites",
      },
    ]);
  });

  it("lets through setting its column type to text", () => {
    expect(
      idColumnRefusals({
        tables: {
          item: {
            columns: { id: { columnType: { type: "TEXT", rule: null } } },
          },
        },
      }),
    ).toEqual([]);
  });

  it("lets through a move of other columns that only shifts it", () => {
    expect(
      idColumnRefusals({
        tables: { item: { moves: [{ columns: ["name"], before: "id" }] } },
      }),
    ).toEqual([]);
  });

  it("lets through the whole Table's deletion", () => {
    expect(idColumnRefusals({ tables: { item: { isDeleted: true } } })).toEqual(
      [],
    );
  });

  it("refuses a moves group naming it", () => {
    expect(
      idColumnRefusals({
        tables: {
          item: { moves: [{ columns: ["count", "id"], before: "name" }] },
        },
      }),
    ).toEqual([
      {
        kind: "idColumnAltered",
        table: "item",
        path: "moves[0].columns[1]",
        alteration: "moves",
      },
    ]);
  });

  it("lets every such entry through in a run that revokes the Table's API access", () => {
    expect(
      idColumnRefusals({
        tables: {
          item: {
            hasApiAccess: false,
            columns: {
              id: {
                isDeleted: true,
                header: "Key",
                columnType: { type: "DOUBLE", rule: null },
              },
            },
            moves: [{ columns: ["id"], before: "name" }],
          },
        },
      }).filter(({ kind }) => kind === "idColumnAltered"),
    ).toEqual([]);
  });

  it("leaves a Table without API access to the noApiAccess refusal", () => {
    expect(
      idColumnRefusals({
        tables: {
          log: {
            columns: { id: { isDeleted: true } },
            moves: [{ columns: ["id"], before: "x" }],
          },
        },
      }).filter(({ kind }) => kind === "idColumnAltered"),
    ).toEqual([]);
  });
});

describe("SyncEntryRefuser, a new Table's ID column", () => {
  function newIdColumnRefusals(columnType: ColumnTypeBaseline | undefined) {
    return refusals({
      alterations: {
        tabs: {
          items: {
            newTables: [
              { name: "stock", columns: [{ header: "ID", columnType }] },
            ],
          },
        },
      },
    }).filter(({ kind }) => kind === "newIdColumnType");
  }

  it("refuses declaring it with a column type other than text", () => {
    expect(newIdColumnRefusals({ type: "DOUBLE", rule: null })).toEqual([
      {
        kind: "newIdColumnType",
        table: "stock",
        path: "newTables[0].columns[0].columnType",
      },
    ]);
  });

  it.each([
    ["no column type", undefined],
    ["the text type", { type: "TEXT", rule: null }],
  ])("lets through declaring it with %s", (_, columnType) => {
    expect(newIdColumnRefusals(columnType)).toEqual([]);
  });
});
