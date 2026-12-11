import { describe, expect, it } from "vitest";

import { SheetIndex } from "../../00_Source/RawSource/SheetIndex.ts";
import { type BraceConfigs, BraceFormula } from "./BraceFormula.ts";

function column({ columnId, header }: { columnId: string; header: string }) {
  return {
    columnId,
    header,
    valueName: "number",
    isFormula: false,
    canBeEmpty: true,
    customDefaultValue: null,
  };
}

const itemTable = {
  tableId: "tbl-item",
  tableName: "Items",
  sheetGid: 1,
  idPrefix: "itm",
  hasIdColumn: true,
  hasNameColumn: false,
};
const itemColumns = {
  price: column({ columnId: "c:itm:price", header: "Purchase Price" }),
  count: column({ columnId: "c:itm:count", header: "Count" }),
};

const configs: BraceConfigs = {
  tableConfigs: {
    item: itemTable,
    unit: {
      tableId: "tbl-unit",
      tableName: "Unit_list",
      sheetGid: 2,
      idPrefix: "unt",
      hasIdColumn: true,
      hasNameColumn: false,
    },
  },
  columnConfigs: {
    item: itemColumns,
    unit: {
      rent: column({ columnId: "c:unt:rent", header: "Rent" }),
    },
  },
};

describe("BraceFormula.compileForCell", () => {
  it("wraps an @ brace in SINGLE, as this row's value, of its own Table or another, paired with it or not", () => {
    expect(
      BraceFormula.compileForCell({
        configs,
        tableKey: "item",
        formula: "=${@price}*${@count}+${unit[@rent]}",
      }),
    ).toBe(
      "=SINGLE(Items[Purchase Price])*SINGLE(Items[Count])+SINGLE(Unit_list[Rent])",
    );
  });

  it("gives a brace with no @ the bare reference, the whole column", () => {
    expect(
      BraceFormula.compileForCell({
        configs,
        tableKey: "item",
        formula: "=COUNTA(${unit[rent]})+SUM(${item[count]})+SUM(${price})",
      }),
    ).toBe(
      "=COUNTA(Unit_list[Rent])+SUM(Items[Count])+SUM(Items[Purchase Price])",
    );
  });

  it("leaves a brace inside a string literal as text", () => {
    expect(
      BraceFormula.compileForCell({
        configs,
        tableKey: "item",
        formula: '="${@count} is ""${count}"""&${@count}',
      }),
    ).toBe('="${@count} is ""${count}"""&SINGLE(Items[Count])');
  });

  it("refuses a brace naming no column, naming the brace and the formula", () => {
    expect(() =>
      BraceFormula.compileForCell({
        configs,
        tableKey: "item",
        formula: "=${@prise}*2",
      }),
    ).toThrow(
      "The brace ${@prise} names no column of Table item, in formula =${@prise}*2.",
    );
    expect(() =>
      BraceFormula.compileForCell({
        configs,
        tableKey: "item",
        formula: "=${unit[@price]}",
      }),
    ).toThrow(
      "The brace ${unit[@price]} names no column of Table unit, in formula =${unit[@price]}.",
    );
    expect(() =>
      BraceFormula.compileForCell({
        configs,
        tableKey: "item",
        formula: "=${units[rent]}",
      }),
    ).toThrow(
      "The brace ${units[rent]} names no Table, in formula =${units[rent]}.",
    );
  });
});

describe("BraceFormula.decompile", () => {
  it("turns every SINGLE into an @ brace, bare for its own Table's columns and qualified for another's", () => {
    expect(
      BraceFormula.decompile({
        configs,
        tableKey: "item",
        formula:
          "=SINGLE(Items[Purchase Price])*COUNTA(Unit_list[Rent])+SUM(Items[Count])+SINGLE(Unit_list[Rent])",
      }),
    ).toBe("=${@price}*COUNTA(${unit[rent]})+SUM(${count})+${unit[@rent]}");
  });

  it("reads a Table and header rename that Sheets propagated as the same brace form", () => {
    const renamed: BraceConfigs = {
      ...configs,
      tableConfigs: {
        ...configs.tableConfigs,
        item: { ...itemTable, tableName: "Inventory" },
      },
      columnConfigs: {
        ...configs.columnConfigs,
        item: {
          ...itemColumns,
          price: column({ columnId: "c:itm:price", header: "Price paid" }),
        },
      },
    };
    const before = "=SINGLE(Items[Purchase Price])*2";
    const after = "=SINGLE(Inventory[Price paid])*2";
    expect(
      BraceFormula.decompile({
        configs: renamed,
        tableKey: "item",
        formula: after,
      }),
    ).toBe(
      BraceFormula.decompile({ configs, tableKey: "item", formula: before }),
    );
  });

  it("leaves a reference to no configured column, and string literals, as they are", () => {
    expect(
      BraceFormula.decompile({
        configs,
        tableKey: "item",
        formula:
          '=Other[Thing]&Items[Gone]&"Items[Count]"&SINGLE(\nItems[Count])',
      }),
    ).toBe('=Other[Thing]&Items[Gone]&"Items[Count]"&${@count}');
  });

  it("leaves a brace as it is, even one spelled like a live reference", () => {
    expect(
      BraceFormula.decompile({
        configs,
        tableKey: "item",
        formula: "=${Items[Count]}&${unit[@rent]}",
      }),
    ).toBe("=${Items[Count]}&${unit[@rent]}");
  });

  it("gives back the brace form that compiled to the live text", () => {
    const formula =
      "=IF(${@count}>0, ${@price}/COUNTA(${unit[rent]}), ${unit[@rent]}+SUM(${count}))";
    const compiled = BraceFormula.compileForCell({
      configs,
      tableKey: "item",
      formula,
    });
    expect(
      BraceFormula.decompile({ configs, tableKey: "item", formula: compiled }),
    ).toBe(formula);
  });
});

describe("BraceFormula's same-row brace between an anchor Table and its companion", () => {
  // Fees pairs with Items: it has no ID column, each row computed from the anchor's ID on its sheet row.
  const pairedConfigs: BraceConfigs = {
    tableConfigs: {
      item: itemTable,
      fees: {
        tableId: "tbl-fees",
        tableName: "Item_fees",
        sheetGid: 1,
        idPrefix: "fee",
        hasIdColumn: false,
        hasNameColumn: false,
        anchorTableId: itemTable.tableId,
      },
    },
    columnConfigs: {
      item: {
        ...itemColumns,
        id: column({ columnId: "c:itm:id", header: "ID" }),
      },
      fees: { fee: column({ columnId: "c:fee:fee", header: "Fee" }) },
    },
  };

  it.each([
    [
      "the companion to its anchor's ID column",
      "fees",
      "=${item[@id]}",
      "=SINGLE(Items[ID])",
    ],
    [
      "the anchor to a companion column",
      "item",
      "=${fees[@fee]}*2",
      "=SINGLE(Item_fees[Fee])*2",
    ],
  ])(
    "compiles a brace from %s to a SINGLE reference, and decompiles it back",
    (_, tableKey, formula, compiled) => {
      expect(
        BraceFormula.compileForCell({
          configs: pairedConfigs,
          tableKey,
          formula,
        }),
      ).toBe(compiled);
      expect(
        BraceFormula.decompile({
          configs: pairedConfigs,
          tableKey,
          formula: compiled,
        }),
      ).toBe(formula);
    },
  );
});

describe("BraceFormula.decompileColumnType", () => {
  function decompiledDropdown(condition: string, values: string[]) {
    return BraceFormula.decompileColumnType({
      configs,
      tableKey: "item",
      columnType: { type: "DROPDOWN", rule: { condition, values } },
    });
  }

  it("leaves a list dropdown's items as they are, even one spelled like a reference", () => {
    expect(decompiledDropdown("ONE_OF_LIST", ["Paid", "Items[Count]"])).toEqual(
      {
        type: "DROPDOWN",
        rule: { condition: "ONE_OF_LIST", values: ["Paid", "Items[Count]"] },
      },
    );
  });

  it("puts a value naming a Table column in brace form, qualified for another Table, and keeps one already braced", () => {
    const braced = {
      type: "DROPDOWN",
      rule: { condition: "ONE_OF_RANGE", values: ["=${unit[rent]}"] },
    };
    expect(decompiledDropdown("ONE_OF_RANGE", ["=Unit_list[Rent]"])).toEqual(
      braced,
    );
    expect(decompiledDropdown("ONE_OF_RANGE", ["=${unit[rent]}"])).toEqual(
      braced,
    );
  });

  it("gives back a column type with no rule, or none, as it is", () => {
    const currency = { type: "CURRENCY", rule: null };
    expect(
      BraceFormula.decompileColumnType({
        configs,
        tableKey: "item",
        columnType: currency,
      }),
    ).toBe(currency);
    expect(
      BraceFormula.decompileColumnType({
        configs,
        tableKey: "item",
        columnType: undefined,
      }),
    ).toBeUndefined();
  });
});

// Header row 4 (index 3) from column C, so the body runs from row 5 to row 10.
const layout = {
  headerTopLeft: { rowIndex: SheetIndex.row(3), colIndex: SheetIndex.col(2) },
  endRowIndex: SheetIndex.row(10),
  columnNamesLeftToRight: ["count", "newColumn", "price"],
};

describe("BraceFormula.compileForRule", () => {
  it("anchors an @ brace's column to the first body row, relative by row", () => {
    expect(
      BraceFormula.compileForRule({
        tableKey: "item",
        layout,
        formula: "=${@price}>${item[@newColumn]}",
      }),
    ).toBe("=$E5>$D5");
  });

  it("gives a brace with no @ the whole body column, ending on the last body row", () => {
    expect(
      BraceFormula.compileForRule({
        tableKey: "item",
        layout,
        formula: "=COUNTIF(${count}, ${@count})>COUNTA(${item[price]})",
      }),
    ).toBe("=COUNTIF($C$5:$C$10, $C5)>COUNTA($E$5:$E$10)");
  });

  it("refuses a brace naming no column of the layout, or another Table's whole column", () => {
    expect(() =>
      BraceFormula.compileForRule({
        tableKey: "item",
        layout,
        formula: "=${@prise}",
      }),
    ).toThrow(
      "The brace ${@prise} names no column of Table item, in formula =${@prise}.",
    );
    expect(() =>
      BraceFormula.compileForRule({
        tableKey: "item",
        layout,
        pairedLayouts: new Map([["unit", unitLayout]]),
        formula: "=${unit[rent]}",
      }),
    ).toThrow(
      "The brace ${unit[rent]} names another Table's whole column, which a rule's formula can't reach, in formula =${unit[rent]}.",
    );
  });

  // Unit sits right of Item from column G, its header on Item's sheet row.
  const unitLayout = {
    ...layout,
    headerTopLeft: { ...layout.headerTopLeft, colIndex: SheetIndex.col(6) },
    columnNamesLeftToRight: ["rent", "deposit"],
  };

  it("gives a paired Table's same-row brace its column's address on the rule range's top row", () => {
    expect(
      BraceFormula.compileForRule({
        tableKey: "item",
        layout,
        pairedLayouts: new Map([["unit", unitLayout]]),
        formula: "=${@price}=${unit[@deposit]}",
      }),
    ).toBe("=$E5=$H5");
  });

  it("refuses a same-row brace naming a Table not paired with the rule's", () => {
    expect(() =>
      BraceFormula.compileForRule({
        tableKey: "item",
        layout,
        formula: "=${unit[@rent]}",
      }),
    ).toThrow(
      "The brace ${unit[@rent]} names Table unit, which isn't paired with Table item, in formula =${unit[@rent]}.",
    );
  });

  it("refuses a same-row brace naming a paired Table whose header row sits on another sheet row", () => {
    const lowerUnit = {
      ...unitLayout,
      headerTopLeft: {
        ...unitLayout.headerTopLeft,
        rowIndex: SheetIndex.row(4),
      },
    };
    expect(() =>
      BraceFormula.compileForRule({
        tableKey: "item",
        layout,
        pairedLayouts: new Map([["unit", lowerUnit]]),
        formula: "=${unit[@rent]}",
      }),
    ).toThrow(
      "The brace ${unit[@rent]} names Table unit, whose header row sits on another sheet row than Table item's, so its address would land on the wrong row, in formula =${unit[@rent]}.",
    );
  });
});

describe("BraceFormula.decompileForRule", () => {
  function decompile({
    formula,
    isOneColumn = false,
  }: {
    formula: string;
    isOneColumn?: boolean;
  }) {
    return BraceFormula.decompileForRule({
      layout,
      formula,
      isOneColumn,
    });
  }

  it("gives back the brace form a rule's formula compiled from", () => {
    expect(decompile({ formula: "=COUNTIF($C$5:$C$10, $C5)>1" })).toBe(
      "=COUNTIF(${count}, ${@count})>1",
    );
    expect(decompile({ formula: '=$E5>$D5&"$C5"' })).toBe(
      '=${@price}>${@newColumn}&"$C5"',
    );
  });

  it("reads a whole-column reference ending on an earlier anchored row, or open-ended, as its column", () => {
    expect(decompile({ formula: "=COUNTIF($C$5:$C$7, $C5)>1" })).toBe(
      "=COUNTIF(${count}, ${@count})>1",
    );
    expect(decompile({ formula: "=COUNTIF($C$5:$C$5, $C5)>1" })).toBe(
      "=COUNTIF(${count}, ${@count})>1",
    );
    expect(decompile({ formula: "=COUNTIF($C$5:$C, $C5)>1" })).toBe(
      "=COUNTIF(${count}, ${@count})>1",
    );
  });

  it("can't express a whole-column reference ending above the first body row or on a relative row", () => {
    expect(decompile({ formula: "=COUNTA($C$5:$C$4)>1" })).toBeUndefined();
    expect(decompile({ formula: "=COUNTA($C$5:$C10)>1" })).toBeUndefined();
  });

  it("gives the same brace form for a rule compiled before its Table grew", () => {
    const formula = "=COUNTIF(${count}, ${@count})>1";
    const compiled = BraceFormula.compileForRule({
      tableKey: "item",
      layout,
      formula,
    });
    const grown = { ...layout, endRowIndex: SheetIndex.row(20) };
    expect(
      BraceFormula.decompileForRule({
        layout: grown,
        formula: compiled,
        isOneColumn: true,
      }),
    ).toBe(formula);
  });

  it("reads a column-relative reference as its column only on a one-column rule", () => {
    expect(decompile({ formula: "=D5>2", isOneColumn: true })).toBe(
      "=${@newColumn}>2",
    );
    expect(decompile({ formula: "=D5>2" })).toBeUndefined();
  });

  it("can't express a reference off the first body row, outside the Table or on another tab", () => {
    expect(decompile({ formula: "=$D6>2" })).toBeUndefined();
    expect(decompile({ formula: "=$D$5>2" })).toBeUndefined();
    expect(decompile({ formula: "=$B5>2" })).toBeUndefined();
    expect(decompile({ formula: "=Other!$D5>2" })).toBeUndefined();
    expect(decompile({ formula: "=COUNTA($D:$D)>2" })).toBeUndefined();
  });

  it("leaves function names alone", () => {
    expect(decompile({ formula: "=LOG10($E5)>ATAN2($C5, 1)" })).toBe(
      "=LOG10(${@price})>ATAN2(${@count}, 1)",
    );
  });
});

describe("BraceFormula.malformedBraces", () => {
  it("names each ${…} that reads as no brace, outside string literals", () => {
    expect(
      BraceFormula.malformedBraces({
        formula: '=${@vendor[cost]}+${@price}+${unit[@rent]}+${@@x}&"${@a[b]}"',
      }),
    ).toEqual(["${@vendor[cost]}", "${@@x}"]);
  });
});

describe("BraceFormula.columnsNamed", () => {
  it("names the column of every brace form, its own Table's and another's", () => {
    expect(
      BraceFormula.columnsNamed({
        tableKey: "item",
        formula:
          '=${@price}+${count}+${unit[@rent]}+SUM(${unit[rent]})&"${gone}"',
      }),
    ).toEqual([
      { brace: "${@price}", tableKey: "item", columnName: "price" },
      { brace: "${count}", tableKey: "item", columnName: "count" },
      { brace: "${unit[@rent]}", tableKey: "unit", columnName: "rent" },
      { brace: "${unit[rent]}", tableKey: "unit", columnName: "rent" },
    ]);
  });
});
