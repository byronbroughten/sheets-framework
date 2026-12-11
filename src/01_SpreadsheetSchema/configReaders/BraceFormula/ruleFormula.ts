import {
  type SheetColIndex,
  SheetIndex,
  type SheetRowIndex,
} from "../../../00_Source/RawSource/SheetIndex.ts";
import { SpreadsheetBaseSchema } from "../../SpreadsheetBaseSchema.ts";
import {
  type Brace,
  braces,
  formulaPatterns,
  type FormulaText,
} from "./braces.ts";

const schema = new SpreadsheetBaseSchema();

export interface RuleLayout {
  headerTopLeft: { rowIndex: SheetRowIndex; colIndex: SheetColIndex };
  // The Table's exclusive end, so the last body row is the row just above it.
  endRowIndex: SheetRowIndex;
  // Undefined at a column with no ID yet, which a run that mints none leaves out of the configs.
  columnNamesLeftToRight: readonly (string | undefined)[];
}

interface RuleFormulaProps extends FormulaText {
  layout: RuleLayout;
}

interface PairedLayouts {
  // Each Table paired with the rule's own, by Table key, so a same-row brace can reach its column.
  pairedLayouts?: ReadonlyMap<string, RuleLayout>;
}

export interface RuleCompileProps extends RuleFormulaProps, PairedLayouts {}

interface BraceLayoutProps {
  brace: Brace;
  ownTableKey: string;
  layout: RuleLayout;
  pairedLayouts: ReadonlyMap<string, RuleLayout>;
  formula: string;
}
// No Table key: a brace on the rule's own Table comes back bare, and only a paired Table's is named.
export interface RuleDecompileProps
  extends Omit<RuleFormulaProps, "tableKey">, PairedLayouts {
  isOneColumn: boolean;
}

interface RuleReference {
  sheetPrefix: string | undefined;
  start: CellAddress;
  end: CellAddress | undefined;
}

interface CellAddress {
  isColAbsolute: boolean;
  colLetter: string;
  isRowAbsolute: boolean;
  rowNumber: number | undefined;
}

// No Table key for a column of the rule's own Table.
interface BraceColumn {
  tableKey: string | undefined;
  columnName: string;
}

interface RuleBraceContext {
  columnsByLetter: Map<string, BraceColumn>;
  firstBodyRowNumber: number;
  isOneColumn: boolean;
}

export const ruleFormula = {
  // Takes a layout rather than reading the configs, so a rule can compile against a planned layout.
  compileForRule({
    tableKey,
    formula,
    layout,
    pairedLayouts = new Map(),
  }: RuleCompileProps): string {
    return braces.replace({ tableKey, formula }, (brace) => {
      const braceLayout = braceLayoutOf({
        brace,
        ownTableKey: tableKey,
        layout,
        pairedLayouts,
        formula,
      });
      const offset = braceLayout.columnNamesLeftToRight.indexOf(
        brace.columnName,
      );
      if (offset === -1) {
        throw new Error(braces.noColumnMessage(brace, formula));
      }
      const colIndex = SheetIndex.col(
        braceLayout.headerTopLeft.colIndex + offset,
      );
      // The rule range's top row: a paired Table's header row is on the same sheet row.
      const firstBodyRow = SheetIndex.row(layout.headerTopLeft.rowIndex + 1);
      if (brace.isThisRow) return schema.anchoredA1(colIndex, firstBodyRow);
      return schema.anchoredColumnA1({
        colIndex,
        firstRowIndex: firstBodyRow,
        lastRowIndex: SheetIndex.row(layout.endRowIndex - 1),
      });
    });
  },
  // The inverse of compileForRule; undefined when a reference has no brace form.
  decompileForRule({
    formula,
    layout,
    pairedLayouts = new Map(),
    isOneColumn,
  }: RuleDecompileProps): string | undefined {
    // A paired Table off the rule's header row has no brace form: its compile is refused.
    const pairedColumns = [...pairedLayouts].flatMap(
      ([tableKey, pairedLayout]) => {
        const { rowIndex } = pairedLayout.headerTopLeft;
        if (rowIndex !== layout.headerTopLeft.rowIndex) return [];
        return columnsByLetterOf(tableKey, pairedLayout);
      },
    );
    const columnsByLetter = new Map([
      ...pairedColumns,
      ...columnsByLetterOf(undefined, layout),
    ]);
    const firstBodyRowNumber = layout.headerTopLeft.rowIndex + 2;
    const pattern = new RegExp(
      `(${formulaPatterns.stringLiteral})|${formulaPatterns.a1Reference}`,
      "g",
    );
    let isExpressible = true;
    const decompiled = formula.replace(
      pattern,
      (
        match: string,
        literal: string | undefined,
        sheetPrefix: string | undefined,
        ...addressParts: unknown[]
      ) => {
        if (literal !== undefined) return match;
        const reference = ruleReferenceOf(sheetPrefix, addressParts);
        if (reference === undefined) return match;
        const brace = ruleBraceOf(reference, {
          columnsByLetter,
          firstBodyRowNumber,
          isOneColumn,
        });
        if (brace === undefined) isExpressible = false;
        return brace ?? match;
      },
    );
    if (!isExpressible) return undefined;
    return decompiled;
  },
};

// Sheets refuses a Table reference in a rule's formula, so another Table is reached by A1 address, and only on the same sheet row (sheets-behaviour.md, Writing conditional formats).
function braceLayoutOf({
  brace,
  ownTableKey,
  layout,
  pairedLayouts,
  formula,
}: BraceLayoutProps): RuleLayout {
  if (brace.tableKey === ownTableKey) return layout;
  if (!brace.isThisRow) {
    throw new Error(
      braces.message({
        brace,
        problem:
          "names another Table's whole column, which a rule's formula can't reach",
        formula,
      }),
    );
  }
  const pairedLayout = pairedLayouts.get(brace.tableKey);
  if (pairedLayout === undefined) {
    throw new Error(
      braces.message({
        brace,
        problem: `names Table ${brace.tableKey}, which isn't paired with Table ${ownTableKey}`,
        formula,
      }),
    );
  }
  if (pairedLayout.headerTopLeft.rowIndex !== layout.headerTopLeft.rowIndex) {
    throw new Error(
      braces.message({
        brace,
        problem: `names Table ${brace.tableKey}, whose header row sits on another sheet row than Table ${ownTableKey}'s, so its address would land on the wrong row`,
        formula,
      }),
    );
  }
  return pairedLayout;
}

function columnsByLetterOf(
  tableKey: string | undefined,
  layout: RuleLayout,
): [string, BraceColumn][] {
  return layout.columnNamesLeftToRight.flatMap(
    (columnName, offset): [string, BraceColumn][] => {
      if (columnName === undefined) return [];
      const colIndex = SheetIndex.col(layout.headerTopLeft.colIndex + offset);
      return [[schema.columnLetter(colIndex), { tableKey, columnName }]];
    },
  );
}

// Undefined for a bare word such as TRUE, which has neither a row nor a colon.
function ruleReferenceOf(
  sheetPrefix: string | undefined,
  addressParts: unknown[],
): RuleReference | undefined {
  const start = cellAddressOf(addressParts.slice(0, 4));
  if (start === undefined) return undefined;
  const end = cellAddressOf(addressParts.slice(4, 8));
  if (end === undefined && start.rowNumber === undefined) return undefined;
  return { sheetPrefix, start, end };
}

// Takes one address's four groups: column $, column letters, row $, row digits.
function cellAddressOf(groups: unknown[]): CellAddress | undefined {
  const [colAbs, colLetter, rowAbs, rowDigits] = groups;
  if (typeof colLetter !== "string") return undefined;
  let rowNumber: number | undefined;
  if (typeof rowDigits === "string") rowNumber = Number(rowDigits);
  return {
    isColAbsolute: colAbs === "$",
    colLetter,
    isRowAbsolute: rowAbs === "$",
    rowNumber,
  };
}

function ruleBraceOf(
  { sheetPrefix, start, end }: RuleReference,
  context: RuleBraceContext,
): string | undefined {
  if (sheetPrefix !== undefined) return undefined;
  const column = context.columnsByLetter.get(start.colLetter);
  if (column === undefined) return undefined;
  const { tableKey, columnName } = column;
  if (end === undefined) {
    if (start.isRowAbsolute) return undefined;
    if (start.rowNumber !== context.firstBodyRowNumber) return undefined;
    if (!start.isColAbsolute && !context.isOneColumn) return undefined;
    if (tableKey === undefined) return `\${@${columnName}}`;
    return `\${${tableKey}[@${columnName}]}`;
  }
  // A rule's formula reaches another Table only on its own row.
  if (tableKey !== undefined) return undefined;
  const isBodyColumn =
    start.isColAbsolute &&
    start.isRowAbsolute &&
    start.rowNumber === context.firstBodyRowNumber &&
    end.isColAbsolute &&
    end.colLetter === start.colLetter &&
    isBodyColumnEnd(end, context.firstBodyRowNumber);
  if (!isBodyColumn) return undefined;
  return `\${${columnName}}`;
}

// Any anchored end row from the first body row down, so a Table that grew since, or a rule from before ends were bounded, keeps its brace.
function isBodyColumnEnd(
  { isRowAbsolute, rowNumber }: CellAddress,
  firstBodyRowNumber: number,
): boolean {
  if (rowNumber === undefined) return true;
  return isRowAbsolute && rowNumber >= firstBodyRowNumber;
}
