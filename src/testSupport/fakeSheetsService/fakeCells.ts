import type {
  FakeCell,
  FakeCellValue,
  FakeRichCellValue,
} from "../fakeSheetsService.ts";
import { unreplayed } from "./unreplayed.ts";

type GoogleCellData = GoogleAppsScript.Sheets.Schema.CellData;
type ExtendedValue = GoogleAppsScript.Sheets.Schema.ExtendedValue;

const cellFieldPaths = {
  userEnteredValue: ["value"],
  userEnteredFormat: ["backgroundColor", "numberFormat"],
  "userEnteredFormat.backgroundColor": ["backgroundColor"],
  "userEnteredFormat.numberFormat": ["numberFormat"],
  dataValidation: ["dataValidation"],
} as const;

type CellFact = (typeof cellFieldPaths)[keyof typeof cellFieldPaths][number];

export type PastedFact = keyof Omit<FakeRichCellValue, "value" | "isFormula">;

export type CellFields = ReadonlySet<CellFact>;

export const fakeCells = {
  value(cell: FakeCell): FakeCellValue {
    return typeof cell === "object" && cell !== null ? cell.value : cell;
  },
  isBlank(cell: FakeCell): boolean {
    const value = fakeCells.value(cell);
    return value === null || value === "";
  },
  // A replayed formula keeps its text; a fixture's formula cell may give only its computed value.
  formula(cell: FakeCell): string | undefined {
    const { value, isFormula, formula } = toRich(cell);
    if (!isFormula) return undefined;
    if (formula !== undefined) return formula;
    if (typeof value === "string" && value.startsWith("=")) return value;
    return "=FAKE_FORMULA()";
  },
  // Throws on a path the replay doesn't model, so a write can't pass by changing nothing.
  fields({
    fieldMask,
    requestKind,
  }: {
    fieldMask: string | undefined;
    requestKind: string;
  }): CellFields {
    if (fieldMask === undefined || fieldMask === "") {
      throw new Error(`${requestKind} needs a fields mask.`);
    }
    return new Set(
      fieldMask.split(",").flatMap((rawPath) => {
        const path = rawPath.trim();
        if (!isCellFieldPath(path)) {
          throw unreplayed(`${requestKind} field "${path}"`);
        }
        return [...cellFieldPaths[path]];
      }),
    );
  },
  // Replaces only the facts the mask names, as the live API does.
  withCellData({
    cell,
    data,
    fields,
  }: {
    cell: FakeCell;
    data: GoogleCellData;
    fields: CellFields;
  }): FakeCell {
    const rich = toRich(cell);
    if (fields.has("value")) {
      Object.assign(rich, userEnteredToRich(data.userEnteredValue));
    }
    if (fields.has("backgroundColor")) {
      rich.backgroundColor = data.userEnteredFormat?.backgroundColor;
    }
    if (fields.has("numberFormat")) {
      rich.numberFormatType = data.userEnteredFormat?.numberFormat?.type;
      rich.numberFormatPattern = data.userEnteredFormat?.numberFormat?.pattern;
    }
    if (fields.has("dataValidation")) {
      rich.dataValidationConditionType = data.dataValidation?.condition?.type;
    }
    return normalized(rich);
  },
  // Measured live: a column inserted inheriting from before copies format and validation, and a checkbox arrives unticked.
  inherited(neighbour: FakeCell | undefined): FakeCell {
    if (neighbour === undefined) return null;
    const {
      value: _value,
      isFormula: _isFormula,
      ...facts
    } = toRich(neighbour);
    const value =
      facts.dataValidationConditionType === "BOOLEAN" ? false : null;
    return normalized({ value, ...facts });
  },
  // A format or validation paste replaces only its own facts, never the value.
  withPastedFacts({
    cell,
    source,
    facts,
  }: {
    cell: FakeCell;
    source: FakeCell;
    facts: readonly PastedFact[];
  }): FakeCell {
    const from = toRich(source);
    return normalized(
      Object.assign(
        toRich(cell),
        Object.fromEntries(facts.map((fact) => [fact, from[fact]])),
      ),
    );
  },
  withValue({
    cell,
    value,
    isFormula,
  }: {
    cell: FakeCell;
    value: FakeCellValue;
    isFormula: boolean;
  }): FakeCell {
    return normalized({ ...toRich(cell), value, isFormula });
  },
};

function isCellFieldPath(path: string): path is keyof typeof cellFieldPaths {
  return path in cellFieldPaths;
}

function toRich(cell: FakeCell): FakeRichCellValue {
  if (typeof cell === "object" && cell !== null) return { ...cell };
  return { value: cell };
}

function userEnteredToRich(
  userEntered: ExtendedValue | undefined,
): Pick<FakeRichCellValue, "value" | "isFormula"> {
  if (userEntered?.formulaValue !== undefined) {
    return { value: userEntered.formulaValue, isFormula: true };
  }
  if (userEntered?.errorValue !== undefined) {
    throw unreplayed("an errorValue");
  }
  const value =
    userEntered?.stringValue ??
    userEntered?.numberValue ??
    userEntered?.boolValue ??
    null;
  return { value, isFormula: false };
}

// A cell with no fact beyond its value reads back bare, as a fixture writes it.
function normalized(rich: FakeRichCellValue): FakeCell {
  const facts = Object.fromEntries(
    Object.entries(rich).filter(
      ([key, fact]) => key !== "value" && fact !== undefined && fact !== false,
    ),
  );
  if (Object.keys(facts).length === 0) return rich.value;
  return { value: rich.value, ...facts };
}
