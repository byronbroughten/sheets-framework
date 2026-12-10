import { headerZone } from "../../01_SpreadsheetSchema/headerZone.ts";
import { SpreadsheetBaseRaw } from "../ClassBases/SpreadsheetBaseRaw.ts";
import { SpreadsheetRaw } from "../SpreadsheetRaw.ts";

export class SpreadsheetTableValidatorRaw extends SpreadsheetBaseRaw {
  get ss(): SpreadsheetRaw {
    return new SpreadsheetRaw(this.spreadsheetRawProps);
  }

  // Generation's counterpart to the placement check, so configs never record a Table a run would stop on.
  validateHeadersInZone(managedTableIds: string[]): void {
    const sentences = managedTableIds
      .map((tableId) => this.ss.table(tableId))
      .filter((table) => !headerZone.holdsHeaderRow(table.startRowIndex))
      .map((table) => headerZoneFix(table.tableLabel));
    if (sentences.length === 0) return;
    throw new Error(sentences.join(" "));
  }
  // A grant's overlap is a stop found before the plan; this guard catches any Table that slips past it.
  validateHeadRowsClear(managedTableIds: string[]): void {
    const sentences = managedTableIds.flatMap((tableId) => {
      const table = this.ss.table(tableId);
      return table.neighboursUnderHeadRows.map((other) =>
        table.headRowsOverlapFix(other),
      );
    });
    if (sentences.length === 0) return;
    throw new Error(sentences.join(" "));
  }
}

function headerZoneFix(tableLabel: string): string {
  return `${tableLabel} must have ${headerRowPlace()}.`;
}

export function headerRowPlace(): string {
  return `its header row on ${headerZone.headerRowsLabel}`;
}
