import type { GoogleRequest } from "../../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type { HttpSpreadsheet } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type {
  NumberFormatsByRowId,
  SnapshotColumnTypeTrait,
} from "../../01_SpreadsheetSchema/snapshotTraits.ts";
import { type ColumnFormatRow, ColumnFormatTabs } from "../ColumnFormatTabs.ts";

export interface ColumnFormatsTakerProps {
  spreadsheet: HttpSpreadsheet;
  traits: SnapshotColumnTypeTrait[];
}

type FormatsByTrait = Map<SnapshotColumnTypeTrait, NumberFormatsByRowId>;

// The planned column types' number formats before and after the send; a trait whose Table, column or ID column is missing gets none.
export class ColumnFormatsTaker {
  static init(props: ColumnFormatsTakerProps): ColumnFormatsTaker {
    return new ColumnFormatsTaker(props);
  }

  private spreadsheet: HttpSpreadsheet;
  private traits: SnapshotColumnTypeTrait[];
  // Undefined until the first flush, so a dry run, which captures none, makes no format read.
  private before: FormatsByTrait | undefined;
  // Undefined until the send has ended.
  private after: FormatsByTrait | undefined;

  constructor(props: ColumnFormatsTakerProps) {
    this.spreadsheet = props.spreadsheet;
    this.traits = props.traits;
    this.before = undefined;
    this.after = undefined;
  }

  // Only the first flush's call reads, as a later flush follows the send's own changes.
  fetchBefore(flushRequests: GoogleRequest[]): this {
    this.before ??= this._fetch(this.traits, flushRequests);
    return this;
  }
  // Only the traits read before the send, and none where no flush went out.
  fetchAfter(): this {
    if (this.before === undefined) return this;
    this.after = this._fetch([...this.before.keys()], []);
    return this;
  }
  withFormats(trait: SnapshotColumnTypeTrait): SnapshotColumnTypeTrait {
    const before = this.before?.get(trait);
    if (before === undefined) return trait;
    const after = this.after?.get(trait);
    return {
      ...trait,
      numberFormats: { before, ...(after !== undefined ? { after } : {}) },
    };
  }

  private _fetch(
    traits: SnapshotColumnTypeTrait[],
    flushRequests: GoogleRequest[],
  ): FormatsByTrait {
    const tabs = ColumnFormatTabs.fetch({
      spreadsheet: this.spreadsheet,
      places: traits,
    });
    return new Map(
      traits.flatMap((trait) => {
        const rows = tabs.rows({ place: trait, flushRequests });
        return rows === undefined ? [] : [[trait, numberFormatsByRowId(rows)]];
      }),
    );
  }
}

// A row ID two rows shared is its last row's, as a saved column's is.
function numberFormatsByRowId(rows: ColumnFormatRow[]): NumberFormatsByRowId {
  return Object.fromEntries(
    rows.map(({ rowId, numberFormat }) => [rowId, numberFormat]),
  );
}
