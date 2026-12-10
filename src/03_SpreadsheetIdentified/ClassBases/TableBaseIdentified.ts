import { Val } from "@byronbroughten/utils/val";

import { TableSchema } from "../../01_SpreadsheetSchema/configReaders/TableSchema.ts";
import { SheetRaw } from "../../02_SpreadsheetRaw/SheetRaw.ts";
import {
  emptyTableStateIdentified,
  type FetchTargetIdentified,
  type TableStateIdentified,
} from "../ClassTypes/StateIdentified.ts";
import {
  SpreadsheetBaseIdentified,
  type SpreadsheetIdentifiedProps,
} from "./SpreadsheetBaseIdentified.ts";

// Always the recorded ID: a Table deleted and inserted again reads as missing until the configs are regenerated.
export interface TableAddressIdentified {
  tableId: string;
  sheetGid: number;
}

export type TableIdentifiedProps = SpreadsheetIdentifiedProps &
  TableAddressIdentified;

export class TableBaseIdentified extends SpreadsheetBaseIdentified {
  declare readonly sheetGid: number;
  declare readonly tableId: string;

  constructor({
    spreadsheetStateRaw,
    spreadsheetStateIdentified,
    feedbackColumnIds,
    tableId,
    sheetGid,
  }: TableIdentifiedProps) {
    super({
      spreadsheetStateRaw,
      spreadsheetStateIdentified,
      feedbackColumnIds,
    });
    this.tableId = tableId;
    this.sheetGid = sheetGid;
    if (!this.tablesStateIdentified.has(tableId)) {
      this.tablesStateIdentified.set(tableId, emptyTableStateIdentified());
    }
  }

  get tableIdentifiedProps(): TableIdentifiedProps {
    return {
      ...this.spreadsheetIdentifiedProps,
      tableId: this.tableId,
      sheetGid: this.sheetGid,
    };
  }
  protected get tableState(): TableStateIdentified {
    return Val.assert(
      this.tablesStateIdentified.get(this.tableId),
      `Identified Table state for tableId ${this.tableId}`,
    );
  }
  get fetchTargets(): FetchTargetIdentified[] {
    return this.tableState.fetchQueue.targets;
  }
  // Rule and protection fetches still need the Table's column IDs.
  get isPreppedToFetch(): boolean {
    return this.fetchTargets.length > 0 || this.rawSheet.hasGatheredFetch;
  }
  // Described by its own entry, since its sheet may record several.
  protected get tableSchema(): TableSchema {
    return TableSchema.fromTableId(this.tableId);
  }

  clearFetchTargets(): void {
    this.tableState.fetchQueue.targets = [];
  }

  private get rawSheet(): SheetRaw {
    return new SheetRaw({
      ...this.spreadsheetRawProps,
      sheetGid: this.sheetGid,
    });
  }
}
