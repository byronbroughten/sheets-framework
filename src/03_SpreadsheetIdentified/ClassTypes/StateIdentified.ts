import type { RgbColor } from "../../00_Source/RawSource/RgbColor.ts";
import type {
  Value,
  ValueName,
} from "../../01_SpreadsheetSchema/configReaders/valueSchemas.ts";

// Mirrors the raw queued entry's optional pair, so a run can write either or both.
export interface CellChange<VN extends ValueName = ValueName> {
  value?: Value<VN>;
  backgroundColor?: RgbColor;
}

export interface StateIdentified {
  // The run's placement check judges against the very configs a regeneration replaces.
  isRegeneratingConfigs: boolean;
  tables: TablesStateIdentified;
}

export type TablesStateIdentified = Map<TableId, TableStateIdentified>;

export interface TableStateIdentified {
  fetchQueue: TableFetchQueueIdentified;
}

export interface TableFetchQueueIdentified {
  targets: FetchTargetIdentified[];
}

export function emptyTableStateIdentified(): TableStateIdentified {
  return { fetchQueue: { targets: [] } };
}

type TableId = string;

interface FullRowTarget {
  kind: "fullRow";
  row: number;
}
interface FullColumnTarget {
  kind: "fullDataColumn";
  column: string;
}
interface CellTarget {
  kind: "singleCell";
  row: number;
  column: string;
}

export type FetchTargetIdentified =
  | FullRowTarget
  | FullColumnTarget
  | CellTarget;
