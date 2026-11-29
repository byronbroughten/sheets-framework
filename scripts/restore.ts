// `sheets-framework restore`: puts a send's snapshot back on the package's spreadsheet. See docs/how-it-runs/chore-dry-run.md.
import type { SheetsHttpTransport } from "../src/00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type { SheetValue } from "../src/00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import { duplicateRowIds } from "../src/01_SpreadsheetSchema/duplicateRowIds.ts";
import type { SnapshotAfter } from "../src/nodeHost/flushSnapshotPlan.ts";
import type { SnapshotRestore } from "../src/nodeHost/SendSnapshotRestorer.ts";
import type {
  ChangedCell,
  ColumnLabel,
} from "../src/nodeHost/SendSnapshotRestorer/SnapshotColumnRestorer.ts";
import { liveTransport } from "./nodeHost.ts";
import { pauseThread, retriedReads, type RetryClock } from "./retriedReads.ts";
import type { SheetsConfig } from "./sheetsConfig.ts";
import {
  readSnapshotFile,
  type SavedSnapshotFile,
  snapshotFlags,
  SnapshotFolder,
  snapshotTarget,
} from "./SnapshotFolder.ts";

const restoreFlags = {
  last: "--last",
  leaveChanged: "--leave-changed",
} as const;

const usage = `Usage: npm run restore -- <snapshot> | ${restoreFlags.last} [${snapshotFlags.folder} <folder>] [${restoreFlags.leaveChanged}]
  <snapshot>  the snapshot file a send's undo line names
  ${restoreFlags.last}  the newest snapshot of this target in the snapshot folder, the one sends without ${snapshotFlags.folder} keep theirs in by default
  ${restoreFlags.leaveChanged}  restore every cell unchanged since the send, and leave the changed ones as they are`;

// A test's stand-ins for Google, and for the clock a retried read waits on.
export interface RestoreStandIn extends Partial<RetryClock> {
  transport: SheetsHttpTransport;
}

// The file the command names, or the folder whose newest snapshot --last restores.
type SnapshotSource =
  | { kind: "named"; path: string }
  | { kind: "last"; folder: SnapshotFolder }
  | { kind: "none" };

interface RestoreRunnerProps {
  sheetsConfig: SheetsConfig;
  source: SnapshotSource;
  isLeavingChanged: boolean;
  transport: SheetsHttpTransport;
}

export class RestoreRunner {
  readonly sheetsConfig: SheetsConfig;
  readonly source: SnapshotSource;
  readonly isLeavingChanged: boolean;
  readonly transport: SheetsHttpTransport;
  constructor({
    sheetsConfig,
    source,
    isLeavingChanged,
    transport,
  }: RestoreRunnerProps) {
    this.sheetsConfig = sheetsConfig;
    this.source = source;
    this.isLeavingChanged = isLeavingChanged;
    this.transport = transport;
  }
  static init(
    sheetsConfig: SheetsConfig,
    argv: string[],
    standIn?: RestoreStandIn,
  ): RestoreRunner {
    return new RestoreRunner({
      sheetsConfig,
      source: snapshotSourceOf(sheetsConfig, argv),
      isLeavingChanged: argv.includes(restoreFlags.leaveChanged),
      transport: retriedReads(standIn?.transport ?? liveTransport(), {
        now: standIn?.now ?? (() => new Date()),
        pause: standIn?.pause ?? pauseThread,
      }),
    });
  }
  get target(): string {
    return snapshotTarget(this.sheetsConfig);
  }
  async run(): Promise<void> {
    const snapshotPath = this._snapshotPath();
    if (snapshotPath === undefined) {
      process.exitCode = 1;
      return;
    }
    const file = this._snapshotFile(snapshotPath);
    console.log(
      `restore: ${snapshotPath} — the send of ${file.command} at ${file.takenAt}\n`,
    );
    const { SendSnapshotRestorer } =
      await import("../src/nodeHost/SendSnapshotRestorer.ts");
    const restore = SendSnapshotRestorer.init({
      spreadsheetId: this.sheetsConfig.spreadsheetId,
      transport: this.transport,
      snapshot: file.snapshot,
      isLeavingChanged: this.isLeavingChanged,
    }).restore();
    console.log(restoreLines(restore).join("\n"));
    if (restore.kind !== "restored") process.exitCode = 1;
  }
  // Undefined, with why printed, when the command names no file or --last finds none.
  _snapshotPath(): string | undefined {
    const { source } = this;
    if (source.kind === "named") return source.path;
    if (source.kind === "none") {
      console.log(usage);
      return undefined;
    }
    const path = source.folder.newestPath(this.target);
    if (path === undefined) {
      console.log(
        `restore ${restoreFlags.last}: ${source.folder.dir} holds no snapshot of ${this.target}'s spreadsheet.`,
      );
    }
    return path;
  }
  // A snapshot of another target's spreadsheet would land on the wrong one.
  _snapshotFile(path: string): SavedSnapshotFile {
    const file = readSnapshotFile(path);
    if (file.target !== this.target) {
      throw new Error(
        `${path} is a snapshot of ${file.target}'s spreadsheet, not ${this.target}'s.`,
      );
    }
    return file;
  }
}

// The first argument that is neither a flag nor a flag's value names the file.
function snapshotSourceOf(
  sheetsConfig: SheetsConfig,
  argv: string[],
): SnapshotSource {
  if (argv.includes(restoreFlags.last)) {
    const folder = SnapshotFolder.fromArgv({
      packageDir: sheetsConfig.dir,
      argv,
      now: () => new Date(),
    });
    return { kind: "last", folder };
  }
  const path = argv.find(
    (arg, index) =>
      !arg.startsWith("--") && argv[index - 1] !== snapshotFlags.folder,
  );
  return path === undefined ? { kind: "none" } : { kind: "named", path };
}

function restoreLines(restore: SnapshotRestore): string[] {
  if (restore.kind === "duplicateRowIds") {
    return [
      "RESTORE STOPPED — nothing was written. Two or more rows hold each of these row IDs, so restore can't tell which row a saved value belongs on:",
      ...restore.duplicateRowIds.map(
        ({ tabTitle, table, rowId, sheetRows }) =>
          `  ${tabTitle} › ${table} › ${rowId} (rows ${sheetRows.join(", ")})`,
      ),
      duplicateRowIds.restoreFixLine("rerun the restore"),
    ];
  }
  if (restore.kind === "changedCells") {
    return [
      "RESTORE STOPPED — nothing was written. These cells changed since the send, and restoring them would overwrite the change:",
      ...restore.changedCells.map(changedCellLine),
      `Rerun with ${restoreFlags.leaveChanged} to restore the rest and leave these as they are.`,
    ];
  }
  const {
    restoredColumns,
    recreatedColumns,
    goneColumns,
    homelessRows,
    leftCells,
  } = restore;
  return [
    ...section(
      "restored:",
      restoredColumns.map(
        (column) => `  ${columnLabel(column)} (${column.rowCount} row(s))`,
      ),
    ),
    ...section(
      "recreated, its column type, data validation and number format left to the spreadsheet's version history:",
      recreatedColumns.map((column) => `  ${columnLabel(column)}`),
    ),
    ...section(
      "not restored, its tab or Table is gone:",
      goneColumns.map(
        (column) => `  ${columnLabel(column)} (${column.columnId})`,
      ),
    ),
    ...section(
      "left to the spreadsheet's version history, with no row to land on:",
      homelessRows.map((row) => `  ${columnLabel(row)}, ${row.row}`),
    ),
    ...section(
      "left as they are, changed since the send:",
      leftCells.map(changedCellLine),
    ),
  ];
}

function columnLabel({ tabTitle, header }: ColumnLabel): string {
  return `${tabTitle} › ${header}`;
}

function changedCellLine(cell: ChangedCell): string {
  const { rowId, sheetRow, sent, now } = cell;
  return `  ${columnLabel(cell)}, row ID ${rowId} (row ${sheetRow}): the send left ${sentLabel(sent)}, it holds ${valueLabel(now)} now`;
}

function sentLabel(sent: SnapshotAfter): string {
  switch (sent.kind) {
    case "value":
      return valueLabel(sent.value);
    case "deleted":
      return "nothing, deleting the cell";
    case "unknown":
      return "a value its requests don't show";
    default: {
      const exhaustive: never = sent;
      throw new Error(`Unknown snapshot after: ${JSON.stringify(exhaustive)}`);
    }
  }
}

function valueLabel(value: SheetValue): string {
  if (value === "") return "a blank";
  return typeof value === "string" ? `"${value}"` : String(value);
}

function section(heading: string, lines: string[]): string[] {
  return lines.length === 0 ? [] : [heading, ...lines];
}

export async function runRestore(
  sheetsConfig: SheetsConfig,
  argv: string[],
): Promise<void> {
  await RestoreRunner.init(sheetsConfig, argv).run();
}
