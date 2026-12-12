// `sheets-framework restore`: puts a send's snapshot back on the package's spreadsheet. See docs/how-it-runs/chore-dry-run.md.
import type { SheetsHttpTransport } from "../src/00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import { sharedRowIdText } from "../src/01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import type { LocatedColumn } from "../src/01_SpreadsheetSchema/locatedColumn.ts";
import type {
  SnapshotColumnTypeTrait,
  SnapshotTrait,
} from "../src/01_SpreadsheetSchema/snapshotTraits.ts";
import type {
  ChangedSinceSend,
  RestoreRefusal,
  SnapshotRestore,
} from "../src/nodeHost/SendSnapshotRestorer.ts";
import type {
  ChangedCell,
  ColumnLabel,
} from "../src/nodeHost/SendSnapshotRestorer/SnapshotColumnRestorer.ts";
import { ColumnConfigsTraitRestorer } from "./ColumnConfigsTraitRestorer.ts";
import { GeneratedDir } from "./GeneratedDir.ts";
import { liveTransport } from "./nodeHost.ts";
import { loadDropdownStyleReset } from "./packageLoader.ts";
import type { SheetsConfig } from "./sheetsConfig.ts";
import {
  readSnapshotFile,
  type SavedSnapshotFile,
  snapshotTarget,
} from "./SnapshotFolder.ts";

const leaveChangedFlag = "--leave-changed";
const dropdownResetReason =
  "writing it would reset its Table's dropdown styles";
const staleConfigsHeader =
  "the column configs' header stays stale until the next bare sync";

const usage = `Usage: npm run restore -- <snapshot> [${leaveChangedFlag}]
  <snapshot>        the snapshot file a send's undo line names
  ${leaveChangedFlag}   restore every cell and column trait unchanged since
                    the send and leave the changed ones as they are, along
                    with each column type or rule whose write would reset a
                    dropdown style under dropdownStyleReset "ask"; without
                    it, any one of those stops the restore, writing nothing.
                    Rows it would write sharing a row ID stop it either way`;

// A test's stand-in for Google.
export interface RestoreStandIn {
  transport: SheetsHttpTransport;
}

interface RestoreRunnerProps {
  sheetsConfig: SheetsConfig;
  snapshotPath: string | undefined;
  shouldLeaveChanged: boolean;
  transport: SheetsHttpTransport;
}

export class RestoreRunner {
  static init({
    sheetsConfig,
    argv,
    standIn,
  }: {
    sheetsConfig: SheetsConfig;
    argv: string[];
    standIn?: RestoreStandIn;
  }): RestoreRunner {
    return new RestoreRunner({
      sheetsConfig,
      snapshotPath: argv.find((arg) => !arg.startsWith("--")),
      shouldLeaveChanged: argv.includes(leaveChangedFlag),
      transport: standIn?.transport ?? liveTransport(),
    });
  }

  readonly sheetsConfig: SheetsConfig;
  readonly snapshotPath: string | undefined;
  readonly shouldLeaveChanged: boolean;
  readonly transport: SheetsHttpTransport;

  constructor({
    sheetsConfig,
    snapshotPath,
    shouldLeaveChanged,
    transport,
  }: RestoreRunnerProps) {
    this.sheetsConfig = sheetsConfig;
    this.snapshotPath = snapshotPath;
    this.shouldLeaveChanged = shouldLeaveChanged;
    this.transport = transport;
  }

  get target(): string {
    return snapshotTarget(this.sheetsConfig);
  }

  async run(): Promise<void> {
    if (this.snapshotPath === undefined) {
      console.log(usage);
      process.exitCode = 1;
      return;
    }
    const file = this._snapshotFile(this.snapshotPath);
    console.log(
      `restore: ${this.snapshotPath} — the send of ${file.command} at ${file.takenAt}\n`,
    );
    const { SendSnapshotRestorer } =
      await import("../src/nodeHost/SendSnapshotRestorer.ts");
    const configsRestorer = ColumnConfigsTraitRestorer.read({
      path: new GeneratedDir(this.sheetsConfig.generatedDir).path.columnConfigs,
      traits: file.snapshot.traits,
    });
    const restore = SendSnapshotRestorer.init({
      spreadsheetId: this.sheetsConfig.spreadsheetId,
      transport: this.transport,
      snapshot: file.snapshot,
      dropdownStyleReset: await loadDropdownStyleReset(this.sheetsConfig),
    }).restore({
      shouldLeaveChanged: this.shouldLeaveChanged,
      fileTraits: configsRestorer.checked,
    });
    if (restore.kind === "restored") {
      configsRestorer.write();
      console.log(restoreLines(restore).join("\n"));
      return;
    }
    console.log(refusalLines(restore).join("\n"));
    process.exitCode = 1;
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

function restoreLines({
  restoredColumns,
  recreatedColumns,
  goneColumns,
  homelessRows,
  restoredTraits,
  goneTraits,
  left,
  dropdownResets,
}: SnapshotRestore): string[] {
  return [
    ...section("restored:", [
      ...restoredColumns.map(
        (column) => `  ${columnLabel(column)} (${column.rowCount} row(s))`,
      ),
      ...restoredTraits.map((trait) => `  ${traitLabel(trait)}`),
    ]),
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
      "not restored, its tab, Table or column is gone:",
      goneTraits.map((trait) => `  ${traitLabel(trait)}`),
    ),
    ...section(
      "left to the spreadsheet's version history, with no row to land on:",
      homelessRows.map((row) => `  ${columnLabel(row)}, ${row.row}`),
    ),
    ...section(leftHeading("changed since the send"), changedLines(left)),
    ...dropdownResetLines(
      leftHeading(`since ${dropdownResetReason}`),
      dropdownResets,
    ),
    ...(restoredTraits.some(({ trait }) => trait === "canBeEmpty")
      ? [staleConfigsHeader]
      : []),
  ];
}

function refusalLines(refusal: RestoreRefusal): string[] {
  const stopped = "RESTORE STOPPED, nothing written";
  if (refusal.kind === "sharedRowIds") {
    return [
      stopped,
      "rows it would write share a row ID, so a value could land on the wrong row; keep each ID on one row and run it again:",
      ...refusal.tables.flatMap(({ table, shared }) =>
        shared.map(
          (sharedRowId) => `  ${table}: ${sharedRowIdText(sharedRowId)}`,
        ),
      ),
    ];
  }
  return [
    stopped,
    ...section(
      refusedHeading(
        "changed since the send, so restoring would overwrite a later edit",
      ),
      changedLines(refusal.changed),
    ),
    ...dropdownResetLines(
      refusedHeading(dropdownResetReason),
      refusal.dropdownResets,
    ),
  ];
}

function leftHeading(reason: string): string {
  return `left as it is, ${reason}:`;
}

function refusedHeading(reason: string): string {
  return `${reason}; ${leaveChangedFlag} restores the rest and leaves these as they are:`;
}

function dropdownResetLines(
  heading: string,
  dropdownResets: SnapshotColumnTypeTrait[],
): string[] {
  if (dropdownResets.length === 0) return [];
  return [
    heading,
    ...dropdownResets.map((trait) => `  ${traitLabel(trait)}`),
    "the snapshot saves no dropdown style, so put back that Table's type or rule with its dropdown styles from the spreadsheet's version history",
  ];
}

function changedLines({
  cells,
  traits,
  formulaRows,
}: ChangedSinceSend): string[] {
  return [
    ...cells.map((cell) => `  ${changedCellLabel(cell)}`),
    ...traits.map((trait) => `  ${traitLabel(trait)}`),
    ...formulaRows.map((row) => `  ${changedCellLabel(row)}, formula`),
  ];
}

function changedCellLabel(cell: ChangedCell): string {
  return `${tableColumnLabel(cell)}, row ID ${cell.rowId}`;
}

const traitNames: Record<SnapshotTrait["trait"], string> = {
  header: "header",
  groupHeading1: "group heading 1",
  groupHeading2: "group heading 2",
  formula: "formula",
  canBeEmpty: "canBeEmpty",
  columnType: "column type and rule",
};

function traitLabel(trait: SnapshotTrait): string {
  return `${tableColumnLabel(trait)}, ${traitNames[trait.trait]}`;
}

function tableColumnLabel({
  table,
  header,
}: Pick<LocatedColumn, "table" | "header">): string {
  return `${table} › ${header}`;
}

function columnLabel({ tabTitle, header }: ColumnLabel): string {
  return `${tabTitle} › ${header}`;
}

function section(heading: string, lines: string[]): string[] {
  return lines.length === 0 ? [] : [heading, ...lines];
}

export async function runRestore(
  sheetsConfig: SheetsConfig,
  argv: string[],
): Promise<void> {
  await RestoreRunner.init({ sheetsConfig, argv }).run();
}
