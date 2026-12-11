// A send's snapshot file, its undo line and the prune of old snapshots, which chore and sync call; restore reads the file back. The caller names the folder; none is the package's .probe/snapshots.
import {
  linkSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  renameSync,
  rmSync,
  statSync,
  writeFileSync,
} from "node:fs";
import { basename, join, relative, resolve } from "node:path";

import { Val } from "@byronbroughten/utils/val";

import type { HeldItem } from "../src/nodeHost/FlushClassifier/flushClassifierTypes.ts";
import type { SendSnapshot } from "../src/nodeHost/SendSnapshotTaker.ts";
import type { SheetsConfig } from "./sheetsConfig.ts";

// Each takes a value, which a runner reading its command's name must skip.
export const snapshotFlags = {
  folder: "--snapshots",
  restoreScript: "--restore-script",
} as const;

const filePrefix = "snapshot-";
const keptDays = 30;
const dayMilliseconds = 24 * 60 * 60 * 1000;
// The package's own script, for a send whose caller names no restore.
const ownRestoreScript = "restore";

// Writes a whole file's text to a path; a test's stand-in fails it.
export type SnapshotFileWriter = ({
  path,
  text,
}: {
  path: string;
  text: string;
}) => void;

export interface SnapshotFolderProps {
  dir: string;
  restoreScript: string;
  now: () => Date;
  writeFile?: SnapshotFileWriter;
}

export interface SnapshotFolderArgs {
  packageDir: string;
  argv: string[];
  now: () => Date;
  writeFile?: SnapshotFileWriter;
}

// What one send leaves in the folder: the send's plan as it printed it, and what the send changed.
export interface SnapshotFile {
  target: string;
  command: string;
  plan: string;
  snapshot: SendSnapshot;
}

// The file as written, which restore reads back.
export interface SavedSnapshotFile extends SnapshotFile {
  takenAt: string;
}

// The snapshot is taken by the folder, after the prune, so a send with none still prunes.
export interface SnapshotFolderKeepArgs extends Omit<SnapshotFile, "snapshot"> {
  takeSnapshot: () => SendSnapshot | undefined;
  // The held items the printed report already marked unrestorable, which the undo lines leave out.
  unrestorableItems: HeldItem[];
}

type SnapshotFileName = Pick<
  SavedSnapshotFile,
  "target" | "command" | "takenAt"
>;

// The file this send has written so far, which each later write rewrites in place.
interface WrittenSnapshotFile {
  path: string;
  takenAt: string;
  versionHistoryItems: HeldItem[];
}

export class SnapshotFolder {
  static init(props: SnapshotFolderProps): SnapshotFolder {
    return new SnapshotFolder(props);
  }

  readonly dir: string;
  readonly restoreScript: string;
  readonly now: () => Date;
  private writeFile: SnapshotFileWriter;
  private written: WrittenSnapshotFile | undefined;
  private hasPruned: boolean;

  constructor({ dir, restoreScript, now, writeFile }: SnapshotFolderProps) {
    this.dir = dir;
    this.restoreScript = restoreScript;
    this.now = now;
    this.writeFile =
      writeFile ??
      (({ path, text }) => {
        writeFileSync(path, text);
      });
    this.written = undefined;
    this.hasPruned = false;
  }

  // The folder and restore script a caller names in argv; a send naming none keeps its snapshot beside the held file.
  static fromArgv({
    packageDir,
    argv,
    now,
    writeFile,
  }: SnapshotFolderArgs): SnapshotFolder {
    const named = flagValue(argv, snapshotFlags.folder);
    return SnapshotFolder.init({
      // Typed from where npm was invoked, as outputShownOf reads a path.
      dir:
        named === undefined
          ? join(packageDir, ".probe", "snapshots")
          : resolve(invokedFrom(), named),
      restoreScript:
        flagValue(argv, snapshotFlags.restoreScript) ?? ownRestoreScript,
      now,
      writeFile,
    });
  }
  // Called before each flush the snapshot covers: the first creates the send's file, each later one rewrites it.
  saveBeforeFlush(file: SnapshotFile): void {
    this._pruneOnce();
    this._write(file);
  }
  // Once the send ends: prunes the old snapshots and writes this send's with its plan, returning its undo lines; a send with no snapshot returns undefined.
  async keep({
    takeSnapshot,
    target,
    command,
    plan,
    unrestorableItems,
  }: SnapshotFolderKeepArgs): Promise<string | undefined> {
    this._pruneOnce();
    const snapshot = takeSnapshot();
    if (snapshot === undefined) return undefined;
    this._write({ target, command, plan, snapshot });
    return this.writtenUndo(unrestorableItems);
  }
  // Removes the file of a send that landed nothing.
  discard(): void {
    if (this.written === undefined) return;
    rmSync(this.written.path, { force: true });
    this.written = undefined;
  }
  // The undo lines of the file the send last wrote, though a later write failed, leaving out the items the report marked unrestorable; undefined when it wrote none.
  async writtenUndo(
    unrestorableItems: HeldItem[],
  ): Promise<string | undefined> {
    if (this.written === undefined) return undefined;
    const { path, versionHistoryItems } = this.written;
    const unrestorable = new Set(unrestorableItems);
    const unmarked = versionHistoryItems.filter(
      (item) => !unrestorable.has(item),
    );
    const lines = await this._undoLines(path, unmarked);
    return lines.join("\n");
  }

  // Pruned before the send's first write, so a clock seeded far from the file times never prunes the send's own file.
  private _pruneOnce(): void {
    if (this.hasPruned) return;
    this.hasPruned = true;
    this._prune();
  }
  // Removes the snapshots older than keptDays by file time, so a seeded time ages a file with no wait.
  private _prune(): void {
    let names: string[];
    try {
      names = readdirSync(this.dir);
    } catch {
      return;
    }
    const cutoff = this.now().getTime() - keptDays * dayMilliseconds;
    for (const name of names) {
      if (!name.startsWith(filePrefix)) continue;
      const path = join(this.dir, name);
      if (statSync(path).mtimeMs < cutoff) rmSync(path);
    }
  }
  // Writes the whole file beside its path, then moves it into place, so a failed write never leaves it half-written; the first write links it, so another send's file already there is never overwritten.
  private _write({ target, command, plan, snapshot }: SnapshotFile): void {
    const { written } = this;
    const takenAt = written?.takenAt ?? this.now().toISOString();
    const path =
      written?.path ?? join(this.dir, fileNameOf({ takenAt, target, command }));
    mkdirSync(this.dir, { recursive: true });
    const contents: SavedSnapshotFile = {
      target,
      command,
      takenAt,
      plan,
      snapshot,
    };
    const partial = join(this.dir, `.${basename(path)}.partial`);
    try {
      this.writeFile({
        path: partial,
        text: `${JSON.stringify(contents, null, 2)}\n`,
      });
      if (written === undefined) {
        linkSync(partial, path);
      } else {
        renameSync(partial, path);
      }
    } finally {
      rmSync(partial, { force: true });
    }
    const { versionHistoryItems } = snapshot;
    this.written = { path, takenAt, versionHistoryItems };
  }
  // The undo line, naming the window the prune leaves it, with the held items only version history undoes that no report line marked beside it.
  private async _undoLines(
    path: string,
    versionHistoryItems: HeldItem[],
  ): Promise<string[]> {
    const { GateReport } = await import("../src/nodeHost/GateReport.ts");
    const shown = relative(invokedFrom(), path);
    return [
      `undo: npm run ${this.restoreScript} -- ${shown} (kept ${keptDays} days)`,
      ...GateReport.versionHistoryLines(versionHistoryItems),
    ];
  }
}

// A send's undo lines, or why it has none, as every runner prints them.
export function printSnapshotNotice(text: string | undefined): void {
  if (text !== undefined) console.log(`\n${text}`);
}

// The snapshot file an undo line names, a path typed from where npm was invoked.
export function readSnapshotFile(named: string): SavedSnapshotFile {
  const path = resolve(invokedFrom(), named);
  let contents: unknown;
  try {
    contents = JSON.parse(readFileSync(path, "utf8"));
  } catch (error) {
    const reason = error instanceof Error ? error.message : String(error);
    throw new Error(`Could not read the snapshot file ${named}: ${reason}`, {
      cause: error,
    });
  }
  if (!isSavedSnapshotFile(contents)) {
    throw new Error(refusalOf(named, contents));
  }
  return withTraits(contents);
}

// A file from before the snapshot held trait records has none to put back.
function withTraits(file: SavedSnapshotFile): SavedSnapshotFile {
  const { snapshot } = file;
  const { traits = [] }: Partial<SendSnapshot> = snapshot;
  return { ...file, snapshot: { ...snapshot, traits } };
}

// A file from before columns carried a tableId would list every column as not restored; one that saves cells by position would put them on the wrong rows; one without written values would refuse every cell the send overwrote as changed.
function refusalOf(named: string, contents: unknown): string {
  if (!hasSnapshotFileFields(contents)) {
    return `${named} is not a send's snapshot file.`;
  }
  if (!contents.snapshot.columns.every(hasTableId)) {
    return `${named} predates the snapshot's Table IDs, so restore can't place its columns; the spreadsheet's version history undoes that send.`;
  }
  if (!contents.snapshot.columns.every(hasRowIdCells)) {
    return `${named} predates the row-ID snapshot, which saves each cell by its row ID, so restore can't place its cells; the spreadsheet's version history undoes that send.`;
  }
  return `${named} predates the snapshot's written values, so restore can't tell a later edit from the send's own; the spreadsheet's version history undoes that send.`;
}

// The target a snapshot names: the package folder, so restore can refuse another target's file.
export function snapshotTarget(sheetsConfig: SheetsConfig): string {
  return basename(sheetsConfig.dir);
}

// The top-level fields restore reads, and a string tableId, row-ID-keyed cells and written values on every saved column, checked; the rest is as this module wrote it.
function isSavedSnapshotFile(contents: unknown): contents is SavedSnapshotFile {
  return (
    hasSnapshotFileFields(contents) &&
    contents.snapshot.columns.every(
      (column) =>
        hasTableId(column) && hasRowIdCells(column) && hasWrittenValues(column),
    )
  );
}

function hasTableId(column: unknown): boolean {
  return (
    typeof column === "object" &&
    column !== null &&
    "tableId" in column &&
    Val.is.string(column.tableId)
  );
}

// A file in the earlier format saves a column's cells as one array from the tab's first row.
function hasRowIdCells(column: unknown): boolean {
  if (typeof column !== "object" || column === null) return false;
  if (!("headValues" in column && "cellsByRowId" in column)) return false;
  if (!("cellsWithoutRowId" in column)) return false;
  const { headValues, cellsByRowId, cellsWithoutRowId } = column;
  return (
    Array.isArray(headValues) &&
    typeof cellsByRowId === "object" &&
    cellsByRowId !== null &&
    !Array.isArray(cellsByRowId) &&
    Array.isArray(cellsWithoutRowId)
  );
}

function hasWrittenValues(column: unknown): boolean {
  if (typeof column !== "object" || column === null) return false;
  if (!("writtenByRowId" in column)) return false;
  const { writtenByRowId } = column;
  return (
    typeof writtenByRowId === "object" &&
    writtenByRowId !== null &&
    !Array.isArray(writtenByRowId)
  );
}

// The fields every snapshot file has carried, a file from before the snapshot's Table IDs included.
function hasSnapshotFileFields(
  contents: unknown,
): contents is { snapshot: { columns: unknown[] } } {
  if (typeof contents !== "object" || contents === null) return false;
  if (!("target" in contents && "command" in contents)) return false;
  if (!("takenAt" in contents && "snapshot" in contents)) return false;
  const { target, command, takenAt, snapshot } = contents;
  return (
    Val.is.string(target) &&
    Val.is.string(command) &&
    Val.is.string(takenAt) &&
    typeof snapshot === "object" &&
    snapshot !== null &&
    "columns" in snapshot &&
    Array.isArray(snapshot.columns)
  );
}

function flagValue(argv: string[], flag: string): string | undefined {
  const index = argv.indexOf(flag);
  if (index === -1) return undefined;
  const value = argv[index + 1];
  if (value === undefined || value.startsWith("--")) {
    throw new Error(`${flag} takes a value.`);
  }
  return value;
}

function invokedFrom(): string {
  return process.env.INIT_CWD ?? process.cwd();
}

function fileNameOf({ takenAt, target, command }: SnapshotFileName): string {
  const stamp = takenAt.replaceAll(":", "-");
  return `${filePrefix}${stamp}-${target}-${command.replaceAll(" ", "-")}.json`;
}
