// Every send's snapshot file, named here, and the prune of old snapshots, which chore and sync call; restore reads the file back. The caller names the folder; none is the package's .probe/snapshots, which git ignores.
import { readdirSync, readFileSync, rmSync, statSync } from "node:fs";
import { basename, join, resolve } from "node:path";

import { Val } from "@byronbroughten/utils/val";

import type { SendSnapshot } from "../src/nodeHost/SendSnapshotTaker.ts";
import { SendSnapshotFile } from "./SendSnapshotFile.ts";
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

export interface SnapshotFolderProps {
  dir: string;
  restoreScript: string;
  now: () => Date;
}

export interface SnapshotFolderArgs {
  packageDir: string;
  argv: string[];
  now: () => Date;
}

// What one send leaves in the folder, which restore reads back: the report the run printed, blank until the run ends, what the send changed, and the day the prune removes it.
export interface SavedSnapshotFile {
  target: string;
  command: string;
  takenAt: string;
  keptUntil: string;
  plan: string;
  snapshot: SendSnapshot;
}

export type SnapshotFileOpening = Pick<SavedSnapshotFile, "target" | "command">;

type SnapshotFileName = Pick<
  SavedSnapshotFile,
  "target" | "command" | "takenAt"
>;

export class SnapshotFolder {
  readonly dir: string;
  readonly restoreScript: string;
  readonly now: () => Date;
  constructor({ dir, restoreScript, now }: SnapshotFolderProps) {
    this.dir = dir;
    this.restoreScript = restoreScript;
    this.now = now;
  }
  static init(props: SnapshotFolderProps): SnapshotFolder {
    return new SnapshotFolder(props);
  }
  // The folder and restore script a caller names in argv; a send naming none keeps its snapshot beside the held file.
  static fromArgv({
    packageDir,
    argv,
    now,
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
    });
  }
  // Prunes the old snapshots and names this send's file, which its first flush writes.
  open({ target, command }: SnapshotFileOpening): SendSnapshotFile {
    this._prune();
    const now = this.now();
    const takenAt = now.toISOString();
    return SendSnapshotFile.init({
      path: join(this.dir, fileNameOf({ takenAt, target, command })),
      dir: this.dir,
      heading: {
        target,
        command,
        takenAt,
        keptUntil: new Date(
          now.getTime() + keptDays * dayMilliseconds,
        ).toISOString(),
      },
      keptDays,
      restoreScript: this.restoreScript,
      invokedFrom: invokedFrom(),
    });
  }
  // The path of the target's newest snapshot by the time its send took it; undefined when the folder holds none of the target's.
  newestPath(target: string): string | undefined {
    let names: string[];
    try {
      names = readdirSync(this.dir);
    } catch {
      return undefined;
    }
    const taken = names.flatMap((name) => {
      if (!name.startsWith(filePrefix)) return [];
      const path = join(this.dir, name);
      const takenAt = takenAtOf(path, target);
      return takenAt === undefined ? [] : [{ path, takenAt }];
    });
    return taken.toSorted((a, b) => b.takenAt.localeCompare(a.takenAt))[0]
      ?.path;
  }
  // Removes the snapshots older than 30 days by file time, so a seeded time ages a file with no wait.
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
    throw new Error(
      `Could not read the snapshot file ${named}: ${error.message}`,
    );
  }
  if (!isSavedSnapshotFile(contents)) {
    throw new Error(refusalOf(named, contents));
  }
  return contents;
}

// A file from before cells were keyed by row ID holds its values by position, which restore no longer matches.
function refusalOf(named: string, contents: unknown): string {
  if (!hasSnapshotFileFields(contents)) {
    return `${named} is not a send's snapshot file.`;
  }
  return `${named} predates the snapshot's row-ID keys, so restore can't place its cells; the spreadsheet's version history undoes that send.`;
}

// When a snapshot file of the target was taken, ISO-formatted so times compare as text; undefined for another target's file or one that isn't a snapshot.
function takenAtOf(path: string, target: string): string | undefined {
  let contents: unknown;
  try {
    contents = JSON.parse(readFileSync(path, "utf8"));
  } catch {
    return undefined;
  }
  if (!hasSnapshotFileFields(contents)) return undefined;
  return contents.target === target ? contents.takenAt : undefined;
}

// The target a snapshot names: the package folder, so restore can refuse another target's file.
export function snapshotTarget(sheetsConfig: SheetsConfig): string {
  return basename(sheetsConfig.dir);
}

// The top-level fields restore reads, and a string tableId and a cells list on every saved column, checked; the rest is as this module wrote it.
function isSavedSnapshotFile(contents: unknown): contents is SavedSnapshotFile {
  return (
    hasSnapshotFileFields(contents) &&
    contents.snapshot.columns.every(
      (column) =>
        typeof column === "object" &&
        column !== null &&
        "tableId" in column &&
        Val.is.string(column.tableId) &&
        "cells" in column &&
        Array.isArray(column.cells),
    )
  );
}

// The fields every snapshot file has carried, a file from before the snapshot's row-ID keys included.
function hasSnapshotFileFields(contents: unknown): contents is {
  target: string;
  takenAt: string;
  snapshot: { columns: unknown[] };
} {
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
    "versionHistoryItems" in snapshot &&
    Array.isArray(snapshot.columns) &&
    Array.isArray(snapshot.versionHistoryItems)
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
