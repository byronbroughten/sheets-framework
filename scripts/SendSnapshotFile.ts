import { mkdirSync, rmSync, writeFileSync } from "node:fs";
import { relative } from "node:path";

import type { SendSnapshot } from "../src/nodeHost/SendSnapshotTaker.ts";
import type { SavedSnapshotFile } from "./SnapshotFolder.ts";

export interface SendSnapshotFileProps {
  path: string;
  dir: string;
  target: string;
  command: string;
  takenAt: string;
  keptUntil: string;
  keptDays: number;
  restoreScript: string;
  // Where npm was invoked, which the undo line's path is typed from.
  invokedFrom: string;
}

// One send's snapshot file: rewritten before each flush, so no flush goes out without its undo, and given the run's printed report once the run ends.
export class SendSnapshotFile {
  readonly path: string;
  private dir: string;
  private target: string;
  private command: string;
  private takenAt: string;
  private keptUntil: string;
  private keptDays: number;
  private restoreScript: string;
  private invokedFrom: string;
  private snapshot: SendSnapshot | undefined;
  constructor(props: SendSnapshotFileProps) {
    this.path = props.path;
    this.dir = props.dir;
    this.target = props.target;
    this.command = props.command;
    this.takenAt = props.takenAt;
    this.keptUntil = props.keptUntil;
    this.keptDays = props.keptDays;
    this.restoreScript = props.restoreScript;
    this.invokedFrom = props.invokedFrom;
    this.snapshot = undefined;
  }
  static init(props: SendSnapshotFileProps): SendSnapshotFile {
    return new SendSnapshotFile(props);
  }
  // Before a flush: a write that fails throws, so the host sends nothing.
  write(snapshot: SendSnapshot): this {
    try {
      this._save(snapshot, "");
    } catch (error) {
      throw new Error(
        `STOPPED before a flush: the send snapshot couldn't be written to ${this._shownPath}, so nothing more was sent: ${error.message}`,
      );
    }
    this.snapshot = snapshot;
    return this;
  }
  // The run's report goes in beside the last flush's snapshot; undefined when no flush wrote the file.
  async finish(plan: string): Promise<string | undefined> {
    const { snapshot } = this;
    if (snapshot === undefined) return undefined;
    this._save(snapshot, plan);
    return (await this._undoLines(snapshot)).join("\n");
  }
  // The one phrase for a finish that failed after the flushes, whose snapshots the file already holds.
  unfinishedText(what: string, message: string): string {
    return `${what} didn't reach the send snapshot ${this.path}, which still holds what the send changed: ${message}`;
  }
  // A send none of whose flushes landed changed nothing, so it leaves no snapshot behind.
  discard(): void {
    if (this.snapshot === undefined) return;
    rmSync(this.path, { force: true });
    this.snapshot = undefined;
  }
  private _save(snapshot: SendSnapshot, plan: string): void {
    mkdirSync(this.dir, { recursive: true });
    const contents: SavedSnapshotFile = {
      target: this.target,
      command: this.command,
      takenAt: this.takenAt,
      keptUntil: this.keptUntil,
      plan,
      snapshot,
    };
    // Another send's file is never overwritten.
    writeFileSync(this.path, `${JSON.stringify(contents, null, 2)}\n`, {
      flag: this.snapshot === undefined ? "wx" : "w",
    });
  }
  // The undo line, naming how long restore can undo the send, with the held items only version history undoes beside it.
  private async _undoLines(snapshot: SendSnapshot): Promise<string[]> {
    const { GateReport } = await import("../src/nodeHost/GateReport.ts");
    const until = this.keptUntil.slice(0, "yyyy-mm-dd".length);
    return [
      `undo: npm run ${this.restoreScript} -- ${this._shownPath}  (restorable for ${this.keptDays} days, until ${until})`,
      ...GateReport.versionHistoryLines(snapshot.versionHistoryItems),
    ];
  }
  private get _shownPath(): string {
    return relative(this.invokedFrom, this.path);
  }
}
