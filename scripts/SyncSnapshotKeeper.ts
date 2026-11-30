import type { SyncRunResult } from "../src/01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import type { SnapshotTrait } from "../src/01_SpreadsheetSchema/snapshotTraits.ts";
import type { NodeHost } from "../src/nodeHost/NodeHost.ts";
import type { SendSnapshot } from "../src/nodeHost/SendSnapshotTaker.ts";
import type { UpdateRequestSummary } from "../src/nodeHost/UpdateRequestSummary.ts";
import {
  printSnapshotNotice,
  type SnapshotFolder,
  type SnapshotFolderKeepArgs,
} from "./SnapshotFolder.ts";
import { labelled } from "./syncLabel.ts";

const command = "sync";

export interface SyncSnapshotKeeperProps {
  snapshotFolder: SnapshotFolder;
  target: string;
  isSending: boolean;
}

// What a send prints about its snapshot: the undo lines, or why its file lacks the send's end.
export interface SnapshotNotice {
  text: string;
  isLost: boolean;
}

interface ReturnedSyncRun {
  host: NodeHost;
  result: SyncRunResult;
  plan: string;
}

// Built before the host, which calls saveBeforeFlush before each flush the snapshot covers.
export class SyncSnapshotKeeper {
  readonly snapshotFolder: SnapshotFolder;
  readonly target: string;
  readonly isSending: boolean;
  private traits: SnapshotTrait[];
  constructor({ snapshotFolder, target, isSending }: SyncSnapshotKeeperProps) {
    this.snapshotFolder = snapshotFolder;
    this.target = target;
    this.isSending = isSending;
    this.traits = [];
  }
  static init(props: SyncSnapshotKeeperProps): SyncSnapshotKeeper {
    return new SyncSnapshotKeeper(props);
  }
  // Before the send ends there is no report to print, so the requests so far are the plan.
  saveBeforeFlush(snapshot: SendSnapshot, summary: UpdateRequestSummary): void {
    this.snapshotFolder.saveBeforeFlush({
      target: this.target,
      command,
      plan: summary.lines.join("\n"),
      snapshot: this._withTraits(snapshot),
    });
  }
  // Called before the first flush, so every file the send writes holds them.
  recordTraits(traits: SnapshotTrait[]): void {
    this.traits = traits;
  }
  async keepReturned({
    host,
    result,
    plan,
  }: ReturnedSyncRun): Promise<SnapshotNotice | undefined> {
    // A send stopped before any flush landed changed nothing, though Google may have refused a flush whose file was already written.
    if (result.outcome.kind === "stoppedBeforeSending") {
      this.snapshotFolder.discard();
      return undefined;
    }
    return this._keep({ plan, takeSnapshot: () => host.sendSnapshot() });
  }
  // Flushes that landed before a throw still get their snapshot; with no report to print, the requests are the plan.
  async keepThrown(host: NodeHost): Promise<void> {
    const plan = host.summary.lines.join("\n");
    const notice = await this._keep({
      plan,
      takeSnapshot: () => host.sendSnapshot(),
    });
    if (notice !== undefined) printSnapshotNotice(`${plan}\n\n${notice.text}`);
  }
  // Every send prunes the old snapshots and writes its own, held or not; a dry run keeps none.
  private async _keep({
    plan,
    takeSnapshot,
  }: Pick<SnapshotFolderKeepArgs, "plan" | "takeSnapshot">): Promise<
    SnapshotNotice | undefined
  > {
    if (!this.isSending) return undefined;
    try {
      const undo = await this.snapshotFolder.keep({
        takeSnapshot: () => this._withTraitsIfAny(takeSnapshot()),
        target: this.target,
        command,
        plan,
      });
      if (undo === undefined) return undefined;
      return { text: undo, isLost: false };
    } catch (error) {
      return this._lostEnd(error.message);
    }
  }
  private _withTraits(snapshot: SendSnapshot): SendSnapshot {
    return { ...snapshot, traits: this.traits };
  }
  // A send that changed only the generated configs, such as an emptyValueAllowed, flushed nothing yet still has a trait to undo.
  private _withTraitsIfAny(
    snapshot: SendSnapshot | undefined,
  ): SendSnapshot | undefined {
    if (snapshot !== undefined) return this._withTraits(snapshot);
    if (this.traits.length === 0) return undefined;
    return this._withTraits({
      columns: [],
      traits: [],
      versionHistoryItems: [],
    });
  }
  // The file written before the last flush still undoes every landed flush, so its undo line still prints.
  private async _lostEnd(reason: string): Promise<SnapshotNotice> {
    const lost = labelled(
      `the snapshot file couldn't be rewritten once the send ended, so it lacks the run's plan: ${reason}`,
    );
    const undo = await this.snapshotFolder.writtenUndo();
    const text = undo === undefined ? lost : `${lost}\n${undo}`;
    return { text, isLost: true };
  }
}
