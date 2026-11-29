import type { SyncRunResult } from "../src/01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import type { NodeHost } from "../src/nodeHost/NodeHost.ts";
import type { SendSnapshotFile } from "./SendSnapshotFile.ts";
import { printSnapshotNotice } from "./SnapshotFolder.ts";
import { labelled } from "./syncLabel.ts";

export interface SyncSnapshotKeeperProps {
  host: NodeHost;
  // Undefined on a dry run, which keeps none.
  snapshotFile: SendSnapshotFile | undefined;
}

// What a send prints about its snapshot: the undo lines, or why the run's report didn't reach the file.
export interface SnapshotNotice {
  text: string;
  isLost: boolean;
}

interface ReturnedSyncRun {
  result: SyncRunResult;
  plan: string;
}

// Puts the run's report in the snapshot file each flush already wrote, once the run ends.
export class SyncSnapshotKeeper {
  readonly host: NodeHost;
  readonly snapshotFile: SendSnapshotFile | undefined;
  constructor({ host, snapshotFile }: SyncSnapshotKeeperProps) {
    this.host = host;
    this.snapshotFile = snapshotFile;
  }
  static init(props: SyncSnapshotKeeperProps): SyncSnapshotKeeper {
    return new SyncSnapshotKeeper(props);
  }
  // A send stopped before any flush landed changed nothing, though a flush Google refused already wrote its snapshot.
  async keepReturned({
    result,
    plan,
  }: ReturnedSyncRun): Promise<SnapshotNotice | undefined> {
    if (result.outcome.kind === "stoppedBeforeSending") {
      this.snapshotFile?.discard();
      return undefined;
    }
    return this._finish(plan);
  }
  // Flushes that landed before a throw keep their snapshot; with no report to print, the requests are the plan.
  async keepThrown(): Promise<void> {
    const plan = this.host.summary.lines.join("\n");
    const notice = await this._finish(plan);
    if (notice !== undefined) printSnapshotNotice(`${plan}\n\n${notice.text}`);
  }
  private async _finish(plan: string): Promise<SnapshotNotice | undefined> {
    const { snapshotFile } = this;
    if (snapshotFile === undefined) return undefined;
    try {
      const undo = await snapshotFile.finish(plan);
      if (undo === undefined) return undefined;
      return { text: undo, isLost: false };
    } catch (error) {
      // The send is already out, and each flush's snapshot with it, so only the report is lost.
      const text = labelled(
        snapshotFile.unfinishedText("the run's report", error.message),
      );
      return { text, isLost: true };
    }
  }
}
