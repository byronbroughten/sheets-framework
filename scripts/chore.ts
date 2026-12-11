// `sheets-framework chore`: runs one chore against the package's spreadsheet. See docs/how-it-runs/chore-dry-run.md.
import { fileURLToPath } from "node:url";

import type { HeldFlushRefusal } from "../src/00_Source/RawSource/HeldFlushRefusal.ts";
import type { SnapshotWriteFailure } from "../src/00_Source/RawSource/SnapshotWriteFailure.ts";
import type { DryRunHeld } from "../src/01_SpreadsheetSchema/configReaders/dryRunHeld.ts";
import type { FlushStoppedOutcome } from "../src/01_SpreadsheetSchema/configReaders/flushStoppedOutcome.ts";
import type { Chore } from "../src/chores/Chore.ts";
import type { DuplicateRowIdsRefusal } from "../src/nodeHost/DuplicateRowIdsRefusal.ts";
import type { HeldItem } from "../src/nodeHost/FlushClassifier/flushClassifierTypes.ts";
import type { GateReport as GateReportBundle } from "../src/nodeHost/GateReport.ts";
import type { NodeHost } from "../src/nodeHost/NodeHost.ts";
import type { SendSnapshot } from "../src/nodeHost/SendSnapshotTaker.ts";
import type { UpdateRequestSummary } from "../src/nodeHost/UpdateRequestSummary.ts";
import { ChoreIndex } from "./choreIndex.ts";
import { HeldFile, parseConfirmToken } from "./HeldFile.ts";
import { type HostStandIn, startNodeHost } from "./nodeHost.ts";
import { PackageConfigLoader } from "./PackageConfigLoader.ts";
import {
  importConstNamedAfterFile,
  loadPackageEndpoints,
} from "./packageLoader.ts";
import type { SheetsConfig } from "./sheetsConfig.ts";
import {
  printSnapshotNotice,
  snapshotFlags,
  SnapshotFolder,
  snapshotTarget,
} from "./SnapshotFolder.ts";

// Flags whose next argument is their value, not a chore's name.
const valueFlags: string[] = ["--confirm", ...Object.values(snapshotFlags)];

const genericHome = fileURLToPath(new URL("../src/chores/", import.meta.url));

interface ChoreRunnerProps {
  sheetsConfig: SheetsConfig;
  index: ChoreIndex;
  choreName: string | undefined;
  isSending: boolean;
  isJson: boolean;
  heldFile: HeldFile;
  snapshotFolder: SnapshotFolder;
  standIn: HostStandIn | undefined;
}

export class ChoreRunner {
  static init({
    sheetsConfig,
    argv,
    standIn,
  }: {
    sheetsConfig: SheetsConfig;
    argv: string[];
    standIn?: HostStandIn;
  }): ChoreRunner {
    const confirmToken = parseConfirmToken(argv);
    const isSending = argv.includes("--send");
    return new ChoreRunner({
      sheetsConfig,
      index: ChoreIndex.init(genericHome, sheetsConfig.choreHomes),
      // A flag's value, the token after --confirm among them, is no chore name.
      choreName: argv.find(
        (arg, index) =>
          !arg.startsWith("--") && !valueFlags.includes(argv[index - 1] ?? ""),
      ),
      isSending,
      isJson: argv.includes("--json"),
      heldFile: HeldFile.init({
        packageDir: sheetsConfig.dir,
        command: "chore",
        isSending,
        confirmToken,
      }),
      snapshotFolder: SnapshotFolder.fromArgv({
        packageDir: sheetsConfig.dir,
        argv,
        now: standIn?.now ?? (() => new Date()),
        writeFile: standIn?.writeSnapshotFile,
      }),
      standIn,
    });
  }

  readonly sheetsConfig: SheetsConfig;
  readonly index: ChoreIndex;
  readonly choreName: string | undefined;
  readonly isSending: boolean;
  readonly isJson: boolean;
  readonly heldFile: HeldFile;
  readonly snapshotFolder: SnapshotFolder;
  readonly standIn: HostStandIn | undefined;

  constructor({
    sheetsConfig,
    index,
    choreName,
    isSending,
    isJson,
    heldFile,
    snapshotFolder,
    standIn,
  }: ChoreRunnerProps) {
    this.sheetsConfig = sheetsConfig;
    this.index = index;
    this.choreName = choreName;
    this.isSending = isSending;
    this.isJson = isJson;
    this.heldFile = heldFile;
    this.snapshotFolder = snapshotFolder;
    this.standIn = standIn;
  }

  get target(): string {
    return snapshotTarget(this.sheetsConfig);
  }
  // The command the send's snapshot file names.
  get snapshotCommand(): string {
    return `chore ${this.choreName}`;
  }

  async run(): Promise<void> {
    if (this.choreName === undefined || this.choreName === "") {
      console.log(
        "Usage: npm run <app|dev>:chore <name> [-- --send [--confirm <token>]] [-- --json]",
      );
      console.log(
        "       a --send also takes [--snapshots <folder>] [--restore-script <name>]",
      );
      console.log("  no flag    preview what it would write, writing nothing");
      console.log("  --send     apply it to the live spreadsheet");
      console.log(
        "  --confirm  with --send, send what the dry run held, by its token",
      );
      console.log("  --json     preview as raw request JSON");
      console.log(
        "  --snapshots  with --send, the folder the snapshot file goes in (default .probe/snapshots)",
      );
      console.log(
        "  --restore-script  with --send, the npm script the undo line names (default restore)\n",
      );
      console.log(this.index.listing(this.sheetsConfig.dir));
      return;
    }
    // Resolved before the host starts, so a typo costs no setup.
    const modulePath = this._choreModulePath(this.choreName);
    const host = await this._startHost();
    const chore = await importConstNamedAfterFile<Chore>({
      modulePath,
      fileKind: "A chore file",
    });
    console.log(`chore: ${this.choreName} — ${chore.description}\n`);
    const { SpreadsheetNamed } =
      await import("../src/04_SpreadsheetNamed/SpreadsheetNamed.ts");
    const { HeldFlushRefusal } =
      await import("../src/00_Source/RawSource/HeldFlushRefusal.ts");
    const { DuplicateRowIdsRefusal } =
      await import("../src/nodeHost/DuplicateRowIdsRefusal.ts");
    const { SnapshotWriteFailure } =
      await import("../src/00_Source/RawSource/SnapshotWriteFailure.ts");
    let result: string | void;
    try {
      result = chore.action(SpreadsheetNamed.init(), {
        spreadsheetId: host.spreadsheetId,
      });
    } catch (error) {
      // The duplicate stop comes before the first flush, so nothing landed to snapshot.
      if (error instanceof DuplicateRowIdsRefusal) {
        await reportDuplicateRowIds(error);
        return;
      }
      if (error instanceof SnapshotWriteFailure) {
        await this._reportSnapshotStop(error, host);
        return;
      }
      // Flushes that landed before the stop still get their snapshot.
      if (!(error instanceof HeldFlushRefusal)) {
        await this._keepSnapshot(host, []);
        throw error;
      }
      await this._reportRefusal(error, host);
      await this._keepSnapshot(host, host.landedUnrestorableItems);
      return;
    }
    if (typeof result === "string" && result !== "") {
      console.log(`result: ${result}`);
    }
    const held = await this._dryRunHeld(host);
    this._report(host, held);
    if (held !== undefined) await reportHeld(held);
    if (!this.isSending) return;
    await reportSentHeld(host);
    await this._keepSnapshot(host, host.landedUnrestorableItems);
  }
  // Every send prunes the old snapshots and writes its own, held or not, then prints the undo line, leaving out the items the report marked unrestorable; a send with no flush has no snapshot.
  async _keepSnapshot(
    host: NodeHost,
    unrestorableItems: HeldItem[],
  ): Promise<void> {
    if (!this.isSending) return;
    const undo = await this.snapshotFolder.keep({
      takeSnapshot: () => host.sendSnapshot(),
      target: this.target,
      command: this.snapshotCommand,
      plan: this._planText(host),
      unrestorableItems,
    });
    printSnapshotNotice(undo);
  }
  // Before each covered flush, so no flush goes out without its undo on disk.
  _saveBeforeFlush(
    snapshot: SendSnapshot,
    summary: UpdateRequestSummary,
  ): void {
    this.snapshotFolder.saveBeforeFlush({
      target: this.target,
      command: this.snapshotCommand,
      plan: this._planText({ summary }),
      snapshot,
    });
  }
  async _startHost(): Promise<NodeHost> {
    const { standIn } = this;
    return startNodeHost({
      isDryRun: !this.isSending,
      sheetsConfig: this.sheetsConfig,
      configs:
        standIn?.configs ??
        (await PackageConfigLoader.fromSheetsConfig(
          this.sheetsConfig,
        ).loadConfigs()),
      endpoints: await loadPackageEndpoints(this.sheetsConfig),
      enteredDataGate: {
        target: this.target,
        confirmedList: this.heldFile.confirmedList,
      },
      shouldFillBlankRowIds: true,
      beforeFlush: (snapshot, summary) =>
        this._saveBeforeFlush(snapshot, summary),
      transport: standIn?.transport,
    });
  }
  _choreModulePath(choreName: string): string {
    const path = this.index.pathOf(choreName);
    if (path === undefined) {
      throw new Error(
        `No chore named "${choreName}".\n\n${this.index.listing(this.sheetsConfig.dir)}`,
      );
    }
    return path;
  }
  // Only a dry run prints the held list and its token, and writes every held item with its value to the held file; a send lists its landed flushes' held items through reportSentHeld.
  async _dryRunHeld({ heldList }: NodeHost): Promise<DryRunHeld | undefined> {
    if (this.isSending || heldList === undefined) return undefined;
    return this.heldFile.dryRunHeld({
      heldList,
      target: this.target,
      forcedTraits: [],
    });
  }
  _report({ summary }: NodeHost, held: DryRunHeld | undefined): void {
    if (summary.isEmpty) {
      console.log("\nThis chore wrote nothing.");
      return;
    }
    const heading = this.isSending
      ? "SENT — the spreadsheet was written to:"
      : "DRY RUN — nothing was written. It would send:";
    console.log(`\n${heading}\n`);
    console.log(this._planText({ summary }));
    console.log(`\n${summary.count} request(s).${this._nextStep(held)}`);
  }
  // The requests as the run prints them, which the send's snapshot file keeps as its plan.
  _planText({ summary }: Pick<NodeHost, "summary">): string {
    return this.isJson ? summary.json : summary.lines.join("\n");
  }
  // A dry run holding an item restore can't undo points at the held section's --confirm rerun instead, since a plain --send would be refused.
  _nextStep(held: DryRunHeld | undefined): string {
    if (this.isSending || held?.block?.token !== undefined) return "";
    return " Re-run with `-- --send` to apply.";
  }
  async _reportRefusal(
    refusal: HeldFlushRefusal,
    host: NodeHost,
  ): Promise<void> {
    const { heldStoppedOutcome } =
      await import("../src/01_SpreadsheetSchema/configReaders/flushStoppedOutcome.ts");
    const GateReport = await reportStopped(heldStoppedOutcome(refusal));
    await reportSentHeld(host);
    console.log(GateReport.rerunDryRunLine(`npm run chore ${this.choreName}`));
  }
  // The file written before the last landed flush already undoes every landed flush, so it isn't rewritten.
  async _reportSnapshotStop(
    failure: SnapshotWriteFailure,
    host: NodeHost,
  ): Promise<void> {
    const { snapshotStoppedOutcome } =
      await import("../src/01_SpreadsheetSchema/configReaders/flushStoppedOutcome.ts");
    await reportStopped(snapshotStoppedOutcome(failure));
    await reportSentHeld(host);
    const undo = await this.snapshotFolder.writtenUndo(
      host.landedUnrestorableItems,
    );
    if (undo !== undefined) printSnapshotNotice(undo);
  }
}

// A send's landed flushes' held items, each marked; nothing when no flush landed.
async function reportSentHeld({
  landedHeld,
}: Pick<NodeHost, "landedHeld">): Promise<void> {
  if (landedHeld === undefined) return;
  const { sentHeld } = await import("../src/nodeHost/heldGroups.ts");
  const held = sentHeld(landedHeld, []);
  if (held === undefined) return;
  const { GateReport } = await import("../src/nodeHost/GateReport.ts");
  const lines = GateReport.sentHeldSections(held);
  if (lines.length > 0) console.log(lines.join("\n"));
}

// A block per Table, built as sync's is, without its sync-only advice.
async function reportDuplicateRowIds({
  duplicates,
}: DuplicateRowIdsRefusal): Promise<void> {
  const { duplicateRowIdWords } =
    await import("../src/01_SpreadsheetSchema/configReaders/syncRunResult.ts");
  const { duplicateRowIdsStopBlock } =
    await import("../src/nodeHost/SyncRunReport/stops.ts");
  const { keepOne, choreBlankGetsOne } = duplicateRowIdWords;
  console.log(
    "\nThe send stopped before its first flush: nothing was written.",
  );
  for (const [index, stop] of duplicates.entries()) {
    const block = duplicateRowIdsStopBlock({
      stop,
      number: index + 1,
      words: {
        why: "the send writes to its tab",
        next: [`${keepOne}; ${choreBlankGetsOne}.`],
      },
    });
    console.log(`\n${block.join("\n")}`);
  }
  process.exitCode = 1;
}

async function reportHeld(held: DryRunHeld): Promise<void> {
  const { GateReport } = await import("../src/nodeHost/GateReport.ts");
  console.log(GateReport.heldSections(held).join("\n"));
}

// Prints a stopped send's result line and fails the run, returning the report for a caller's next line.
async function reportStopped(
  outcome: FlushStoppedOutcome,
): Promise<typeof GateReportBundle> {
  const { GateReport } = await import("../src/nodeHost/GateReport.ts");
  console.log(`\n${GateReport.flushStoppedLine(outcome)}`);
  process.exitCode = 1;
  return GateReport;
}

export async function runChore(
  sheetsConfig: SheetsConfig,
  argv: string[],
): Promise<void> {
  await ChoreRunner.init({ sheetsConfig, argv }).run();
}
