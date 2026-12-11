import { Val } from "@byronbroughten/utils/val";

import {
  type GoogleBatchUpdateResponse,
  type GoogleRequest,
  GoogleSheetsAPI,
  type SheetsHttpTransport,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import { installRawSource } from "../00_Source/RawSource/installedRawSource.ts";
import { SnapshotWriteFailure } from "../00_Source/RawSource/SnapshotWriteFailure.ts";
import {
  type Configs,
  installConfigs,
} from "../01_SpreadsheetSchema/configReaders/configRegister.ts";
import type { PlannedTrait } from "../01_SpreadsheetSchema/snapshotTraits.ts";
import type { DuplicateRowIds } from "../05_Operators/RowIdsOperator.ts";
import type { Endpoints } from "../06_API/Endpoints.ts";
import { installEndpoints } from "../06_API/feedbackColumnIds.ts";
import { fillBlankRowIds, refuseWrittenDuplicates } from "./blankRowIdFill.ts";
import {
  EnteredDataGate,
  type EnteredDataGateProps,
  type HeldList,
} from "./EnteredDataGate.ts";
import type { HeldItem } from "./FlushClassifier/flushClassifierTypes.ts";
import type { HeldFlushes } from "./heldGroups.ts";
import { type SendSnapshot, SendSnapshotTaker } from "./SendSnapshotTaker.ts";
import { UpdateRequestSummary } from "./UpdateRequestSummary.ts";

export interface NodeHostProps {
  configs: Configs;
  // The app's map; absent, only the framework's own endpoints are installed.
  endpoints?: Endpoints;
  spreadsheetId: string;
  transport: SheetsHttpTransport;
  isDryRun: boolean;
  log: (message: string) => void;
  // Sync and chores pass one; without it, every flush goes out unclassified.
  enteredDataGate?: EnteredDataGateProps;
  // A chore's send sets it; sync fills its own IDs, so leaves it out.
  shouldFillBlankRowIds?: boolean;
  // Saves the send's snapshot, every covered flush so far, before each covered flush goes out; a throw stops the send before that flush.
  beforeFlush?: BeforeFlush;
}

// The snapshot as it stands before a flush, with every request the run produced so far, its own included.
export type BeforeFlush = (
  snapshot: SendSnapshot,
  summary: UpdateRequestSummary,
) => void;

// The framework's second host — Sheets only, in Node. See docs/how-it-runs/node-host.md.
export class NodeHost {
  static init(props: NodeHostProps): NodeHost {
    return new NodeHost(props);
  }

  readonly configs: Configs;
  private endpoints: Endpoints;
  readonly spreadsheetId: string;
  readonly isDryRun: boolean;
  private enteredDataGate: EnteredDataGate | undefined;
  private transport: SheetsHttpTransport;
  private log: (message: string) => void;
  private sentRequests: GoogleRequest[];
  private sendSnapshotTaker: SendSnapshotTaker;
  private shouldFillBlankRowIds: boolean;
  private beforeFlush: BeforeFlush | undefined;
  private flushCount: number;
  // Set while the first flush's fill runs, so its own flush is caught here rather than sent.
  private fillRequests: GoogleRequest[] | undefined;

  constructor(props: NodeHostProps) {
    this.configs = props.configs;
    this.endpoints = props.endpoints ?? {};
    this.spreadsheetId = props.spreadsheetId;
    this.isDryRun = props.isDryRun;
    this.enteredDataGate = gateFor(props.enteredDataGate);
    this.transport = props.transport;
    this.log = props.log;
    this.sentRequests = [];
    this.sendSnapshotTaker = SendSnapshotTaker.init({
      spreadsheetId: props.spreadsheetId,
      transport: props.transport,
    });
    this.shouldFillBlankRowIds = props.shouldFillBlankRowIds ?? false;
    this.beforeFlush = props.beforeFlush;
    this.flushCount = 0;
    this.fillRequests = undefined;
  }

  get googleSheetsAPI(): GoogleSheetsAPI {
    return GoogleSheetsAPI.initHttp({
      spreadsheetId: this.spreadsheetId,
      transport: this.transport,
      reportRead: (read) => this.enteredDataGate?.integrateRead(read),
      gateFlush: (requests, send) => this._gateFlush(requests, send),
    });
  }
  // Every request the run produced, sent or withheld by the dry run.
  get summary(): UpdateRequestSummary {
    return new UpdateRequestSummary({ requests: this.sentRequests });
  }
  // Every flush's held items and their token; undefined when the host has no gate.
  get heldList(): HeldList | undefined {
    return this.enteredDataGate?.heldList;
  }
  // The landed flushes' held items, which a send's report lists; undefined when the host has no gate.
  get landedHeld(): HeldFlushes | undefined {
    return this.enteredDataGate?.landedHeld;
  }
  // The landed held items restore can't undo, which the report marks unrestorable and the undo lines leave out.
  get landedUnrestorableItems(): HeldItem[] {
    return this.landedHeld?.unrestorableFlushes.flat() ?? [];
  }

  ensureGlobals(): this {
    const globals = globalThis as Record<string, unknown>;
    globals.Logger = { log: this.log };
    installConfigs(this.configs);
    installEndpoints(this.endpoints);
    installRawSource(this.googleSheetsAPI);
    return this;
  }
  // Sync plans its column traits before the first flush, which reads each formula column's rows.
  planSnapshotTraits(traits: PlannedTrait[]): this {
    this.sendSnapshotTaker.planTraits(traits);
    return this;
  }
  // What the send's held items changed, read just before each flush that held them; undefined when no flush went out and no trait was planned.
  sendSnapshot(): SendSnapshot | undefined {
    if (this.enteredDataGate === undefined) return undefined;
    return this.sendSnapshotTaker.finished(this.enteredDataGate.cellWrites);
  }
  // The same once the send has ended, with a read of each changed column type's number formats as the send left them.
  endedSendSnapshot(): SendSnapshot | undefined {
    if (this.enteredDataGate === undefined) return undefined;
    this.sendSnapshotTaker.fetchFormatsAfter();
    return this.sendSnapshot();
  }

  private _gateFlush(
    requests: GoogleRequest[],
    send: (requests: GoogleRequest[]) => GoogleBatchUpdateResponse,
  ): GoogleBatchUpdateResponse {
    if (this.fillRequests !== undefined) {
      this.fillRequests.push(...requests);
      return {};
    }
    const fill = this._firstFlushFill(requests);
    const flushRequests = [...fill, ...requests];
    this.flushCount += 1;
    this.sentRequests.push(...flushRequests);
    const gate = this.enteredDataGate;
    gate?.classify({ requests, fill });
    if (this.isDryRun) return {};
    // The fill's replies come off the front, so the caller's line up with its own requests.
    if (gate === undefined) {
      return withoutLeadingReplies(send(flushRequests), fill.length);
    }
    // The gate calls this only once a token covers the flush, so a refused flush takes no snapshot.
    return gate.flush(() => {
      this.sendSnapshotTaker.capture(gate.snapshotPlan, flushRequests);
      this._saveSnapshot(gate);
      return withoutLeadingReplies(send(flushRequests), fill.length);
    });
  }
  // Prepended, so its row positions are the ones read before the flush's own inserts shift them.
  private _firstFlushFill(requests: GoogleRequest[]): GoogleRequest[] {
    if (!this.shouldFillBlankRowIds || this.flushCount > 0) return [];
    const fill: GoogleRequest[] = [];
    this.fillRequests = fill;
    let duplicates: DuplicateRowIds[];
    try {
      duplicates = fillBlankRowIds();
    } finally {
      this.fillRequests = undefined;
    }
    // A dry run still reads the ID columns, since the read names held rows by row ID and the send's token must match.
    if (this.isDryRun) return [];
    refuseWrittenDuplicates(duplicates, requests);
    return fill;
  }
  // No flush goes out without its undo saved, so a failed save stops the send here.
  private _saveSnapshot(gate: EnteredDataGate): void {
    if (this.beforeFlush === undefined) return;
    const snapshot = Val.assert(this.sendSnapshot(), "the send's snapshot");
    try {
      this.beforeFlush(snapshot, this.summary);
    } catch (error) {
      const reason = error instanceof Error ? error.message : String(error);
      throw new SnapshotWriteFailure({
        landedFlushes: gate.landedFlushCount,
        reason,
      });
    }
  }
}

function gateFor(
  props: EnteredDataGateProps | undefined,
): EnteredDataGate | undefined {
  if (props === undefined) return undefined;
  return EnteredDataGate.init(props);
}

function withoutLeadingReplies(
  response: GoogleBatchUpdateResponse,
  count: number,
): GoogleBatchUpdateResponse {
  if (count === 0 || response.replies === undefined) return response;
  return { ...response, replies: response.replies.slice(count) };
}
