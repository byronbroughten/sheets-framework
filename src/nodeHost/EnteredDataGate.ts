import type {
  GoogleBatchUpdateResponse,
  GoogleRequest,
  SheetsHttpRead,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import { HeldFlushRefusal } from "../00_Source/RawSource/HeldFlushRefusal.ts";
import {
  defaultDropdownStyleReset,
  type DropdownStyleReset,
} from "../00_Source/RawSource/RawSource.ts";
import type { ForcedTrait } from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import { FlushClassifier } from "./FlushClassifier.ts";
import type { HeldItem } from "./FlushClassifier/flushClassifierTypes.ts";
import {
  type JudgedReads,
  judgedReadsOf,
} from "./FlushClassifier/judgedReads.ts";
import { SendCellWrites } from "./FlushClassifier/SendCellWrites.ts";
import {
  type FlushSnapshotPlan,
  flushSnapshotPlan,
} from "./flushSnapshotPlan.ts";
import type { HeldFlushes } from "./heldGroups.ts";
import { ReadsBeforeFlush } from "./ReadsBeforeFlush.ts";

// Every flush's held items in flush order, a free flush's empty list included, and the token binding them to a target, which hashes only the flushes.
export interface HeldList extends HeldFlushes {
  token: string;
}

// The token a send was given, and the dry run's flushes loaded back from its held file; undefined flushes when that file was missing or unreadable.
// Unknown items, since the gate only hashes and compares them, so an edited file reads as mismatched.
export interface ConfirmedList {
  token: string;
  flushes: unknown[][] | undefined;
}

export interface EnteredDataGateProps {
  target: string;
  // Undefined when the send was given no token.
  confirmedList: ConfirmedList | undefined;
  // Undefined when the app sets none.
  dropdownStyleReset: DropdownStyleReset | undefined;
  // Injected by the Node half, since src/ takes no Node API.
  hash: (input: string) => string;
  // What a sync --force forces; only the send snapshot reads them, so a forced send needs no token.
  forcedTraits?: ForcedTrait[];
}

// ADR 0034: holds each flush the classifier holds until a hash-bound token covers it; the host withholds a dry run's flushes.
export class EnteredDataGate {
  private target: string;
  private confirmedList: ConfirmedList | undefined;
  private dropdownStyleReset: DropdownStyleReset;
  private hash: (input: string) => string;
  private forcedTraits: ForcedTrait[];
  private reads: SheetsHttpRead[];
  private readonly sendCellWrites: SendCellWrites;
  private judgedReads: JudgedReads;
  private flushes: HeldItem[][];
  private versionHistoryItems: HeldItem[][];
  private landedFlushes: number;
  private latestSnapshotPlan: FlushSnapshotPlan;
  constructor(props: EnteredDataGateProps) {
    this.target = props.target;
    this.confirmedList = props.confirmedList;
    this.dropdownStyleReset =
      props.dropdownStyleReset ?? defaultDropdownStyleReset;
    this.hash = props.hash;
    this.forcedTraits = props.forcedTraits ?? [];
    this.reads = [];
    this.sendCellWrites = new SendCellWrites();
    this.judgedReads = judgedReadsOf([], this.sendCellWrites);
    this.flushes = [];
    this.versionHistoryItems = [];
    this.landedFlushes = 0;
    this.latestSnapshotPlan = {
      columns: [],
      reads: new ReadsBeforeFlush(
        this.judgedReads.reads,
        this.judgedReads.tracker.copy(),
      ),
      versionHistoryItems: [],
      landedEventCount: 0,
    };
  }
  static init(props: EnteredDataGateProps): EnteredDataGate {
    return new EnteredDataGate(props);
  }
  get heldList(): HeldList {
    return {
      token: this._tokenFor(this.flushes),
      flushes: this.flushes,
      versionHistoryItems: this.versionHistoryItems,
    };
  }
  // What the send snapshot reads before the flush classify last judged goes out.
  get snapshotPlan(): FlushSnapshotPlan {
    return this.latestSnapshotPlan;
  }
  // What the landed flushes wrote and moved.
  get cellWrites(): SendCellWrites {
    return this.sendCellWrites;
  }
  integrateRead(read: SheetsHttpRead): void {
    this.reads.push(read);
  }
  // A flush with no reads of its own is judged against the last ones, as docs/how-it-runs/sync.md's entered-data gate says.
  classify(requests: GoogleRequest[], fill: GoogleRequest[] = []): this {
    if (this.reads.length > 0) {
      this.judgedReads = judgedReadsOf(this.reads, this.sendCellWrites);
      this.reads = [];
    }
    const { judgedReads } = this;
    // Taken before the classifier walks this flush's requests, so a cell maps back through the earlier flushes only.
    const readsBeforeFlush = new ReadsBeforeFlush(
      judgedReads.reads,
      judgedReads.tracker.copy(),
    );
    const landedEventCount = this.sendCellWrites.startFlush().landedEventCount;
    // Judged with a host's fill ahead, but numbered from the first request, so a dry run without the fill holds the same list.
    const items = renumberedPastFill(
      FlushClassifier.init({
        judgedReads,
        requests: [...fill, ...requests],
        dropdownStyleReset: this.dropdownStyleReset,
        forcedTraits: [],
      }).heldItems(),
      fill.length,
    );
    this.latestSnapshotPlan = flushSnapshotPlan({
      reads: readsBeforeFlush,
      items,
      forcedTraits: this.flushes.length === 0 ? this.forcedTraits : [],
      landedEventCount,
    });
    this.flushes.push(items);
    this.versionHistoryItems.push(this.latestSnapshotPlan.versionHistoryItems);
    return this;
  }
  // Sends the flush classify last judged, once its held items are covered.
  flush(send: () => GoogleBatchUpdateResponse): GoogleBatchUpdateResponse {
    this._validateCovered();
    const response = send();
    this.landedFlushes += 1;
    this.sendCellWrites.landFlush();
    return response;
  }
  private _validateCovered(): void {
    const flushIndex = this.flushes.length - 1;
    const items = this.flushes[flushIndex] ?? [];
    if (items.length === 0) return;
    if (this.confirmedList === undefined) {
      throw new HeldFlushRefusal({
        kind: "uncovered",
        landedFlushes: this.landedFlushes,
        flushCount: undefined,
      });
    }
    const { token, flushes } = this.confirmedList;
    const isCovered =
      flushes !== undefined &&
      token === this._tokenFor(flushes) &&
      JSON.stringify(flushes[flushIndex]) === JSON.stringify(items);
    if (!isCovered) {
      throw new HeldFlushRefusal({
        kind: "mismatched",
        landedFlushes: this.landedFlushes,
        flushCount: flushes?.length,
      });
    }
  }
  private _tokenFor(flushes: unknown[][]): string {
    return this.hash(JSON.stringify({ target: this.target, flushes }));
  }
}

// The fill writes only cells its own read found blank, so an item it holds is a bug, not a send to refuse.
function renumberedPastFill(items: HeldItem[], fillCount: number): HeldItem[] {
  if (fillCount === 0) return items;
  return items.map((item) => {
    if (!("requestIndex" in item)) return item;
    const requestIndex = item.requestIndex - fillCount;
    if (requestIndex < 0) {
      throw new Error(
        `The blank row ID fill held request ${item.requestIndex} (${item.kind}); it should write only blank cells.`,
      );
    }
    return { ...item, requestIndex };
  });
}
