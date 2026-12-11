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
  unrestorableItems,
} from "./flushSnapshotPlan.ts";
import type { HeldFlushes } from "./heldGroups.ts";
import { ReadsBeforeFlush } from "./ReadsBeforeFlush.ts";

// Every flush's held items in flush order, a free flush's empty list included, each flush's unrestorable ones, and the token binding those alone to a target.
export interface HeldList extends HeldFlushes {
  token: string;
}

// The token a send was given, and the dry run's unrestorable items loaded back from its held file; undefined when that file was missing or unreadable.
// Unknown items, since the gate only hashes and compares them, so an edited file reads as mismatched.
export interface ConfirmedList {
  token: string;
  unrestorableFlushes: unknown[][] | undefined;
}

export interface EnteredDataGateProps {
  target: string;
  // Undefined when the send was given no token.
  confirmedList: ConfirmedList | undefined;
  // Undefined when the app sets none.
  dropdownStyleReset: DropdownStyleReset | undefined;
  // Injected by the Node half, since src/ takes no Node API.
  hash: (input: string) => string;
}

// ADR 0034: holds each flush with an item restore can't undo until a hash-bound token covers those items; the host withholds a dry run's flushes.
export class EnteredDataGate {
  static init(props: EnteredDataGateProps): EnteredDataGate {
    return new EnteredDataGate(props);
  }

  private target: string;
  private confirmedList: ConfirmedList | undefined;
  private dropdownStyleReset: DropdownStyleReset;
  private hash: (input: string) => string;
  private reads: SheetsHttpRead[];
  private readonly sendCellWrites: SendCellWrites;
  private judgedReads: JudgedReads;
  private flushes: HeldItem[][];
  private unrestorableFlushes: HeldItem[][];
  private landedFlushes: number;
  private latestSnapshotPlan: FlushSnapshotPlan;

  constructor(props: EnteredDataGateProps) {
    this.target = props.target;
    this.confirmedList = props.confirmedList;
    this.dropdownStyleReset =
      props.dropdownStyleReset ?? defaultDropdownStyleReset;
    this.hash = props.hash;
    this.reads = [];
    this.sendCellWrites = new SendCellWrites();
    this.judgedReads = judgedReadsOf({
      reads: [],
      cellWrites: this.sendCellWrites,
    });
    this.flushes = [];
    this.unrestorableFlushes = [];
    this.landedFlushes = 0;
    this.latestSnapshotPlan = {
      columns: [],
      reads: ReadsBeforeFlush.init(this.judgedReads),
      versionHistoryItems: [],
      landedEventCount: 0,
    };
  }

  get heldList(): HeldList {
    return {
      token: this._tokenFor(this.unrestorableFlushes),
      flushes: this.flushes,
      unrestorableFlushes: this.unrestorableFlushes,
    };
  }
  // The held items of the flushes that landed, which a send's report lists.
  get landedHeld(): HeldFlushes {
    const { landedFlushes } = this;
    return {
      flushes: this.flushes.slice(0, landedFlushes),
      unrestorableFlushes: this.unrestorableFlushes.slice(0, landedFlushes),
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
  get landedFlushCount(): number {
    return this.landedFlushes;
  }

  integrateRead(read: SheetsHttpRead): void {
    this.reads.push(read);
  }
  // A flush with no reads of its own is judged against the last ones, as docs/how-it-runs/sync.md's entered-data gate says.
  classify({
    requests,
    fill = [],
  }: {
    requests: GoogleRequest[];
    fill?: GoogleRequest[];
  }): this {
    if (this.reads.length > 0) {
      this.judgedReads = judgedReadsOf({
        reads: this.reads,
        cellWrites: this.sendCellWrites,
        earlierNames: this.judgedReads.tableNames,
      });
      this.reads = [];
    }
    const { judgedReads } = this;
    // Taken before the classifier walks this flush's requests, so a cell maps back through the earlier flushes only.
    const readsBeforeFlush = ReadsBeforeFlush.init(judgedReads);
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
      landedEventCount,
    });
    const { versionHistoryItems } = this.latestSnapshotPlan;
    this.flushes.push(items);
    this.unrestorableFlushes.push(
      unrestorableItems({ items, versionHistoryItems }),
    );
    return this;
  }
  // Sends the flush classify last judged, once its unrestorable items are covered; its restorable ones go out behind the snapshot.
  flush(send: () => GoogleBatchUpdateResponse): GoogleBatchUpdateResponse {
    this._validateCovered();
    const response = send();
    this.landedFlushes += 1;
    this.sendCellWrites.landFlush();
    return response;
  }

  private _validateCovered(): void {
    const flushIndex = this.unrestorableFlushes.length - 1;
    const items = this.unrestorableFlushes[flushIndex] ?? [];
    if (items.length === 0) return;
    if (this.confirmedList === undefined) {
      throw new HeldFlushRefusal({
        kind: "uncovered",
        landedFlushes: this.landedFlushes,
        flushCount: undefined,
      });
    }
    const { token, unrestorableFlushes } = this.confirmedList;
    const isCovered =
      unrestorableFlushes !== undefined &&
      token === this._tokenFor(unrestorableFlushes) &&
      JSON.stringify(unrestorableFlushes[flushIndex]) === JSON.stringify(items);
    if (!isCovered) {
      throw new HeldFlushRefusal({
        kind: "mismatched",
        landedFlushes: this.landedFlushes,
        flushCount: unrestorableFlushes?.length,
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
