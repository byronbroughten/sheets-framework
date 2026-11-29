import { Obj } from "@byronbroughten/utils/obj";
import { Val } from "@byronbroughten/utils/val";

import type { GoogleRequest } from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type { DropdownStyleReset } from "../00_Source/RawSource/RawSource.ts";
import type { ForcedTrait } from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import type {
  HeldItem,
  JudgedFlush,
} from "./FlushClassifier/flushClassifierTypes.ts";
import type { FlushTracker } from "./FlushClassifier/FlushTracker.ts";
import type { JudgedReads } from "./FlushClassifier/judgedReads.ts";
import { RequestJudge } from "./FlushClassifier/RequestJudge.ts";
import {
  type ClassifiedVerb,
  requestJudgements,
} from "./FlushClassifier/requestJudgements.ts";
import { type RunReads } from "./FlushClassifier/RunReads.ts";

export interface FlushClassifierProps {
  // Taken since the last flush landed, or before earlier flushes the tracker followed: a stale read could free an overwrite.
  judgedReads: JudgedReads;
  requests: GoogleRequest[];
  dropdownStyleReset: DropdownStyleReset;
  forcedTraits: ForcedTrait[];
}

interface RequestToJudge {
  request: GoogleRequest;
  requestIndex: number;
  reads: RunReads;
  tracker: FlushTracker;
}

// The entered-data gate's judge (ADR 0034): which of one flush's items are held, and why.
export class FlushClassifier {
  private judgedReads: JudgedReads;
  private requests: GoogleRequest[];
  private dropdownStyleReset: DropdownStyleReset;
  private forcedTraits: ForcedTrait[];
  constructor(props: FlushClassifierProps) {
    this.judgedReads = props.judgedReads;
    this.requests = props.requests;
    this.dropdownStyleReset = props.dropdownStyleReset;
    this.forcedTraits = props.forcedTraits;
  }
  static init(props: FlushClassifierProps): FlushClassifier {
    return new FlushClassifier(props);
  }
  heldItems(): HeldItem[] {
    return this.judgedFlush().heldItems;
  }
  // Requests are judged in order, each against the grid the ones before it left.
  judgedFlush(): JudgedFlush {
    const { reads, tracker } = this.judgedReads;
    const forced: HeldItem[] = this.forcedTraits.map((trait) => ({
      kind: "forcedTrait",
      trait,
    }));
    return this.requests.reduce<JudgedFlush>(
      (flush, request, requestIndex) => {
        const judged = this._judgedRequest({
          request,
          requestIndex,
          reads,
          tracker,
        });
        flush.heldItems.push(...judged.heldItems);
        flush.heldCellChanges.push(...judged.heldCellChanges);
        flush.writtenCells.push(...judged.writtenCells);
        return flush;
      },
      { heldItems: forced, heldCellChanges: [], writtenCells: [] },
    );
  }
  private _judgedRequest({
    request,
    requestIndex,
    reads,
    tracker,
  }: RequestToJudge): JudgedFlush {
    const verb = Obj.keys(request)[0];
    if (verb === undefined) return emptyFlush();
    if (!Obj.isKey(requestJudgements, verb)) {
      return {
        ...emptyFlush(),
        heldItems: [{ kind: "unclassified", requestIndex, verb }],
      };
    }
    const judge = new RequestJudge({
      reads,
      tracker,
      requestIndex,
      verb,
      dropdownStyleReset: this.dropdownStyleReset,
    });
    judgeRequest(verb, request, judge, tracker);
    return {
      heldItems: judge.heldItems,
      heldCellChanges: judge.heldCellChanges,
      writtenCells: judge.writtenCells,
    };
  }
}

function emptyFlush(): JudgedFlush {
  return { heldItems: [], heldCellChanges: [], writtenCells: [] };
}

function judgeRequest<CV extends ClassifiedVerb>(
  verb: CV,
  request: GoogleRequest,
  judge: RequestJudge,
  tracker: FlushTracker,
): void {
  const inner = Val.assert<NonNullable<GoogleRequest[CV]>>(request[verb], verb);
  requestJudgements[verb](inner, judge, tracker);
}
