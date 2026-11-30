import type {
  FlushStopCause,
  FlushStoppedOutcome,
  HeldBy,
} from "../../01_SpreadsheetSchema/configReaders/flushStoppedOutcome.ts";

export const stoppedReport = {
  // The result line of a send the gate or Google refused, or one a snapshot file it couldn't write stopped, sync's or a chore's.
  flushStoppedLine(outcome: FlushStoppedOutcome): string {
    const verb = stoppedVerb(outcome);
    const why = stoppedWords(outcome);
    if (outcome.kind === "stoppedBeforeSending") {
      return `STOPPED: the send was ${verb} before any flush landed${why} Nothing was sent.`;
    }
    const landed = flushSpan(outcome.landedFlushes, outcome.flushCount);
    // The stopping flush is the one after the last that landed.
    return `STOPPED PARTWAY: ${landed}; flush ${outcome.landedFlushes + 1} was ${verb}${why} Nothing after it was sent.`;
  },
};

// Nobody refused a flush whose snapshot file couldn't be written: the send stopped itself.
function stoppedVerb(cause: FlushStopCause): string {
  if ("snapshotUnwritten" in cause) return "stopped";
  return "refused";
}

// Google's reworded refusal ends in its own full stop.
function stoppedWords(cause: FlushStopCause): string {
  if ("heldBy" in cause) return `, because ${heldByReason[cause.heldBy]}.`;
  if ("snapshotUnwritten" in cause) {
    return `, because its snapshot file couldn't be written: ${cause.snapshotUnwritten}.`;
  }
  return `: Google refused its batch and applied none of it. ${cause.googleRefusal}`;
}

const heldByReason: Record<HeldBy, string> = {
  uncovered: "it holds items and the send had no --confirm",
  mismatched:
    "the sheet or the plan changed after the dry run, so --confirm doesn't cover its held items",
};

function flushSpan(
  landedFlushes: number,
  flushCount: number | undefined,
): string {
  const ofCount = flushCount === undefined ? "" : ` of ${flushCount}`;
  if (landedFlushes === 1) return `flush 1${ofCount} landed`;
  return `flushes 1 to ${landedFlushes}${ofCount} landed`;
}
