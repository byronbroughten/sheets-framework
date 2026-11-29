import type {
  FlushStopCause,
  FlushStoppedOutcome,
  HeldBy,
} from "../../01_SpreadsheetSchema/configReaders/flushStoppedOutcome.ts";

export const stoppedReport = {
  // The result line of a send the gate or Google refused, sync's or a chore's.
  flushStoppedLine(outcome: FlushStoppedOutcome): string {
    const refused = refusedWords(outcome);
    if (outcome.kind === "stoppedBeforeSending") {
      return `STOPPED: the send was refused before any flush landed${refused} Nothing was sent.`;
    }
    const landed = flushSpan(outcome.landedFlushes, outcome.flushCount);
    // The stopping flush is the one after the last that landed.
    return `STOPPED PARTWAY: ${landed}; flush ${outcome.landedFlushes + 1} was refused${refused} Nothing after it was sent.`;
  },
};

// Google's reworded refusal ends in its own full stop.
function refusedWords(cause: FlushStopCause): string {
  if ("heldBy" in cause) return `, because ${heldByReason[cause.heldBy]}.`;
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
