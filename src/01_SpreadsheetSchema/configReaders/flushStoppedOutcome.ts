import type { HeldFlushRefusalProps } from "../../00_Source/RawSource/HeldFlushRefusal.ts";

// A send stopped at a flush the entered-data gate held or Google refused.
export type FlushStoppedOutcome =
  StoppedBeforeSendingOutcome | StoppedPartwayOutcome;

export type StoppedBeforeSendingOutcome = {
  kind: "stoppedBeforeSending";
} & FlushStopCause;

export type StoppedPartwayOutcome = {
  kind: "stoppedPartway";
} & LandedFlushes &
  FlushStopCause;

export interface LandedFlushes {
  // At least 1 on a partway stop: a send stopped at its first flush is stoppedBeforeSending, since nothing in it landed.
  landedFlushes: number;
  // The dry run's flush count, from its held file; absent when the send had none to read.
  flushCount?: number;
}

export type FlushStopCause = FlushRefusedCause;

// The gate held the flush, or Google refused its batch whole, in the reworded text that names the Tables.
export type FlushRefusedCause = { heldBy: HeldBy } | { googleRefusal: string };

// "uncovered": the send had no --confirm; "mismatched": the sheet or plan changed since the dry run.
export type HeldBy = "uncovered" | "mismatched";

// A send the gate refused, sync's or a chore's.
export function heldStoppedOutcome({
  kind,
  landedFlushes,
  flushCount,
}: HeldFlushRefusalProps): FlushStoppedOutcome {
  return stoppedOutcome({ landedFlushes, flushCount }, { heldBy: kind });
}

// A send whose batch Google refused whole, after the flushes it counted landed.
export function refusedStoppedOutcome(
  landedFlushes: number,
  googleRefusal: string,
): FlushStoppedOutcome {
  return stoppedOutcome({ landedFlushes }, { googleRefusal });
}

// One stopped at the first flush landed nothing.
function stoppedOutcome(
  { landedFlushes, flushCount }: LandedFlushes,
  cause: FlushStopCause,
): FlushStoppedOutcome {
  if (landedFlushes === 0) return { kind: "stoppedBeforeSending", ...cause };
  return { kind: "stoppedPartway", landedFlushes, flushCount, ...cause };
}
