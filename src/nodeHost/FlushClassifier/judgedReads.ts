import type { FlushRead } from "./flushClassifierTypes.ts";
import { FlushTracker } from "./FlushTracker.ts";
import { RunReads } from "./RunReads.ts";
import type { SendCellWrites } from "./SendCellWrites.ts";

// The reads flushes are judged against, and the grid the flushes judged against them since left.
export interface JudgedReads {
  reads: RunReads;
  tracker: FlushTracker;
  // Each Table's name as the earliest of a send's reads gave it, so a rename the send lands can't rename a held item.
  tableNames: ReadonlyMap<string, string>;
}

export function judgedReadsOf({
  reads,
  cellWrites,
  earlierNames = new Map(),
}: {
  reads: FlushRead[];
  cellWrites?: SendCellWrites;
  earlierNames?: ReadonlyMap<string, string>;
}): JudgedReads {
  const runReads = new RunReads(reads);
  return {
    reads: runReads,
    tracker: new FlushTracker(runReads.gridSizes, cellWrites),
    tableNames: new Map([...runReads.tableNames, ...earlierNames]),
  };
}
