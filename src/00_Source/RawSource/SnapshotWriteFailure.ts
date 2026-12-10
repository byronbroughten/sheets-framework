export interface SnapshotWriteFailureProps {
  landedFlushes: number;
  // Why the write failed, as the file system said it.
  reason: string;
}

// A host stopped a send before a flush whose snapshot file it couldn't write, so no flush goes out without its undo; the flushes before it have landed.
export class SnapshotWriteFailure extends Error {
  declare readonly landedFlushes: number;
  declare readonly reason: string;

  constructor({ landedFlushes, reason }: SnapshotWriteFailureProps) {
    super(
      `Stopped before flush ${landedFlushes + 1}: the snapshot file couldn't be written (${reason}). ${landedFlushes} earlier flushes landed.`,
    );
    this.landedFlushes = landedFlushes;
    this.reason = reason;
  }
}
