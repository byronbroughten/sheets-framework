// syncRunResult.ts imports this file back; both imports are type-only, so the cycle is erased at load time.
import type { SyncSubject } from "./syncRunResult.ts";

// A dry run's held block and forced traits, sync's or a chore's.
export interface DryRunHeld {
  // Undefined when no flush held an item.
  block: HeldBlock | undefined;
  // What --force sends over the live value, which needs no --confirm; a chore forces none.
  forcedGroups: HeldGroup[];
}

// What the entered-data gate holds: restorable items send on a plain --send, the rest wait for --confirm to name the token.
export interface HeldBlock {
  groups: HeldGroup[];
  // Undefined when restore undoes every held item, so no --confirm is needed.
  token: string | undefined;
  fullListPath: string;
}

// A send's held items from the flushes that landed, and the traits it forced; no token or full list, as the send is out.
export interface SentHeld {
  groups: HeldGroup[];
  forcedGroups: HeldGroup[];
}

export interface HeldGroup {
  // Absent for a held item no Table or tab names, such as a find-and-replace.
  subject?: SyncSubject;
  what: string;
  // Entered-data cells this group holds; absent for a held item that isn't cells, such as a dropdown reset.
  cells?: number;
  // True for an item restore can't undo, which the --confirm token covers, by unrestorableItems' rule; absent for a restorable one.
  isUnrestorable?: boolean;
  lines: string[];
}
