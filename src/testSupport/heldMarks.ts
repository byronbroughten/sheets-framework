// The two marks a report prints under each held item, as the report tests expect them.
export const heldMarks = {
  restorable: "restorable: restore undoes it, so --send sends it",
  unrestorable:
    "unrestorable: restore can't undo it, so only --confirm sends it",
} as const;
