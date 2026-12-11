import type {
  DryRunHeld,
  HeldBlock,
  HeldGroup,
  SentHeld,
} from "../../01_SpreadsheetSchema/configReaders/dryRunHeld.ts";
import type { HeldItem } from "../FlushClassifier/flushClassifierTypes.ts";
import { heldGroups } from "../heldGroups.ts";
import { ReportText } from "../ReportText.ts";
import { gateSectionTitles } from "./gateSectionTitles.ts";

const { section, indent, formatCount, counted, subjectLabel } = ReportText;

// How a held block's items go out, in each place a dry run says so.
interface HeldSendWords {
  titleClause: string;
  rerunLines: string[];
  resultClause: string;
  syncNextLine: (command: string) => string;
}

export const heldReport = {
  // A dry run's forced traits, then its held items, their full list's path and the token covering them; a chore's dry run prints it too.
  heldSections({ block, forcedGroups }: DryRunHeld): string[] {
    return [
      ...section(
        gateSectionTitles.forced,
        forcedGroups.flatMap(heldGroupLines),
      ),
      ...(block === undefined ? [] : heldBlockLines(block)),
    ];
  },
  // The held block's items only; a forced trait needs no --confirm, so it never counts.
  heldCount({ block }: DryRunHeld): number {
    if (block === undefined) return 0;
    return blockCount(block);
  },
  // A send's forced traits, then the held items its landed flushes sent, each marked as the dry run marked it.
  sentHeldSections({ groups, forcedGroups }: SentHeld): string[] {
    return [
      ...section(
        gateSectionTitles.forced,
        forcedGroups.flatMap(heldGroupLines),
      ),
      ...section(heldTitle(groups, "sent"), groups.flatMap(heldGroupLines)),
    ];
  },
  heldSendWords,
  // Beside a send's undo line: the held items the send snapshot couldn't hold that the report didn't already mark unrestorable; nothing when there are none.
  versionHistoryLines(items: HeldItem[]): string[] {
    const groups = heldGroups({ flushes: [items], unrestorableFlushes: [] });
    if (groups.length === 0) return [];
    return [
      "undone only by the spreadsheet's version history:",
      ...indent(
        2,
        groups.flatMap((group) => groupBlock(group, [])),
      ),
    ];
  },
};

function heldBlockLines(block: HeldBlock): string[] {
  const { titleClause } = heldSendWords(block);
  return section(heldTitle(block.groups, titleClause), [
    ...block.groups.flatMap(heldGroupLines),
    `Full list, every cell with its value: ${block.fullListPath}`,
    ...heldSendWords(block).rerunLines,
  ]);
}

// A plain --send when restore undoes every held item; otherwise the token, which covers only the items it can't.
function heldSendWords(block: HeldBlock): HeldSendWords {
  const { token } = block;
  if (token === undefined) {
    return {
      titleClause: "sent on --send behind the send snapshot",
      rerunLines: [
        "Rerun with --send to send these: restore undoes each from the send snapshot.",
      ],
      resultClause: "--send sends them behind the send snapshot",
      syncNextLine: (command) =>
        `Restore undoes every held item: ${command} -- --send sends this plan.`,
    };
  }
  const items = blockCount(block) === 1 ? "item" : "items";
  return {
    titleClause: "sent only with --confirm",
    rerunLines: [
      `Token ${token}: binds this target and exactly the held items restore can't undo.`,
      `Rerun with --send --confirm ${token} to send these.`,
    ],
    resultClause: "--send sends only with --confirm",
    syncNextLine: () =>
      `--send refuses this plan without --confirm ${token}, because of the held ${items}.`,
  };
}

function heldTitle(groups: HeldGroup[], titleClause: string): string {
  const cellCounts = groups.flatMap(({ cells }) =>
    cells === undefined ? [] : [cells],
  );
  const count = blockCount({ groups });
  if (cellCounts.length < groups.length) {
    return `${gateSectionTitles.held}: ${counted({ count, one: "item", many: "items" })}, ${titleClause}`;
  }
  let sum = "";
  if (cellCounts.length > 1) {
    sum = `: ${cellCounts.map(formatCount).join(" + ")}`;
  }
  return `${gateSectionTitles.held}: ${counted({ count, one: "cell", many: "cells" })}${sum}, ${titleClause}`;
}

function blockCount({ groups }: Pick<HeldBlock, "groups">): number {
  return groups.reduce((count, group) => count + (group.cells ?? 1), 0);
}

// Every group carries exactly one mark, so the unrestorable ones are the token's.
function heldGroupLines(group: HeldGroup): string[] {
  const mark = group.isUnrestorable
    ? heldMarks.unrestorable
    : heldMarks.restorable;
  return groupBlock(group, [mark]);
}

// A group's heading, then its extra lines and its own, indented.
function groupBlock(
  { subject, what, lines }: HeldGroup,
  extraLines: string[],
): string[] {
  const heading =
    subject === undefined ? what : `${subjectLabel(subject)}  ${what}`;
  return [heading, ...indent(2, [...extraLines, ...lines])];
}

const heldMarks = {
  restorable: "restorable: restore undoes it, so --send sends it",
  unrestorable:
    "unrestorable: restore can't undo it, so only --confirm sends it",
} as const;
