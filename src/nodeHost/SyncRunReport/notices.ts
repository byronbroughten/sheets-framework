import {
  duplicateRowIdWords,
  fillRowIdsName,
  heldBackChangeWhat,
  sharedRowIdText,
  type SyncNotice,
} from "../../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import { ReportText } from "../ReportText.ts";

type NoticeKind = SyncNotice["kind"];
type NoticeOf<NK extends NoticeKind> = Extract<SyncNotice, { kind: NK }>;

export const noticeLines = {
  of<NK extends NoticeKind>(notice: NoticeOf<NK>): string {
    const line: (notice: NoticeOf<NK>) => string = noticeLineOf[notice.kind];
    return line(notice);
  },
};

const noticeLineOf: {
  [NK in NoticeKind]: (notice: NoticeOf<NK>) => string;
} = {
  text({ text }) {
    return text;
  },
  tabGone({ tab }) {
    return `${tab}: a person deleted this tab from the sheet, so sync dropped it from the configs.`;
  },
  ruleHeldBack(notice) {
    return `${ReportText.subjectLabel(notice.subject)}: ${heldBackChangeWhat(notice)}.`;
  },
  companionLengthDrift({
    companion,
    anchor,
    companionBodyRowCount,
    anchorBodyRowCount,
  }) {
    return `${companion}: its body has ${companionBodyRowCount} rows and its anchor Table ${anchor}'s has ${anchorBodyRowCount}, so its rows line up with the wrong ones of ${anchor}'s. sync never adds or removes a row; add or delete one so the two match.`;
  },
  tableGone({ table }) {
    return `${table}: a person deleted this Table from the sheet, so sync dropped it from the configs and retired its ID prefix.`;
  },
  idColumnGone({ table }) {
    return `${table}: a person deleted its ID column from the sheet, so its old row IDs are gone. sync --send adds the column back with new ones.`;
  },
  idColumnNotHidden({ table, sharedWith }) {
    return `${table}: sync leaves its new ID column visible, since the same sheet column is also part of ${sharedWith.join(" and ")}.`;
  },
  idColumnUntyped({ table }) {
    return `${table}: this send stopped before setting its new ID column's text type, and no later run sets it by itself. Where the sheet now has the column, set columns: { id: { columnType: { type: "TEXT", rule: null } } } on ${table} in alterations.ts, once ${table} has API access, and send.`;
  },
  duplicateRowIds({ table, shared: sharedRowIds }) {
    const { shared, keepOne, blankGetsOne } = duplicateRowIdWords;
    return `${table}: rows ${shared}, ${sharedRowIds.map(sharedRowIdText).join("; ")}. ${keepOne}; ${blankGetsOne}.`;
  },
  idFirst({ table }) {
    return `${table}: ID is the first column. Sheets' Table name chip covers the cell above it, so ${table}'s ${fillRowIdsName} checkbox can't be clicked. Moving ID out of first place fixes it.`;
  },
};
