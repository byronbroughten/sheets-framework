import {
  duplicateRowIdWords,
  fillRowIdsName,
  heldBackChangeWhat,
  sharedRowIdText,
  type SyncNotice,
} from "../../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import { ReportText } from "../ReportText.ts";

export const noticeLines = {
  of(notice: SyncNotice): string {
    if (notice.kind === "text") return notice.text;
    if (notice.kind === "tabGone") {
      return `${notice.tab}: a person deleted this tab from the sheet, so sync dropped it from the configs.`;
    }
    if (notice.kind === "ruleHeldBack") {
      return `${ReportText.subjectLabel(notice.subject)}: ${heldBackChangeWhat(notice)}.`;
    }
    if (notice.kind === "companionLengthDrift") {
      const { companion, anchor } = notice;
      return `${companion}: its body has ${notice.companionBodyRowCount} rows and its anchor Table ${anchor}'s has ${notice.anchorBodyRowCount}, so its rows line up with the wrong ones of ${anchor}'s. sync never adds or removes a row; add or delete one so the two match.`;
    }
    const { table } = notice;
    if (notice.kind === "tableGone") {
      return `${table}: a person deleted this Table from the sheet, so sync dropped it from the configs and retired its ID prefix.`;
    }
    if (notice.kind === "idColumnGone") {
      return `${table}: a person deleted its ID column from the sheet, so its old row IDs are gone. sync --send adds the column back with new ones.`;
    }
    if (notice.kind === "idColumnNotHidden") {
      return `${table}: sync leaves its new ID column visible, since the same sheet column is also part of ${notice.sharedWith.join(" and ")}.`;
    }
    if (notice.kind === "idColumnUntyped") {
      return `${table}: this send stopped before setting its new ID column's text type, and no later run sets it by itself. Where the sheet now has the column, set columns: { id: { columnType: { type: "TEXT", rule: null } } } on ${table} in alterations.ts, once ${table} has API access, and send.`;
    }
    if (notice.kind === "duplicateRowIds") {
      const { shared, keepOne, blankGetsOne } = duplicateRowIdWords;
      return `${table}: rows ${shared}, ${notice.shared.map(sharedRowIdText).join("; ")}. ${keepOne}; ${blankGetsOne}.`;
    }
    return `${table}: ID is the first column. Sheets' Table name chip covers the cell above it, so ${table}'s ${fillRowIdsName} checkbox can't be clicked. Moving ID out of first place fixes it.`;
  },
};
