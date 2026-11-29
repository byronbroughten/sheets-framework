import {
  fillRowIdsName,
  heldBackChangeWhat,
  type SyncNotice,
} from "../../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import { duplicateRowIds } from "../../01_SpreadsheetSchema/duplicateRowIds.ts";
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
    if (notice.kind === "duplicateRowIds") {
      return [
        ...duplicateRowIds.lines(notice).map((line) => `Warning: ${line}`),
        `This run doesn't alter ${notice.table}, so it went ahead; a send that does stops until each row has its own row ID.`,
      ].join("\n");
    }
    const { table } = notice;
    if (notice.kind === "idColumnReplaced") {
      return `${table}: a person deleted its ID column, so sync adds a new one with new row IDs. The old row IDs are gone.`;
    }
    if (notice.kind === "tableGone") {
      return `${table}: a person deleted this Table from the sheet, so sync dropped it from the configs and retired its ID prefix.`;
    }
    return `${table}: ID is the first column. Sheets' Table name chip covers the cell above it, so ${table}'s ${fillRowIdsName} checkbox can't be clicked. Moving ID out of first place fixes it.`;
  },
};
