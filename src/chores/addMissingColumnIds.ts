import type { TableName } from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import type { Chore } from "./Chore.ts";

export const addMissingColumnIds: Chore = {
  description:
    "Writes a generated column ID into every configured sheet's header cells that lack one.",
  action: (ss) => {
    const sheetNames = ss.schema.sheetNames;
    ss.fetchAllSheetProperties();
    for (const tableName of sheetNames) {
      ss.table(tableName).headRow("columnId").prepFetchFull();
    }
    ss.fetchAllPrepped({ shouldSkipFetchingProperties: true });
    const addedBySheet = sheetNames.map((tableName): [TableName, number] => [
      tableName,
      ss.table(tableName).identified.addMissingColumnIds(),
    ]);
    ss.batchUpdateGSheets();
    return addedIdsSummary(addedBySheet);
  },
};

function addedIdsSummary(addedBySheet: [TableName, number][]): string {
  const touched = addedBySheet.filter(([, added]) => added > 0);
  const total = touched.reduce((count, [, added]) => count + added, 0);
  if (total === 0) {
    return "Every configured column already has an ID.";
  }
  const perSheet = touched
    .map(([tableName, added]) => `${tableName} (${added})`)
    .join(", ");
  return `Added ${total} column ID(s) across ${touched.length} sheet(s): ${perSheet}.`;
}
