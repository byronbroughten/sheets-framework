// Every Table's layout and ID conventions; head-row offsets count up from the header row, base 0.
export const tableLayout = {
  idDelimiter: ":",
  idHeader: "ID",
  // The column name idHeader gives, as alterations.ts and the ID-name map key it.
  idColumnName: "id",
  // The ID column's Table column type, so Sheets neither reformats nor validates away a row ID.
  idColumnType: "TEXT",
  nameHeader: "Name",
  headerZoneDepth: 4,
  headRowOffsets: {
    header: 0,
    action: 1,
    groupHeading2: 1,
    groupHeading1: 2,
    columnId: 3,
  },
} as const;
