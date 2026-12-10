import type { ApiAccessChanges } from "../01_SpreadsheetSchema/configReaders/apiAccessChanges.ts";
import type { TableColumnReference } from "../02_SpreadsheetRaw/ColumnProfileRaw.ts";
import {
  SpreadsheetBaseNamed,
  type SpreadsheetNamedProps,
} from "../04_SpreadsheetNamed/ClassBases/SpreadsheetBaseNamed.ts";

export type UntypedHeadersByTableName = Map<string, string[]>;
// Table ID, then column ID.
export type EmptyValueAllowedByIds = Map<string, Map<string, boolean>>;

export interface SourceColumn {
  tableId: string;
  header: string;
}
export interface ValueSource extends SourceColumn {
  valueName: string;
}

// Lives on operator props, not each collaborator, so getter rebuilds share it.
export interface ConfigSyncState {
  columnConfigSync: {
    isSyncedToSpreadsheet: boolean;
    untypedHeadersByTableName: UntypedHeadersByTableName;
    emptyValueAllowedByIds: EmptyValueAllowedByIds;
  };
  valueConfigSync: { valueSources: ValueSource[] };
  // This run's grants and revokes, set only once they are sure to be sent.
  apiAccessSync: ApiAccessChanges;
}

export interface OperatorProps extends SpreadsheetNamedProps {
  configSyncState: ConfigSyncState;
}

export class SpreadsheetBaseOperator extends SpreadsheetBaseNamed {
  declare protected configSyncState: ConfigSyncState;

  constructor({ configSyncState, ...rest }: OperatorProps) {
    super(rest);
    this.configSyncState = configSyncState;
  }

  get operatorProps(): OperatorProps {
    return {
      ...this.spreadsheetNamedProps,
      configSyncState: this.configSyncState,
    };
  }

  static initConfigSyncState(): ConfigSyncState {
    return {
      columnConfigSync: {
        isSyncedToSpreadsheet: false,
        untypedHeadersByTableName: new Map(),
        emptyValueAllowedByIds: new Map(),
      },
      valueConfigSync: { valueSources: [] },
      apiAccessSync: { grants: [], revokedTableIds: [], pairings: [] },
    };
  }
  static initOperatorProps(): OperatorProps {
    return {
      ...SpreadsheetBaseNamed.initSpreadsheetNamedProps(),
      configSyncState: SpreadsheetBaseOperator.initConfigSyncState(),
    };
  }
}

export function sourceLabel({
  tableName,
  header,
}: TableColumnReference): string {
  return `"${tableName}[${header}]"`;
}
