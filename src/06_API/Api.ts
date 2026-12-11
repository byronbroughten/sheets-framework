import type { SheetEdit } from "../00_Source/PlatformEvents/sheetEdit.ts";
import type { DropdownStyleReset } from "../00_Source/RawSource/RawSource.ts";
import type { ColumnSchema } from "../01_SpreadsheetSchema/configReaders/ColumnSchema.ts";
import {
  type Configs,
  installConfigs,
} from "../01_SpreadsheetSchema/configReaders/configRegister.ts";
import { SpreadsheetSchema } from "../01_SpreadsheetSchema/configReaders/SpreadsheetSchema.ts";
import { SpreadsheetIdentified } from "../03_SpreadsheetIdentified/SpreadsheetIdentified.ts";
import {
  SpreadsheetBaseNamed,
  type SpreadsheetNamedProps,
} from "../04_SpreadsheetNamed/ClassBases/SpreadsheetBaseNamed.ts";
import { EndpointRun } from "./EndpointRun.ts";
import type { Endpoints, EndpointsAll } from "./Endpoints.ts";
import { installEndpoints } from "./feedbackColumnIds.ts";
import { withFrameworkEndpoints } from "./frameworkEndpoints.ts";

interface ApiProps extends SpreadsheetNamedProps {
  endpoints: Endpoints;
}

export interface AppSetup {
  configs: Configs;
  endpoints: Endpoints;
  // The endpoint module's dropdownStyleReset export; absent, "ask".
  dropdownStyleReset?: DropdownStyleReset;
}

export class Api extends SpreadsheetBaseNamed {
  // Takes the installed feedback columns; the entry calls install them first.
  static init(endpoints: Endpoints): Api {
    return new Api({
      endpoints,
      ...SpreadsheetBaseNamed.initSpreadsheetNamedProps(),
    });
  }

  declare readonly endpoints: EndpointsAll;

  constructor({ endpoints, ...rest }: ApiProps) {
    super(rest);
    this.endpoints = withFrameworkEndpoints(endpoints);
  }

  get schema(): SpreadsheetSchema {
    return new SpreadsheetSchema();
  }
  get identified(): SpreadsheetIdentified {
    return new SpreadsheetIdentified(this.spreadsheetIdentifiedProps);
  }

  static handleSheetEdit({
    setup,
    edit,
    installSource,
  }: {
    setup: AppSetup;
    edit: SheetEdit;
    installSource: () => void;
  }): void {
    const { configs, endpoints } = setup;
    installConfigs(configs);
    if (!Api.isSuspectedApiCall(edit)) return;
    installEndpoints(endpoints);
    installSource();
    Api.init(endpoints).handleSheetEdit(edit);
  }
  static isSuspectedApiCall(edit: SheetEdit): boolean {
    return (
      (edit.value === "TRUE" || edit.value === "FALSE") &&
      new SpreadsheetSchema().mayHoldActionCell(edit)
    );
  }
  handleSheetEdit(edit: SheetEdit): void {
    const table = this.identified.fetchTableWithActionCell(edit);
    if (table === undefined) {
      return;
    }
    const { colIndexBase0, value } = edit;
    const colIndex = table.raw.tableOrigin().colIndex(colIndexBase0);
    const columnId = table.columnResolver.columnIdAt(colIndex);
    if (columnId === "") {
      return;
    }
    this._runEndpoint({
      entryColumn: table.schema.columnById(columnId),
      isChecked: value === "TRUE",
    });
  }

  // An entry that doesn't run on uncheck is a button, so only ticking fires it.
  private _runEndpoint({
    entryColumn,
    isChecked,
  }: {
    entryColumn: ColumnSchema;
    isChecked: boolean;
  }): void {
    const endpoint = this.endpoints[entryColumn.fullName];
    if (!endpoint) {
      return;
    }
    if (!isChecked && !endpoint.shouldRunOnUncheck) {
      return;
    }
    // The full name is only known at runtime, so the run widens to every sheet.
    new EndpointRun({
      ...this.spreadsheetNamedProps,
      tableName: entryColumn.tableName,
      entryColumnName: entryColumn.columnName,
      endpoint,
    }).run({ isChecked });
  }
}
