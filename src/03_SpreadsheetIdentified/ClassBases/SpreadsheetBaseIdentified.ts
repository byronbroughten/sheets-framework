import {
  SpreadsheetBaseRaw,
  type SpreadsheetRawProps,
} from "../../02_SpreadsheetRaw/ClassBases/SpreadsheetBaseRaw.ts";
import type { StateIdentified } from "../ClassTypes/StateIdentified.ts";
import {
  type FeedbackColumnIds,
  installedFeedbackColumnIds,
} from "../feedbackColumnRegister.ts";

export interface SpreadsheetIdentifiedProps extends SpreadsheetRawProps {
  spreadsheetStateIdentified: StateIdentified;
  feedbackColumnIds: FeedbackColumnIds;
}

export class SpreadsheetBaseIdentified extends SpreadsheetBaseRaw {
  declare protected spreadsheetStateIdentified: StateIdentified;
  declare readonly feedbackColumnIds: FeedbackColumnIds;

  constructor({
    spreadsheetStateIdentified,
    feedbackColumnIds,
    ...rest
  }: SpreadsheetIdentifiedProps) {
    super(rest);
    this.spreadsheetStateIdentified = spreadsheetStateIdentified;
    this.feedbackColumnIds = feedbackColumnIds;
  }

  get spreadsheetIdentifiedProps(): SpreadsheetIdentifiedProps {
    return {
      ...this.spreadsheetRawProps,
      spreadsheetStateIdentified: this.spreadsheetStateIdentified,
      feedbackColumnIds: this.feedbackColumnIds,
    };
  }
  protected get tablesStateIdentified(): StateIdentified["tables"] {
    return this.spreadsheetStateIdentified.tables;
  }

  static initSpreadsheetIdentifiedProps(
    feedbackColumnIds: FeedbackColumnIds = installedFeedbackColumnIds(),
  ): SpreadsheetIdentifiedProps {
    return {
      ...SpreadsheetBaseRaw.initSpreadsheetRawProps(),
      spreadsheetStateIdentified: {
        isRegeneratingConfigs: false,
        tables: new Map(),
      },
      feedbackColumnIds,
    };
  }
}
