import {
  installConfigs,
  resetInstalledConfigs,
} from "../src/01_SpreadsheetSchema/configReaders/configRegister.ts";
import { resetInstalledFeedbackColumnIds } from "../src/03_SpreadsheetIdentified/feedbackColumnRegister.ts";
import { appConfigs } from "./generated/appConfigs.ts";

// Test files share a worker, so each starts from an empty register, as a program does.
resetInstalledConfigs();
resetInstalledFeedbackColumnIds();
installConfigs(appConfigs);
