import {
  type Configs,
  installConfigs,
  resetInstalledConfigs,
} from "../src/01_SpreadsheetSchema/configReaders/configRegister.ts";
import { resetInstalledFeedbackColumnIds } from "../src/03_SpreadsheetIdentified/feedbackColumnRegister.ts";

// Test files share a worker, so each starts from empty registers, as a program does.
export function installTestConfigs(configs: Configs): void {
  resetInstalledConfigs();
  resetInstalledFeedbackColumnIds();
  installConfigs(configs);
}
