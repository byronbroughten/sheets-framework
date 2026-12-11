import {
  eslintPreset,
  variableNaming,
} from "@byronbroughten/code-style/eslint";
import { defineConfig } from "eslint/config";

import {
  platformImportPattern,
  sheetsSrcBlocks,
} from "./scripts/eslintPreset.ts";

// The tests whose subject is a process, each beside why, which style/no-child-process-in-tests lets import child_process.
const processTests = {
  "scripts/configsDiff.test.ts":
    "readConfigsDiff reads the committed configs through real git",
  "scripts/setup-clasp-run-auth.test.ts": "parses the wizard under bash -n",
  "scripts/sheets-framework.test.ts":
    "runs the bin through a node_modules/.bin symlink",
};
const importPatterns = {
  raw: {
    regex: "^(\\.\\./)+01_SpreadsheetSchema/configReaders(/|$)",
    message:
      "Raw reads no configs. It addresses Tables by tableId and resolves columns only from the Table's live head rows. Config-aware work belongs in Identified or above.",
  },
  appConfigs: {
    regex: "(^|/)generated/",
    message:
      "Tiers take config types from Register and values from installedConfigs(); only the generated appConfigs, the framework's dev/generated/appConfigs.ts included, gathers the generated configs.",
  },
};
const layerFolders = [
  "00_Source",
  "01_SpreadsheetSchema",
  "02_SpreadsheetRaw",
  "03_SpreadsheetIdentified",
  "04_SpreadsheetNamed",
  "05_Operators",
  "06_API",
];
// The framework's un-numbered folders built on the tiers; testSupport/ is not among them.
const aboveTierFolders = [
  "appsScriptHost",
  "chores",
  "framework",
  "frameworkTesting",
  "nodeHost",
];
function layerImportPattern(layer) {
  return {
    regex: `(^|/)(${[...layerFolders.slice(layer + 1), ...aboveTierFolders].join("|")})(/|(\\.ts)?$)`,
    message: `Dependencies only point downward: ${layerFolders[layer]} imports nothing from a higher tier or from ${aboveTierFolders.join(", ")} (packages/framework/src/AGENTS.md).`,
  };
}
// After the platform block: a later block's no-restricted-imports replaces an earlier one's, so each merges the patterns that still apply.
const layerImportBlocks = layerFolders.flatMap((folder, layer) => {
  const extra = folder === "02_SpreadsheetRaw" ? [importPatterns.raw] : [];
  function restrict(patterns) {
    return {
      "no-restricted-imports": [
        "error",
        { patterns: [...patterns, layerImportPattern(layer), ...extra] },
      ],
    };
  }
  const isPlatformFolder = folder === "00_Source";
  return [
    {
      files: [`src/${folder}/**/*.ts`],
      ignores: [
        "**/*.test.ts",
        ...(isPlatformFolder ? ["src/00_Source/GoogleSheets/**"] : []),
      ],
      rules: restrict([platformImportPattern, importPatterns.appConfigs]),
    },
    {
      files: [
        `src/${folder}/**/*.test.ts`,
        ...(isPlatformFolder ? ["src/00_Source/GoogleSheets/**/*.ts"] : []),
      ],
      rules: restrict([]),
    },
  ];
});

export default defineConfig(
  ...eslintPreset,
  // tsc checks these for undefined names, as typescript-eslint leaves it to tsc in .ts files.
  { files: ["scripts/**/*.js"], rules: { "no-undef": "off" } },
  // Type assertions keep bare T, K and V.
  {
    files: ["src/testSupport/typeAssertions.ts"],
    rules: {
      "@typescript-eslint/naming-convention": ["error", variableNaming],
    },
  },
  ...sheetsSrcBlocks([
    "src/00_Source/GoogleSheets/**",
    "src/appsScriptHost/**",
    "src/nodeHost/**",
    "src/chores/**",
    "src/testSupport/**",
    "src/TypeDeclarations/**",
  ]),
  ...layerImportBlocks,
  // The parameter sweep converted every function in the Schema and Raw tiers.
  {
    files: ["src/01_SpreadsheetSchema/**", "src/02_SpreadsheetRaw/**"],
    rules: { "style/parameter-shape": "error" },
  },
  // These face the Sheets JSON, whose absent values are null and whose keys keep Google's spelling.
  {
    files: [
      "src/00_Source/GoogleSheets/**",
      "src/testSupport/fakeSheetsService.ts",
      "src/testSupport/fakeSheetsService/**",
      "src/testSupport/fakeSheetsHttpTransport*.ts",
      "dev/generated/**",
      "scripts/sheetsProbe.ts",
    ],
    rules: {
      "style/no-null": "off",
      "style/record-property-casing": "off",
      "style/boolean-prefix": "off",
    },
  },
  {
    files: Object.keys(processTests),
    rules: { "style/no-child-process-in-tests": "off" },
  },
  // Its three test projects run without per-file isolation.
  {
    files: ["**/*.test.ts"],
    rules: { "style/test-module-isolation": "error" },
  },
  // The makers the generated config files call, and so the one home of makeStructuredConfig.
  {
    files: ["src/01_SpreadsheetSchema/configReaders/makeConfigs.ts"],
    rules: { "framework/no-make-structured-config": "off" },
  },
  // The typescript-eslint twin, so the tier blocks' no-restricted-imports can't replace it.
  {
    files: ["src/**/*.ts", "scripts/**/*.ts"],
    ignores: ["**/*.test.ts"],
    rules: {
      "@typescript-eslint/no-restricted-imports": [
        "error",
        {
          patterns: [
            {
              group: [
                "**/configRegister.ts",
                "**/configRegister.js",
                "**/configRegister",
              ],
              importNames: ["resetInstalledConfigs"],
              message:
                "resetInstalledConfigs is for test setup files only; a program installs one set of configs, once.",
            },
            {
              group: [
                "**/feedbackColumnRegister.ts",
                "**/feedbackColumnRegister.js",
                "**/feedbackColumnRegister",
              ],
              importNames: ["resetInstalledFeedbackColumnIds"],
              message:
                "resetInstalledFeedbackColumnIds is for test setup files only; a program installs one set of endpoints, once.",
            },
          ],
        },
      ],
    },
  },
);
