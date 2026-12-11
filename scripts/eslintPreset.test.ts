import { mkdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";

import { afterAll, beforeAll, describe, expect, it } from "vitest";

import { AppLinter } from "./AppLinter.ts";

const appLinter = new AppLinter();

async function restrictedImports({
  filePath,
  importPath,
}: {
  filePath: string;
  importPath: string;
}): Promise<string[]> {
  return appLinter.ruleMessages({
    ruleId: "no-restricted-imports",
    filePath,
    code: `import { x } from "${importPath}";\n\nexport const y = x;\n`,
  });
}

afterAll(() => appLinter.removeAppDir());

describe("appEslintPreset's makeStructuredConfig rule", () => {
  const ruleId = "framework/no-make-structured-config";
  const code =
    'import { makeStructuredConfig } from "./make.ts";\n\nexport const endpoints = makeStructuredConfig({}, { a: 1 });\n';

  it("reports makeStructuredConfig outside the generated config files", async () => {
    expect(
      await appLinter.ruleMessages({
        ruleId,
        filePath: "src/endpoints.ts",
        code,
      }),
    ).toEqual([expect.stringContaining("plain `: Type` annotation")]);
  });

  it("allows it in a generated config file, and a plain annotation anywhere", async () => {
    expect(
      await appLinter.ruleMessages({
        ruleId,
        filePath: "src/generated/columnConfigs.ts",
        code,
      }),
    ).toEqual([]);
    expect(
      await appLinter.ruleMessages({
        ruleId,
        filePath: "src/endpoints.ts",
        code: 'import type { Endpoints } from "./types.ts";\n\nexport const endpoints: Endpoints = { a: 1 };\n',
      }),
    ).toEqual([]);
  });
});

describe("appEslintPreset's endpoint-test rule", () => {
  const ruleId = "framework/endpoint-test-through-run";

  it("reports a test calling an endpoint's action", async () => {
    const code =
      'import { updateTerms } from "./updateTerms.ts";\n\nupdateTerms.action(ss, { rows: [] });\nupdateTerms["action"](ss, { rows: [] });\n';
    expect(
      await appLinter.ruleMessages({
        ruleId,
        filePath: "src/updateTerms.test.ts",
        code,
      }),
    ).toEqual([
      expect.stringContaining("through EndpointRun"),
      expect.stringContaining("through EndpointRun"),
    ]);
  });

  it("allows a test running the endpoint through EndpointRun", async () => {
    const code =
      'import { updateTerms } from "./updateTerms.ts";\n\nnew EndpointRun({ endpoint: updateTerms }).run(true);\n';
    expect(
      await appLinter.ruleMessages({
        ruleId,
        filePath: "src/updateTerms.test.ts",
        code,
      }),
    ).toEqual([]);
  });
});

describe("appEslintPreset's collaborator-test rule", () => {
  const ruleId = "framework/no-collaborator-test";
  const code = "export const tested = 1;\n";

  // The rule reads the coordinator's file beside its subfolder, so the fixture is on disk.
  beforeAll(() => {
    mkdirSync(join(appLinter.appDir, "src/Importer"), { recursive: true });
    mkdirSync(join(appLinter.appDir, "src/Obj"), { recursive: true });
    writeFileSync(
      join(appLinter.appDir, "src/Importer.ts"),
      "export class Importer {}\n",
    );
    writeFileSync(
      join(appLinter.appDir, "src/Obj.ts"),
      "export const Obj = {};\n",
    );
  });

  it("reports a test inside a class's collaborator subfolder", async () => {
    expect(
      await appLinter.ruleMessages({
        ruleId,
        filePath: "src/Importer/ImporterRowReader.test.ts",
        code,
      }),
    ).toEqual([expect.stringContaining("Collaborators get no tests")]);
  });

  it("allows the coordinator's own test, and a test in a bundle's subfolder", async () => {
    expect(
      await appLinter.ruleMessages({
        ruleId,
        filePath: "src/Importer.test.ts",
        code,
      }),
    ).toEqual([]);
    expect(
      await appLinter.ruleMessages({
        ruleId,
        filePath: "src/Obj/merge.test.ts",
        code,
      }),
    ).toEqual([]);
  });
});

describe("appEslintPreset's generated/ boundary", () => {
  it("reports a config file imported from outside generated/", async () => {
    expect(
      await restrictedImports({
        filePath: "src/deep/app.ts",
        importPath: "../generated/columnConfigs.ts",
      }),
    ).toEqual([expect.stringContaining("import only generated/appConfigs")]);
  });

  it("allows generated/appConfigs from outside generated/", async () => {
    expect(
      await restrictedImports({
        filePath: "src/index.ts",
        importPath: "./generated/appConfigs.ts",
      }),
    ).toEqual([]);
    expect(
      await restrictedImports({
        filePath: "src/app.test.ts",
        importPath: "./generated/appConfigs.ts",
      }),
    ).toEqual([]);
  });

  it("lets a file inside generated/ import its siblings", async () => {
    expect(
      await restrictedImports({
        filePath: "src/generated/appConfigs.ts",
        importPath: "./columnConfigs.ts",
      }),
    ).toEqual([]);
  });
});
