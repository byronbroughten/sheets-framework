import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { eslintPreset } from "@byronbroughten/code-style/eslint";
import { ESLint, type Linter } from "eslint";
import { defineConfig } from "eslint/config";

import { appEslintPreset } from "./eslintPreset.ts";

interface AppLint {
  ruleId: string;
  filePath: string;
  code: string;
}

// One per test file: test files sharing a worker share this module, so a module-level directory would be removed under
// the others.
export class AppLinter {
  readonly appDir = mkdtempSync(join(tmpdir(), "eslint-preset-"));
  readonly #eslint = new ESLint({
    cwd: this.appDir,
    overrideConfigFile: true,
    overrideConfig: defineConfig(
      // Its JS literals infer rule levels as string, which Linter's types reject.
      ...(eslintPreset as Linter.Config[]),
      ...appEslintPreset({ testSetupFiles: [] }),
      // The linted text has no file on disk for a tsconfig to hold, so it lints without the project service or the rules that need it.
      {
        languageOptions: { parserOptions: { projectService: false } },
        rules: {
          "@typescript-eslint/switch-exhaustiveness-check": "off",
          "@typescript-eslint/prefer-nullish-coalescing": "off",
          "@typescript-eslint/strict-boolean-expressions": "off",
          "style/boolean-prefix": "off",
        },
      },
    ),
  });

  // The messages one rule reports on code linted as an app file under appEslintPreset.
  async ruleMessages({ ruleId, filePath, code }: AppLint): Promise<string[]> {
    const results = await this.#eslint.lintText(code, {
      filePath: join(this.appDir, filePath),
    });
    return results
      .flatMap(({ messages }) => messages)
      .filter((message) => message.ruleId === ruleId)
      .map(({ message }) => message);
  }

  removeAppDir(): void {
    rmSync(this.appDir, { recursive: true });
  }
}
