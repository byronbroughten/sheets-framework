import { existsSync } from "node:fs";

import { describe, expect, it } from "vitest";

import { AppLinter } from "./eslintPresetFixture.ts";

describe("AppLinter", () => {
  it("removes only its own app directory, so another test file's linter keeps working", async () => {
    const first = new AppLinter();
    const second = new AppLinter();
    first.removeAppDir();
    expect(existsSync(first.appDir)).toBe(false);
    expect(existsSync(second.appDir)).toBe(true);
    expect(
      await second.ruleMessages({
        ruleId: "no-restricted-syntax",
        filePath: "src/app.ts",
        code: "export enum Kind {\n  One,\n}\n",
      }),
    ).not.toEqual([]);
    second.removeAppDir();
  });
});
