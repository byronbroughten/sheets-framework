import { describe, expect, it, vi } from "vitest";
import type { ViteUserConfig } from "vitest/config";

async function configLoadedWith(testWorkers: string): Promise<ViteUserConfig> {
  vi.stubEnv("CHECK_SLOT_TEST_WORKERS", testWorkers);
  vi.resetModules();
  try {
    return (await import("./vitest.config.ts")).default;
  } finally {
    vi.unstubAllEnvs();
  }
}

describe("the framework's vitest config", () => {
  it("runs as many test workers as the slot it runs in allows", async () => {
    const config = await configLoadedWith("3");

    expect(config.test?.maxWorkers).toBe(3);
  });

  it("runs at most 2 test workers when no slot is held", async () => {
    const config = await configLoadedWith("");

    expect(config.test?.maxWorkers).toBe(2);
  });
});
