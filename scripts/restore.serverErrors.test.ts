// The scripts project installs no configs, and valueTypesTableSheet reads them as it loads.
import "../dev/installDevConfigs.ts";

import { afterEach, describe, expect, it, vi } from "vitest";

import type { SheetsHttpTransport } from "../src/00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import { fakeSheetsHttpTransport } from "../src/testSupport/fakeSheetsHttpTransport.ts";
import { runRestoreOver } from "./choreFixture.ts";
import { columnValues, overwritingSend, withRowIds } from "./restoreFixture.ts";

afterEach(() => {
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
});

// The fake's reads, each of the first ones failing as the live transport reports Google's HTTP 500.
function failingReads(
  transport: SheetsHttpTransport,
  failures: number,
): SheetsHttpTransport {
  let failuresLeft = failures;
  return (request) => {
    if (request.method !== "GET" || failuresLeft === 0) {
      return transport(request);
    }
    failuresLeft -= 1;
    throw new Error(
      `Sheets API 500 for GET ${request.url}\n{"error":{"code":500,"message":"Internal error encountered.","status":"INTERNAL"}}`,
    );
  };
}

// A clock a pause moves on, so a retry waits no real time.
function pausedClock(): {
  now: () => Date;
  pause: (milliseconds: number) => void;
  elapsed: () => number;
} {
  let elapsed = 0;
  return {
    now: () => new Date(elapsed),
    pause: (milliseconds) => {
      elapsed += milliseconds;
    },
    elapsed: () => elapsed,
  };
}

describe("restore when a read fails with HTTP 500", () => {
  it("retries it, and finishes the restore once a read succeeds", async () => {
    const { fake, sheetsConfig, snapshotPath } = await overwritingSend({
      tableCase: withRowIds,
    });
    const { now, pause } = pausedClock();

    const { exitCode } = await runRestoreOver({
      sheetsConfig,
      argv: [snapshotPath],
      transport: failingReads(fakeSheetsHttpTransport(fake), 3),
      now,
      pause,
    });

    expect(exitCode).toBeUndefined();
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      "Apple",
      "Pear",
    ]);
  });

  it("stops with the error once the read fails for about a minute", async () => {
    const { fake, sheetsConfig, snapshotPath } = await overwritingSend({
      tableCase: withRowIds,
    });
    const { now, pause, elapsed } = pausedClock();

    await expect(
      runRestoreOver({
        sheetsConfig,
        argv: [snapshotPath],
        transport: failingReads(fakeSheetsHttpTransport(fake), Infinity),
        now,
        pause,
      }),
    ).rejects.toThrow(/^Sheets API 500 for GET /);
    expect(elapsed()).toBeGreaterThanOrEqual(60_000);
    expect(elapsed()).toBeLessThan(70_000);
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      "Overwritten",
      "Overwritten",
    ]);
  });
});
