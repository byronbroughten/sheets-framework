// A transport that retries a read Google answers with HTTP 500, which it does for about 40 seconds after a Table or tab is rebuilt (#1326's measurements); restore uses it.
import type { SheetsHttpTransport } from "../src/00_Source/GoogleSheets/GoogleSheetsAPI.ts";

const readRetry = {
  windowMilliseconds: 60_000,
  pauseMilliseconds: 5_000,
} as const;

// The live transport's message for a reply with HTTP 500.
const serverErrorMessage = /^Sheets API 500 /;

// Time for the retry; a test's stand-in moves on with no real wait.
export interface RetryClock {
  now: () => Date;
  pause: (milliseconds: number) => void;
}

// A write is sent once: a retried batchUpdate could land twice.
export function retriedReads(
  transport: SheetsHttpTransport,
  { now, pause }: RetryClock,
): SheetsHttpTransport {
  return (request) => {
    if (request.method !== "GET") return transport(request);
    const giveUpAt = now().getTime() + readRetry.windowMilliseconds;
    function attempt(): unknown {
      try {
        return transport(request);
      } catch (error) {
        if (!isServerError(error) || now().getTime() >= giveUpAt) throw error;
        pause(readRetry.pauseMilliseconds);
        return attempt();
      }
    }
    return attempt();
  };
}

// Blocks the thread, as the transport's synchronous requests already do.
export function pauseThread(milliseconds: number): void {
  Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, milliseconds);
}

function isServerError(error: unknown): boolean {
  return error instanceof Error && serverErrorMessage.test(error.message);
}
