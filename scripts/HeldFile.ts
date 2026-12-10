// The entered-data gate's terminal half, shared by sync and chores: the --confirm token and the dry run's held list on disk.
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join, relative } from "node:path";

import type {
  DryRunHeld,
  HeldBlock,
} from "../src/01_SpreadsheetSchema/configReaders/dryRunHeld.ts";
import type { ForcedTrait } from "../src/01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import type {
  ConfirmedList,
  HeldList,
} from "../src/nodeHost/EnteredDataGate.ts";
import type { HeldItem } from "../src/nodeHost/FlushClassifier/flushClassifierTypes.ts";

// Each command keeps its own held file, so a chore's dry run never covers a sync's send.
const heldFileNames = {
  sync: "sync-held.json",
  chore: "chore-held.json",
} as const;

export type HeldFileCommand = keyof typeof heldFileNames;

interface HeldFileContents {
  target: string;
  // Undefined when nothing held is unrestorable, so a plain --send sends it.
  token: string | undefined;
  // Each flush's unrestorable items, the ones the token covers and the gate compares.
  unrestorableFlushes: HeldItem[][];
  // Every held item, restorable ones included, for the reader.
  flushes: HeldItem[][];
}

export interface DryRunHeldProps {
  heldList: HeldList;
  target: string;
  // What the gate's send snapshot forces; a chore forces none.
  forcedTraits: ForcedTrait[];
}

export interface HeldFileProps {
  packageDir: string;
  command: HeldFileCommand;
  isSending: boolean;
  confirmToken: string | undefined;
}

// The dry run's held list on disk, which a send with --confirm reads back.
export class HeldFile {
  static init(props: HeldFileProps): HeldFile {
    return new HeldFile(props);
  }

  readonly path: string;
  readonly isSending: boolean;
  readonly confirmToken: string | undefined;

  constructor({ packageDir, command, isSending, confirmToken }: HeldFileProps) {
    // In the package's .probe/, beside the probe's output, since it holds live cell values and is never committed.
    this.path = join(packageDir, ".probe", heldFileNames[command]);
    this.isSending = isSending;
    this.confirmToken = confirmToken;
  }

  // Undefined when the file is missing or isn't a held list; the gate compares each entry with the flush it judges.
  get unrestorableFlushes(): unknown[][] | undefined {
    if (!existsSync(this.path)) return undefined;
    try {
      const { unrestorableFlushes }: { unrestorableFlushes?: unknown } =
        JSON.parse(readFileSync(this.path, "utf8"));
      if (!Array.isArray(unrestorableFlushes)) return undefined;
      if (
        !unrestorableFlushes.every((flush): flush is unknown[] =>
          Array.isArray(flush),
        )
      ) {
        return undefined;
      }
      return unrestorableFlushes;
    } catch {
      return undefined;
    }
  }
  // A send's token, with the dry run's held list it covers; a missing or unreadable held file leaves the list undefined, so the gate counts it mismatched.
  get confirmedList(): ConfirmedList | undefined {
    const { isSending, confirmToken } = this;
    if (!isSending || confirmToken === undefined) return undefined;
    return {
      token: confirmToken,
      unrestorableFlushes: this.unrestorableFlushes,
    };
  }

  // Writes a dry run's held items with their values to the held file, only when some flush held one; undefined when nothing is held or forced.
  async dryRunHeld({
    heldList,
    target,
    forcedTraits,
  }: DryRunHeldProps): Promise<DryRunHeld | undefined> {
    const { flushes, unrestorableFlushes } = heldList;
    const isHolding = flushes.some((items) => items.length > 0);
    if (!isHolding && forcedTraits.length === 0) return undefined;
    const { heldGroups, forcedTraitGroups } =
      await import("../src/nodeHost/heldGroups.ts");
    let block: HeldBlock | undefined;
    if (isHolding) {
      const isUnrestorable = unrestorableFlushes.some(
        (items) => items.length > 0,
      );
      const token = isUnrestorable ? heldList.token : undefined;
      this._write({ target, token, unrestorableFlushes, flushes });
      block = {
        groups: heldGroups(heldList),
        token,
        fullListPath: relative(process.cwd(), this.path),
      };
    }
    return { block, forcedGroups: forcedTraitGroups(forcedTraits) };
  }
  _write(contents: HeldFileContents): void {
    mkdirSync(dirname(this.path), { recursive: true });
    writeFileSync(this.path, `${JSON.stringify(contents, null, 2)}\n`);
  }
}

// The token after `--confirm`, which the dry run printed beside its held list.
export function parseConfirmToken(argv: string[]): string | undefined {
  const index = argv.indexOf("--confirm");
  if (index === -1) return undefined;
  const token = argv[index + 1];
  if (token === undefined || token.startsWith("--")) {
    throw new Error("--confirm takes the token the dry run printed.");
  }
  return token;
}
