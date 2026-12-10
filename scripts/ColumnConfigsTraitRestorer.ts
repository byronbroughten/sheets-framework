import { existsSync, readFileSync, writeFileSync } from "node:fs";

import { Val } from "@byronbroughten/utils/val";

import type {
  SnapshotEmptyValueAllowedTrait,
  SnapshotTrait,
} from "../src/01_SpreadsheetSchema/snapshotTraits.ts";
import type { CheckedFileTraits } from "../src/nodeHost/SendSnapshotRestorer.ts";

const emptyValueAllowedPattern = /"emptyValueAllowed": (true|false)/;

interface ColumnConfigsTraitRestorerProps {
  path: string;
  traits: SnapshotTrait[];
}

// A snapshot's emptyValueAllowed records, put back in the generated column configs by rewriting that one value on its column's line, so every other byte stays as it is.
export class ColumnConfigsTraitRestorer {
  readonly path: string;
  private readonly lines: string[];
  readonly checked: CheckedFileTraits;

  constructor({ path, traits }: ColumnConfigsTraitRestorerProps) {
    this.path = path;
    this.lines = existsSync(path) ? readFileSync(path, "utf8").split("\n") : [];
    this.checked = { restorable: [], changed: [] };
    for (const trait of traits) {
      if (trait.trait !== "emptyValueAllowed") continue;
      const canBeEmptyNow = this._valueNow(trait.columnId);
      if (canBeEmptyNow === trait.after) {
        this.checked.restorable.push(trait);
      } else if (canBeEmptyNow !== trait.before) {
        this.checked.changed.push(trait);
      }
    }
  }

  static read(
    props: ColumnConfigsTraitRestorerProps,
  ): ColumnConfigsTraitRestorer {
    return new ColumnConfigsTraitRestorer(props);
  }
  // Called only once the sheet's restore went through, so a refusal writes neither.
  write(): void {
    const { restorable } = this.checked;
    if (restorable.length === 0) return;
    const lines = [...this.lines];
    for (const trait of restorable) {
      const index = columnLineIndex(lines, trait.columnId);
      lines[index] = withEmptyValueAllowed(
        Val.assert(lines[index], "restorable column's configs line"),
        trait,
      );
    }
    writeFileSync(this.path, lines.join("\n"));
  }

  // Undefined where the file, its column's line or the value on it is gone, which no send left.
  private _valueNow(columnId: string): boolean | undefined {
    const line = this.lines[columnLineIndex(this.lines, columnId)];
    const match = line?.match(emptyValueAllowedPattern);
    if (match === undefined || match === null) return undefined;
    return match[1] === "true";
  }
}

// The generated file holds each column config on one line, its column ID unique across Tables.
function columnLineIndex(lines: string[], columnId: string): number {
  const key = `"columnId": ${JSON.stringify(columnId)}`;
  return lines.findIndex((line) => line.includes(key));
}

function withEmptyValueAllowed(
  line: string,
  { before }: SnapshotEmptyValueAllowedTrait,
): string {
  return line.replace(
    emptyValueAllowedPattern,
    `"emptyValueAllowed": ${String(before)}`,
  );
}
