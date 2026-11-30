import type { CellWrite, GridCell } from "./flushClassifierTypes.ts";

export function clearedWrites(cells: GridCell[]): CellWrite[] {
  return cells.map((cell) => ({ cell, after: { kind: "cleared" } }));
}
