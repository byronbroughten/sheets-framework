import { backThrough } from "./backThrough.ts";
import type {
  BoundedRange,
  CellOrigin,
  CellWrite,
  DimensionMove,
  DimensionShift,
  GoogleGridRange,
  GridCell,
  GridSize,
  RangeCut,
  ShiftDimension,
  TrackerLayer,
} from "./flushClassifierTypes.ts";
import { CutLayer } from "./FlushTracker/CutLayer.ts";
import { MoveLayer } from "./FlushTracker/MoveLayer.ts";
import { ShiftLayer } from "./FlushTracker/ShiftLayer.ts";
import { Grid } from "./Grid.ts";
import { SendCellWrites } from "./SendCellWrites.ts";

interface TrackedCut extends RangeCut {
  writes: CellWrite[];
}

// Maps a cell as it stands partway through a flush, or a later flush judged against the same reads, back to the cell the run read, one request at a time.
export class FlushTracker {
  private layers: TrackerLayer[];
  private cellWrites: SendCellWrites;
  private gridSizes: Map<number, GridSize>;
  private addedTableIds: Set<string>;
  // Once a request inserted, deleted, moved or cut cells, a read cell's index may no longer name the cell standing there.
  hasShiftedCells: boolean;
  // Once a findReplace or an unmeasured request ran, a read cell may no longer hold what was read.
  hasUntoldChanges: boolean;
  constructor(
    gridSizes: Map<number, GridSize>,
    cellWrites: SendCellWrites = new SendCellWrites(),
  ) {
    this.layers = [];
    this.cellWrites = cellWrites;
    this.gridSizes = new Map(gridSizes);
    this.addedTableIds = new Set();
    this.hasShiftedCells = false;
    this.hasUntoldChanges = false;
  }
  // The grid as the requests so far left it, which later requests leave as it is; it records no writes.
  copy(): FlushTracker {
    const copy = new FlushTracker(this.gridSizes);
    copy.layers = [...this.layers];
    copy.addedTableIds = new Set(this.addedTableIds);
    copy.hasShiftedCells = this.hasShiftedCells;
    copy.hasUntoldChanges = this.hasUntoldChanges;
    return copy;
  }
  resolve(cell: GridCell): CellOrigin {
    const back = backThrough(this.layers, cell);
    return "kind" in back ? back : { kind: "read", cell: back };
  }
  // Where a read range's cells stand now, the inverse of resolve; undefined once a request split them.
  follow(range: BoundedRange): BoundedRange | undefined {
    let current: BoundedRange | undefined = range;
    for (const layer of this.layers) {
      if (current === undefined) return undefined;
      current = layer.forward(current);
    }
    return current;
  }
  // Undefined when an open bound meets a tab whose size no read gave.
  bounded(range: GoogleGridRange): BoundedRange | undefined {
    return Grid.bounded(range, this.gridSizes.get(range.sheetId ?? 0));
  }
  isTableAdded(tableId: string): boolean {
    return this.addedTableIds.has(tableId);
  }
  shift(shift: DimensionShift): this {
    if (shift.band === undefined || shift.count > 0) {
      this.grow(shift.sheetGid, shift.dimension, shift.count);
    }
    this._pushLayer(new ShiftLayer(shift));
    this.hasShiftedCells = true;
    return this;
  }
  grow(sheetGid: number, dimension: ShiftDimension, count: number): this {
    const size = this.gridSizes.get(sheetGid);
    if (size !== undefined) {
      this.gridSizes.set(sheetGid, Grid.grown(size, dimension, count));
    }
    return this;
  }
  move(move: DimensionMove): this {
    this._pushLayer(new MoveLayer(move));
    this.hasShiftedCells = true;
    return this;
  }
  // Writes: the cells it moves within its own source, and those it empties.
  cut({ writes, ...cut }: TrackedCut): this {
    const layer = new CutLayer(cut);
    this.layers.push(layer);
    this.cellWrites.record({ kind: "cut", source: cut.source, layer, writes });
    this.hasShiftedCells = true;
    return this;
  }
  write(writes: CellWrite[]): this {
    const written = new Set(writes.map(({ cell }) => Grid.cellKey(cell)));
    this.cellWrites.record({ kind: "write", writes });
    this.layers.push(
      inPlace((cell) =>
        written.has(Grid.cellKey(cell)) ? { kind: "written" } : cell,
      ),
    );
    return this;
  }
  reorder(range: GoogleGridRange): this {
    this._pushLayer(
      inPlace((cell) =>
        Grid.isInRange(range, cell) ? { kind: "reordered" } : cell,
      ),
    );
    return this;
  }
  addSheet(sheetGid: number, size: GridSize): this {
    this.gridSizes.set(sheetGid, size);
    this._pushLayer(
      inPlace((cell) =>
        cell.sheetGid === sheetGid ? { kind: "created" } : cell,
      ),
    );
    return this;
  }
  addTable(tableId: string): this {
    this.addedTableIds.add(tableId);
    return this;
  }
  recordFindReplace(): this {
    this.hasUntoldChanges = true;
    this.cellWrites.record({ kind: "findReplace" });
    return this;
  }
  // A request that may have written or moved cells the tracker can't name.
  recordUnmeasured(): this {
    this.hasUntoldChanges = true;
    this.cellWrites.record({ kind: "unmeasured" });
    return this;
  }
  private _pushLayer(layer: TrackerLayer): void {
    this.layers.push(layer);
    this.cellWrites.record({ kind: "layer", layer });
  }
}

// A request that changes what cells hold but moves none, so a range stands where it stood.
function inPlace(back: TrackerLayer["back"]): TrackerLayer {
  return { back, forward: (range) => range };
}
