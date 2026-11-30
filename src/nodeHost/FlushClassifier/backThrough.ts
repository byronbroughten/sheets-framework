import type {
  CellBack,
  GridCell,
  TrackerLayer,
} from "./flushClassifierTypes.ts";

// Where a cell that stands after every layer stood before them, or why it stood nowhere.
export function backThrough(layers: TrackerLayer[], cell: GridCell): CellBack {
  let current = cell;
  for (const layer of layers.toReversed()) {
    const earlier = layer.back(current);
    if ("kind" in earlier) return earlier;
    current = earlier;
  }
  return current;
}
