export type GridContextMenuKind = "cell" | "row" | "column";

export interface GridContextMenuState {
  x: number;
  y: number;
  kind: GridContextMenuKind;
}
