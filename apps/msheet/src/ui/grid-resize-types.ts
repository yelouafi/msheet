export type GridResizeAxis = "column" | "row";

export interface GridResizePreview {
  axis: GridResizeAxis;
  currentClientPos: number;
  size: number;
}
