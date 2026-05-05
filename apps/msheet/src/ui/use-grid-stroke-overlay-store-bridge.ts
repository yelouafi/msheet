import { useCellMergeState } from "../store/selectors";

export type GridStrokeCellMergeState = ReturnType<typeof useCellMergeState>;

export function useGridStrokeCellMergeState(
  row: number,
  col: number,
): GridStrokeCellMergeState {
  return useCellMergeState(row, col);
}
