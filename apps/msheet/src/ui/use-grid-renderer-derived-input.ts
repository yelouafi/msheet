import { useMemo } from "react";
import { useSelectionSpillAnchor } from "../store/fill-handle-selectors";
import { useFormulaRefs } from "../store/formula-editor-selectors";
import type { SelectGridRendererBaseInput } from "./grid-renderer-base-input-selector";

export type GridRendererDerivedInput = Pick<
  SelectGridRendererBaseInput,
  "cellFormulaRefs" | "spillAnchor"
>;

export function useGridRendererDerivedInput(): GridRendererDerivedInput {
  const spillAnchor = useSelectionSpillAnchor();
  const cellFormulaRefs = useFormulaRefs();

  return useMemo(
    () => ({
      cellFormulaRefs,
      spillAnchor,
    }),
    [
      cellFormulaRefs,
      spillAnchor,
    ],
  );
}
