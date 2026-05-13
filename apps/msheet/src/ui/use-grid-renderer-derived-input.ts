import { useMemo } from "react";
import { useSelectionSpillAnchor } from "../store/fill-handle-selectors";
import { useFormulaRefs } from "../store/formula-editor-selectors";
import type { SelectGridRendererStateInput } from "./grid-renderer-state-selector";

export type GridRendererDerivedInput = Pick<
  SelectGridRendererStateInput,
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
