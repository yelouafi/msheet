import { useMemo } from "react";
import { useSelectionSpillAnchor } from "../store/fill-handle-selectors";
import { useFormulaRefs } from "../store/formula-editor-selectors";
import type { SelectGridRendererStoreAdapterInput } from "./grid-renderer-store-adapter";

export type GridRendererDerivedInput = Pick<
  SelectGridRendererStoreAdapterInput,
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
