import { useMemo } from "react";
import { useFormulaRefs } from "../store/formula-editor-selectors";
import type { SelectGridRendererStoreAdapterInput } from "./grid-renderer-store-adapter";

export type GridRendererDerivedInput = Pick<
  SelectGridRendererStoreAdapterInput,
  "cellFormulaRefs"
>;

export function useGridRendererDerivedInput(): GridRendererDerivedInput {
  const cellFormulaRefs = useFormulaRefs();

  return useMemo(
    () => ({
      cellFormulaRefs,
    }),
    [
      cellFormulaRefs,
    ],
  );
}
