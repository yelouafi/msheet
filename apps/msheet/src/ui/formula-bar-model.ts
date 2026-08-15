import type { FormulaAutocompleteMenuPlacement } from "./FormulaAutocompleteMenu";

interface FormulaBarSignatureHelpVisibilityInput {
  isCrossSheet: boolean;
  isFormulaBarActive: boolean;
  isFormulaBarFocused: boolean;
  keyboardTarget: string;
}

export function getFormulaBarSignatureHelpVisibility({
  isCrossSheet,
  isFormulaBarActive,
  isFormulaBarFocused,
  keyboardTarget,
}: FormulaBarSignatureHelpVisibilityInput): boolean {
  return (
    keyboardTarget === "editor"
    && (isCrossSheet || isFormulaBarFocused || isFormulaBarActive)
  );
}

export function getFormulaBarPreferredSignaturePlacement(
  autocompletePlacement: FormulaAutocompleteMenuPlacement | null,
): FormulaAutocompleteMenuPlacement | null {
  if (autocompletePlacement === "above") return "below";
  if (autocompletePlacement === "below") return "above";
  return null;
}
