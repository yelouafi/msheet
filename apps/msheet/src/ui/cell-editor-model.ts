import type { FormulaAutocompleteMenuPlacement } from "./FormulaAutocompleteMenu";

export function isFormulaBarActiveElement(activeElement: Element | null): boolean {
  return (
    typeof HTMLTextAreaElement !== "undefined"
    && activeElement instanceof HTMLTextAreaElement
    && activeElement.getAttribute("aria-label") === "Formula bar"
  );
}

export function getCellEditorMenuVisibility({
  formulaAutocompleteAvailable,
  isEditorFocused,
  isFormulaBarActive,
  keyboardTarget,
}: {
  formulaAutocompleteAvailable: boolean;
  isEditorFocused: boolean;
  isFormulaBarActive: boolean;
  keyboardTarget: string;
}): {
  showAutocompleteMenu: boolean;
  showSignatureHelp: boolean;
} {
  return {
    showAutocompleteMenu: (
      keyboardTarget === "editor"
      && !isFormulaBarActive
      && (isEditorFocused || formulaAutocompleteAvailable)
    ),
    showSignatureHelp: keyboardTarget === "editor" && !isFormulaBarActive,
  };
}

export function getCellEditorPreferredSignaturePlacement(
  autocompletePlacement: FormulaAutocompleteMenuPlacement | null,
): FormulaAutocompleteMenuPlacement | null {
  if (autocompletePlacement === "above") return "below";
  if (autocompletePlacement === "below") return "above";
  return null;
}
