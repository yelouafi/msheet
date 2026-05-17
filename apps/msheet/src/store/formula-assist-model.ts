import { session } from "./spreadsheet-runtime";

export function getFormulaAssistModel() {
  return session.getFormulaAssistModel();
}

export function getFormulaAssistState() {
  return session.getFormulaAssistState();
}

export function getFormulaArgumentSeparator(): string {
  return session.getFormulaArgumentSeparator();
}

export function getFormulaBarDisplayValue(): string {
  return session.getFormulaBarDisplayValue();
}

export function setFormulaAutocompleteIndex(index: number): void {
  session.setFormulaAutocompleteIndex(index);
}

export function setFormulaSignatureOptionIndex(index: number): void {
  session.setFormulaSignatureOptionIndex(index);
}

export function applyFormulaAutocomplete(index?: number): boolean {
  const applied = session.applyFormulaAutocomplete(index);
  if (applied) session.dismissClipboardOverlay();
  return applied;
}

export function applyFormulaSignatureOption(value: string): boolean {
  const applied = session.applyFormulaSignatureOption(value);
  if (applied) session.dismissClipboardOverlay();
  return applied;
}

export function dismissFormulaAutocomplete(): void {
  session.dismissFormulaAutocomplete();
}

export function handleFormulaAssistKey(key: string): boolean {
  const handled = session.handleFormulaAssistKey({ key });
  if (handled && (key === "Enter" || key === "Tab")) {
    session.dismissClipboardOverlay();
  }
  return handled;
}
