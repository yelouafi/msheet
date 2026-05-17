import { interaction, session, type KeyInput } from "./spreadsheet-runtime";

function shouldPreserveClipboardOverlayForGridKey(input: KeyInput): boolean {
  const { key, shift = false, meta = false, ctrl = false, alt = false } = input;
  if (alt) return false;
  if (key === "ArrowUp" || key === "ArrowDown" || key === "ArrowLeft" || key === "ArrowRight") {
    return true;
  }
  if (key === "Tab") return true;
  if (key === "Enter" && shift && !meta && !ctrl) return true;
  return false;
}

export function handleGridKey(input: KeyInput): boolean {
  const handled = interaction.handleGridKey(input);
  if (handled && !shouldPreserveClipboardOverlayForGridKey(input)) {
    session.dismissClipboardOverlay();
  }
  return handled;
}

export function focusGrid(): void {
  interaction.focusGrid();
}
