import {WORKBOOK_GRID_SHORTCUTS, findShortcut, type KeyInput} from "@msheet/interaction";
import type {CommitFieldScope} from "./kit/use-commit-field";

const HISTORY_SHORTCUTS = WORKBOOK_GRID_SHORTCUTS.filter(binding => binding.commandId === "undo" || binding.commandId === "redo");
const NON_TEXT_INPUTS = new Set(["checkbox", "radio", "range", "button", "submit", "reset", "color"]);

/**
 * The workbook history command a key press in an inspector panel runs (docs/ui-shell.md, "Apply semantics"): the
 * grid's undo/redo chords from the shortcut table, on a non-text control (select, checkbox, radio, button) always, and
 * in a text field only when it is a commit field holding no draft; otherwise the browser's own text undo applies.
 * `panel` bounds the panel: keys from a popover portaled out of it, a modal or a card are not the panel's.
 */
export function getPanelHistoryCommand(input: KeyInput, target: EventTarget | null, panel: Element, scope: CommitFieldScope | null): "undo" | "redo" | null {
  const binding = findShortcut(HISTORY_SHORTCUTS, input);
  if (!binding || !(target instanceof Element) || !panel.contains(target)) return null;
  const command = binding.commandId as "undo" | "redo";
  if (target instanceof HTMLSelectElement || target instanceof HTMLButtonElement) return command;
  if (target instanceof HTMLInputElement && NON_TEXT_INPUTS.has(target.type)) return command;
  if (target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement) {
    const field = scope?.fieldFor(target);
    return field && !field.isDirty() ? command : null;
  }
  return null;
}
