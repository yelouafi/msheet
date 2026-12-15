import {getWorkbookShortcutLabel, KEYBOARD_PLATFORM_NAME_EXPRESSION, keyboardPlatformFromName} from "../../src/ui/workbook-shortcuts";

/** The shortcut label the page shows for a command, from the shortcut tables and the page's own platform (⌘ on Mac). */
export async function pageShortcutLabel(view: Bun.WebView, commandId: string): Promise<string> {
  const label = getWorkbookShortcutLabel(commandId, keyboardPlatformFromName(String(await view.evaluate(KEYBOARD_PLATFORM_NAME_EXPRESSION))));
  if (!label) throw new Error(`No shortcut is bound to ${commandId}`);
  return label;
}

/** A toolbar tooltip with its shortcut, as `Bold (Ctrl+B)` or `Bold (⌘B)`. */
export async function pageShortcutTitle(view: Bun.WebView, label: string, commandId: string): Promise<string> {
  return `${label} (${await pageShortcutLabel(view, commandId)})`;
}
