import {WORKBOOK_GRID_SHORTCUTS, getShortcutLabel, type KeyboardPlatform, type ShortcutBinding} from "@msheet/interaction";

/**
 * App host commands' shortcuts, keyed by host or catalog command id (docs/ui-shell.md, "Ownership"). `listener` keeps
 * each binding with the guards it has always had: `document` (file, finder and AutoSum: also live outside the
 * workspace root's focus, idle while editing or a blocking dialog is open), `workspace` (the workspace's capture
 * handler: idle while a shortcut-blocking surface is open) or `window` (Save: a capture-phase window listener cancels
 * the browser's own action in every focus context, editing and dialogs included).
 */
export interface WorkspaceShortcutBinding extends ShortcutBinding {
  readonly context: "workspace";
  readonly listener: "document" | "workspace" | "window";
}

export const WORKSPACE_SHORTCUTS: readonly WorkspaceShortcutBinding[] = [
  {commandId: "command-finder", context: "workspace", listener: "document", chords: [{key: "/", code: "Slash", alt: true}, {key: "p", primary: true, shift: true}]},
  {commandId: "file-new-workbook", context: "workspace", listener: "document", chords: [{key: "n", primary: true}]},
  {commandId: "file-open-workbook", context: "workspace", listener: "document", chords: [{key: "o", primary: true}]},
  {commandId: "file-save", context: "workspace", listener: "window", chords: [{key: "s", primary: true}]},
  {commandId: "file-save-as", context: "workspace", listener: "document", chords: [{key: "s", primary: true, shift: true}]},
  {commandId: "print", context: "workspace", listener: "document", chords: [{key: "p", primary: true}]},
  {commandId: "formula-suggestion-sum", context: "workspace", listener: "document", chords: [{key: "=", code: "Equal", alt: true}]},
  {commandId: "find", context: "workspace", listener: "workspace", chords: [{key: "f", primary: true}]},
  {commandId: "replace", context: "workspace", listener: "workspace", chords: [{key: "h", primary: true}]},
  {commandId: "go-to", context: "workspace", listener: "workspace", chords: [{key: "g", primary: true}, {key: "F5"}]},
  {commandId: "insert-hyperlink", context: "workspace", listener: "workspace", chords: [{key: "k", primary: true}]},
  {commandId: "create-table", context: "workspace", listener: "workspace", chords: [{key: "t", primary: true}]},
  // Excel's Ctrl++ (Shift+= on US layouts reports "+") and Ctrl+-.
  {commandId: "insert-cells", context: "workspace", listener: "workspace", chords: [{key: "=", primary: true, shift: true}, {key: "+", primary: true, shift: true}]},
  {commandId: "delete-cells", context: "workspace", listener: "workspace", chords: [{key: "-", primary: true}]},
  // Google Sheets' Hide menus (docs/ui-shell.md, "Shell layout").
  {commandId: "view-menus", context: "workspace", listener: "workspace", chords: [{key: "f", primary: true, shift: true}]},
];

/** Every shortcut the app shows: interaction's grid keys and the app's host commands. */
export const ALL_WORKBOOK_SHORTCUTS: readonly ShortcutBinding[] = [...WORKBOOK_GRID_SHORTCUTS, ...WORKSPACE_SHORTCUTS];

/** Labels only: Ctrl and Cmd both match everywhere. */
export function detectKeyboardPlatform(): KeyboardPlatform {
  if (typeof navigator === "undefined") return "other";
  return keyboardPlatformFromName((navigator as Navigator & {userAgentData?: {platform?: string}}).userAgentData?.platform || navigator.platform || navigator.userAgent);
}

/** The platform an OS name (`navigator.platform`, user agent) reports: Apple systems show ⌘ labels. */
export function keyboardPlatformFromName(name: string): KeyboardPlatform {
  return /mac|iphone|ipad|ipod/i.test(name) ? "mac" : "other";
}

/** The page expression `detectKeyboardPlatform` reads, for tests that drive a browser. */
export const KEYBOARD_PLATFORM_NAME_EXPRESSION = "navigator.userAgentData?.platform || navigator.platform || navigator.userAgent";

/** The label menus, the command finder and tooltips show for a command, from the shortcut tables. */
export function getWorkbookShortcutLabel(commandId: string, platform: KeyboardPlatform = detectKeyboardPlatform()): string | undefined {
  return getShortcutLabel(ALL_WORKBOOK_SHORTCUTS, commandId, platform);
}
