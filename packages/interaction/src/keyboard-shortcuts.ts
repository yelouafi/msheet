import type {KeyInput} from "./input-types";

/** The host reports the platform; packages never read `navigator`. It only changes labels, never matching. */
export type KeyboardPlatform = "mac" | "other";

/**
 * One key combination. `primary` is Ctrl or Cmd: both match on every platform, and labels show ⌘ on Mac and Ctrl
 * elsewhere. `key` is `KeyboardEvent.key` (letters lowercase). `code` is a `KeyboardEvent.code` fallback for Alt chords,
 * because Option changes the produced character on Mac (Option+/ yields "÷").
 */
export interface KeyChord {
  readonly key: string;
  readonly code?: string;
  readonly primary?: boolean;
  /** Control only on every platform, including Mac. */
  readonly ctrl?: boolean;
  readonly shift?: boolean;
  readonly alt?: boolean;
}

/**
 * Where a binding is live: grid focus (interaction), anywhere in the workspace (app host commands), or while a field
 * picks a reference from the grid (`referencePick`, wherever focus is: it ranks above closing the top surface and above
 * grid keys).
 */
export type ShortcutContext = "grid" | "workspace" | "referencePick";

/** Shortcuts keyed by command id. The first chord is the one labels show. */
export interface ShortcutBinding {
  readonly commandId: string;
  readonly context: ShortcutContext;
  readonly chords: readonly KeyChord[];
  /** Delivered by the browser's clipboard events, not by keydown: listed for labels and uniqueness only. */
  readonly native?: boolean;
}

/** Grid keys owned by interaction (`handleGridKey`). */
export const WORKBOOK_GRID_SHORTCUTS: readonly ShortcutBinding[] = [
  {commandId: "undo", context: "grid", chords: [{key: "z", primary: true}]},
  {commandId: "redo", context: "grid", chords: [{key: "y", primary: true}, {key: "z", primary: true, shift: true}]},
  {commandId: "cut", context: "grid", chords: [{key: "x", primary: true}], native: true},
  {commandId: "copy", context: "grid", chords: [{key: "c", primary: true}], native: true},
  {commandId: "paste", context: "grid", chords: [{key: "v", primary: true}], native: true},
  {commandId: "format-bold", context: "grid", chords: [{key: "b", primary: true}]},
  {commandId: "format-italic", context: "grid", chords: [{key: "i", primary: true}]},
  {commandId: "format-underline", context: "grid", chords: [{key: "u", primary: true}]},
  {commandId: "fill-down", context: "grid", chords: [{key: "d", primary: true}]},
  {commandId: "fill-right", context: "grid", chords: [{key: "r", primary: true}]},
  {commandId: "clear-content", context: "grid", chords: [{key: "Delete"}, {key: "Backspace"}]},
  // Excel's filter toggle: creates the filter, or clears the sheet's filters when it has some (`clear-filter`).
  {commandId: "create-filter", context: "grid", chords: [{key: "l", primary: true, shift: true}]},
];

/** Selection gestures are navigation intents, separate from catalog/host commands.
 * macOS may take Ctrl+Space for input-source switching, as for Excel for Mac. */
export const WORKBOOK_GRID_SELECTION_SHORTCUTS: readonly ShortcutBinding[] = [
  {commandId: "select-all", context: "grid", chords: [{key: "a", primary: true}]},
  {commandId: "select-entire-column", context: "grid", chords: [{key: " ", ctrl: true}]},
  {commandId: "select-entire-row", context: "grid", chords: [{key: " ", shift: true}]},
];

/** Keys owned by an active reference pick (`resolveReferencePickKey`); they win over every other use of the key. */
export const WORKBOOK_REFERENCE_PICK_SHORTCUTS: readonly ShortcutBinding[] = [
  {commandId: "reference-pick-commit", context: "referencePick", chords: [{key: "Enter"}]},
  {commandId: "reference-pick-cancel", context: "referencePick", chords: [{key: "Escape"}]},
];

function normalizedKey(key: string) {
  return key.length === 1 ? key.toLowerCase() : key;
}

/** How a key press matches a chord: by its produced `key`, by the Alt chord's `code` fallback, or not at all. */
export function matchKeyChord(chord: KeyChord, input: KeyInput): "key" | "code" | null {
  if (input.composing) return null;
  if (chord.ctrl ? !input.ctrl || !!input.meta || chord.primary !== undefined : !!chord.primary !== !!(input.ctrl || input.meta)) return null;
  if (!!chord.shift !== !!input.shift || !!chord.alt !== !!input.alt) return null;
  if (normalizedKey(input.key) === chord.key) return "key";
  return chord.alt && chord.code !== undefined && input.code === chord.code ? "code" : null;
}

export function matchesKeyChord(chord: KeyChord, input: KeyInput): boolean {
  return matchKeyChord(chord, input) !== null;
}

/**
 * The keydown binding a key press selects, or null. A `key` match wins over another binding's `code` fallback, so a
 * layout that puts "/" on the Equal key still opens the finder. Native (clipboard event) bindings never match.
 */
export function findShortcut<Binding extends ShortcutBinding>(bindings: readonly Binding[], input: KeyInput): Binding | null {
  const live = bindings.filter(binding => !binding.native);
  return live.find(binding => binding.chords.some(chord => matchKeyChord(chord, input) === "key"))
    ?? live.find(binding => binding.chords.some(chord => matchKeyChord(chord, input) === "code")) ?? null;
}

function keyLabel(key: string) {
  return key === " " ? "Space" : key.length === 1 ? key.toUpperCase() : key;
}

/** ⌥⇧⌘ symbols in Apple's order on Mac; `Ctrl+Alt+Shift+X` elsewhere. */
export function formatKeyChord(chord: KeyChord, platform: KeyboardPlatform): string {
  if (platform === "mac") return `${chord.alt ? "⌥" : ""}${chord.shift ? "⇧" : ""}${chord.ctrl ? "⌃" : chord.primary ? "⌘" : ""}${keyLabel(chord.key)}`;
  return [chord.primary || chord.ctrl ? "Ctrl" : "", chord.alt ? "Alt" : "", chord.shift ? "Shift" : "", keyLabel(chord.key)].filter(Boolean).join("+");
}

/** The label of the command's first chord, if any binding names it. */
export function getShortcutLabel(bindings: readonly ShortcutBinding[], commandId: string, platform: KeyboardPlatform): string | undefined {
  const chord = bindings.find(binding => binding.commandId === commandId)?.chords[0];
  return chord ? formatKeyChord(chord, platform) : undefined;
}

/** A stable identity for "the same keys": Ctrl and Cmd are one, and an Alt chord is also reachable by its code. */
export function getKeyChordIdentities(chord: KeyChord): string[] {
  const modifiers = `${chord.primary || chord.ctrl ? "P" : ""}${chord.alt ? "A" : ""}${chord.shift ? "S" : ""}`;
  return [`${modifiers}:key:${chord.key}`, ...(chord.alt && chord.code ? [`${modifiers}:code:${chord.code}`] : [])];
}

export function shortcutContextsOverlap(left: ShortcutContext, right: ShortcutContext): boolean {
  return left === right || left === "workspace" || right === "workspace";
}
