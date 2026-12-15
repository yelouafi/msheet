import type {KeyboardEvent} from "react";
import {focusMenuElement} from "../menu-keyboard";

/**
 * The one menu keyboard model (docs/ui-shell.md, "Behavior hooks"): DOM focus only, so items keep their own click
 * handlers.
 *
 * - ArrowDown/ArrowUp move to the next/previous item and wrap; Home/End go to the first/last item.
 * - Enter and Space click the focused button (once: the native activation is prevented); Enter also toggles a focused
 *   checkbox or radio.
 * - Typeahead (when enabled) moves to the next item whose label starts with the typed characters; typing the same
 *   character again cycles through the items starting with it.
 * - Keys with Ctrl, Alt or Meta, keys whose default was already prevented, and the native keys of a focused text field
 *   or select (a text field gives up only ArrowDown/ArrowUp) are left alone.
 *
 * Returns whether it handled the key; the caller then stops its propagation (a menu rendered inside the grid or the
 * toolbar must not let those handlers act on it as well).
 */
export interface MenuNavigationOptions {
  /** The items to move between, in order. Default: the enabled menu items of `event.currentTarget` (not nested menus'). */
  items?: readonly HTMLElement[];
  typeahead?: boolean;
}

const TYPEAHEAD_RESET_MS = 500;
const typeaheadState = new WeakMap<Element, {text: string; at: number}>();

/** The enabled menu items that belong to `menu` itself (an inline nested menu keeps its own). */
export function getMenuItems(menu: Element): HTMLElement[] {
  return Array.from(menu.querySelectorAll<HTMLElement>('[role^="menuitem"]')).filter(item =>
    item.closest('[role="menu"]') === menu && !item.matches(":disabled") && item.getAttribute("aria-disabled") !== "true" && !item.closest("[hidden]"));
}

/** Focuses the first or last enabled item of a menu; false when it has none. */
export function focusMenuItem(menu: Element | null | undefined, which: "first" | "last"): boolean {
  const items = menu ? getMenuItems(menu) : [];
  return focusMenuElement(which === "first" ? items[0] : items[items.length - 1]);
}

const isTextField = (element: Element) => element instanceof HTMLTextAreaElement || (element instanceof HTMLElement && element.isContentEditable)
  || element instanceof HTMLInputElement && /^(date|datetime-local|email|month|number|password|search|tel|text|time|url|week)$/.test(element.type);
const isToggle = (element: Element | null): element is HTMLInputElement => element instanceof HTMLInputElement && (element.type === "checkbox" || element.type === "radio");
const itemLabel = (item: HTMLElement) => (item.dataset.typeaheadLabel ?? item.getAttribute("aria-label") ?? item.textContent ?? "").trim().toLowerCase();

function typeahead(menu: Element, items: readonly HTMLElement[], current: number, key: string): boolean {
  const now = Date.now(), previous = typeaheadState.get(menu);
  const text = (previous && now - previous.at < TYPEAHEAD_RESET_MS ? previous.text : "") + key.toLowerCase();
  typeaheadState.set(menu, {text, at: now});
  // Repeating one character cycles through the items starting with it; otherwise the current item may still match.
  const cycling = text.length > 1 && [...text].every(character => character === text[0]);
  const search = cycling ? text[0]! : text, start = cycling || text.length === 1 ? current + 1 : Math.max(0, current);
  for (let offset = 0; offset < items.length; offset++) {
    const item = items[(start + offset) % items.length]!;
    if (itemLabel(item).startsWith(search)) return focusMenuElement(item);
  }
  return false;
}

/** Applies the menu keyboard model to a keydown on a menu (or menu-like surface). Returns whether it handled the key. */
export function navigateMenu(event: KeyboardEvent<HTMLElement>, {items, typeahead: withTypeahead = false}: MenuNavigationOptions = {}): boolean {
  if (event.defaultPrevented || event.altKey || event.ctrlKey || event.metaKey || event.nativeEvent.isComposing) return false;
  const target = event.target instanceof HTMLElement ? event.target : null;
  if (event.key === "Enter" && isToggle(target)) {event.preventDefault(); target.click(); return true;}
  if (target && (target instanceof HTMLSelectElement || isTextField(target) && event.key !== "ArrowDown" && event.key !== "ArrowUp")) return false;
  const list = items ?? getMenuItems(event.currentTarget);
  const active = document.activeElement instanceof HTMLElement ? document.activeElement : null;
  const current = active ? list.indexOf(active) : -1;
  if ((event.key === "Enter" || event.key === " ") && active instanceof HTMLButtonElement && event.currentTarget.contains(active)) {
    event.preventDefault(); active.click(); return true;
  }
  if (list.length === 0) return false;
  let next: HTMLElement | undefined;
  if (event.key === "ArrowDown") next = list[current === -1 ? 0 : (current + 1) % list.length];
  else if (event.key === "ArrowUp") next = list[current === -1 ? list.length - 1 : (current - 1 + list.length) % list.length];
  else if (event.key === "Home") next = list[0];
  else if (event.key === "End") next = list[list.length - 1];
  else if (withTypeahead && event.key.length === 1 && event.key !== " ") {
    event.preventDefault();
    typeahead(event.currentTarget, list, current, event.key);
    return true;
  } else return false;
  event.preventDefault();
  focusMenuElement(next);
  return true;
}

/**
 * Keyboard wiring for a `role="menu"` element: runs `onKeyDown` first, then the menu model (with typeahead), and stops
 * the propagation of handled keys.
 */
export function useMenu({onKeyDown}: {onKeyDown?(event: KeyboardEvent<HTMLElement>): void} = {}) {
  return {role: "menu" as const, onKeyDown(event: KeyboardEvent<HTMLElement>) {
    onKeyDown?.(event);
    if (navigateMenu(event, {typeahead: true})) event.stopPropagation();
  }};
}
