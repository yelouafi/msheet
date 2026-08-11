import type { KeyboardEvent, ReactNode } from "react";
import {
  focusMenuElement,
  focusRelativeMenuElement,
  getFocusableMenuElements,
} from "./menu-keyboard";

export const MENU_SURFACE_CLASS =
  "rounded-lg border border-gray-200 bg-white p-1 text-[12px] text-gray-800 shadow-[0_12px_36px_rgba(15,23,42,0.18)]";

export function getMenuItemClass({
  destructive = false,
  disabled = false,
}: {
  destructive?: boolean;
  disabled?: boolean;
} = {}): string {
  if (disabled) {
    return "flex min-h-8 w-full cursor-not-allowed items-center gap-2 rounded-md px-2.5 py-1.5 text-left text-gray-300";
  }
  return `flex min-h-8 w-full items-center gap-2 rounded-md px-2.5 py-1.5 text-left ${
    destructive
      ? "text-red-700 hover:bg-red-50 focus:bg-red-50"
      : "text-gray-700 hover:bg-gray-100 focus:bg-gray-100"
  } outline-none`;
}

export function MenuShortcut({ children }: { children: ReactNode }) {
  return <kbd className="ml-auto shrink-0 text-[10px] text-gray-400">{children}</kbd>;
}

export function MenuSeparator() {
  return <div className="my-1 h-px bg-gray-100" role="separator" />;
}

export function handleMenuKeyboardNavigation(event: KeyboardEvent<HTMLElement>): void {
  const items = getFocusableMenuElements(event.currentTarget);
  if (items.length === 0) return;
  const active = document.activeElement instanceof HTMLElement ? document.activeElement : null;
  if (
    (event.key === "Enter" || event.key === " ")
    && active instanceof HTMLButtonElement
    && event.currentTarget.contains(active)
  ) {
    event.preventDefault();
    active.click();
  } else if (event.key === "ArrowDown" || event.key === "ArrowUp") {
    event.preventDefault();
    focusRelativeMenuElement(items, active, event.key === "ArrowDown" ? 1 : -1);
  } else if (event.key === "Home" || event.key === "End") {
    event.preventDefault();
    focusMenuElement(event.key === "Home" ? items[0] : items[items.length - 1]);
  }
}
