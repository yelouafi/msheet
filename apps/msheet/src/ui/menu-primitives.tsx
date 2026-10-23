import type { KeyboardEvent, ReactNode } from "react";
import { getFocusableMenuElements } from "./menu-keyboard";
import { navigateMenu } from "./kit/use-menu";

export const MENU_SURFACE_CLASS =
  "rounded-popover border border-border bg-surface p-1 text-control text-fg shadow-popover";

export function getMenuItemClass({
  destructive = false,
  disabled = false,
}: {
  destructive?: boolean;
  disabled?: boolean;
} = {}): string {
  if (disabled) {
    return "flex min-h-8 w-full cursor-not-allowed items-center gap-2 rounded-md px-2.5 py-1.5 text-left text-fg-disabled";
  }
  return `flex min-h-8 w-full items-center gap-2 rounded-md px-2.5 py-1.5 text-left ${
    destructive
      ? "text-danger hover:bg-danger-subtle focus:bg-danger-subtle"
      : "text-fg-secondary hover:bg-surface-hover focus:bg-surface-hover"
  } outline-none`;
}

export function MenuShortcut({ children }: { children: ReactNode }) {
  return <kbd className="ml-auto shrink-0 text-caption text-fg-muted">{children}</kbd>;
}

export function MenuSeparator() {
  return <div className="my-1 h-px bg-surface-hover" role="separator" />;
}

/** The kit menu keyboard model (`navigateMenu`) over a surface's focusable controls, for menus not yet on the kit Menu. */
export function handleMenuKeyboardNavigation(
  event: KeyboardEvent<HTMLElement>,
  items = getFocusableMenuElements(event.currentTarget),
): void {
  navigateMenu(event, { items });
}
