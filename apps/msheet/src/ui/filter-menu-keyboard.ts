import type {KeyboardEvent} from "react";
import {getFocusableMenuElements} from "./menu-keyboard";
import {navigateMenu} from "./kit/use-menu";

/** The kit menu keyboard model over a filter surface's controls; text and select controls retain their native keys. */
export function handleFilterMenuNavigation(event: KeyboardEvent<HTMLDivElement>, readControls?: () => HTMLElement[]) {
  if (event.shiftKey) return;
  navigateMenu(event, {items: readControls?.() ?? getFocusableMenuElements(event.currentTarget)});
}
