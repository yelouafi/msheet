import type {KeyboardEvent} from "react";
import {clickFocusedToggleControl, shouldKeepNativeControlKeyHandling} from "./filter-header-menu-utils";
import {handleMenuKeyboardNavigation} from "./menu-primitives";

/** Browser focus only; text and select controls retain their native keys. */
export function handleFilterMenuNavigation(event: KeyboardEvent<HTMLDivElement>, readControls?: () => HTMLElement[]) {
  if (event.defaultPrevented || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return;
  const target = event.target instanceof HTMLElement ? event.target : null;
  if (event.key === "Enter" && clickFocusedToggleControl(target)) {event.preventDefault(); return;}
  if (shouldKeepNativeControlKeyHandling(target, event.key)) return;
  handleMenuKeyboardNavigation(event, readControls?.());
}
