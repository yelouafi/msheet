import type {KeyboardEvent} from "react";
import {POPUP_SURFACE_SELECTOR} from "./kit/Popover";

/** Popups opened from the toolbar (kit menus and popover dialogs): keys inside them are theirs, and their controls are not toolbar stops. */
const POPUP = POPUP_SURFACE_SELECTOR;

/**
 * Toolbar roving focus (ArrowLeft/ArrowRight wrap, Home/End): DOM focus only, so controls keep their own input and
 * popup key behavior. Stops are the enabled, visible controls of this toolbar outside its popups; a closed popover's
 * surface is hidden, so only its trigger is a stop.
 */
export function handleToolbarKeyDown(event: KeyboardEvent<HTMLDivElement>) {
  if (event.defaultPrevented || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey
    || !["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)) return;
  const target = event.target;
  if (!(target instanceof HTMLElement) || target.closest(`input, textarea, select, [contenteditable="true"], ${POPUP}`)) return;
  const toolbar = event.currentTarget;
  const controls = Array.from(toolbar.querySelectorAll<HTMLElement>(
    'button:not(:disabled), input:not(:disabled), select:not(:disabled), [tabindex]:not([tabindex="-1"])',
  )).sort((left, right) => left.compareDocumentPosition(right) & Node.DOCUMENT_POSITION_FOLLOWING ? -1 : 1).filter(control => {
    if (control.closest('[role="toolbar"]') !== toolbar || control.closest(`${POPUP}, [hidden], [inert]`)
      || control.matches(':disabled, input[type="hidden"]') || control.getAttribute("aria-disabled") === "true") return false;
    for (let node: HTMLElement | null = control; node && node !== toolbar; node = node.parentElement) {
      const style = getComputedStyle(node);
      if (style.display === "none" || style.visibility === "hidden" || style.visibility === "collapse") return false;
    }
    return true;
  });
  const current = controls.indexOf(document.activeElement as HTMLElement);
  if (current < 0 || controls.length === 0) return;
  const next = event.key === "Home" ? 0 : event.key === "End" ? controls.length - 1
    : (current + (event.key === "ArrowRight" ? 1 : -1) + controls.length) % controls.length;
  event.preventDefault(); controls[next]?.focus();
}
