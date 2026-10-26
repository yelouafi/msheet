import {useLayoutEffect, useRef, type RefObject} from "react";
import {focusMenuElement} from "../menu-keyboard";
import {cx} from "./class-names";
import {Menu, type MenuProps} from "./Menu";
import {Popover} from "./Popover";
import type {PlacementAlign, PlacementSide} from "./placement";
import {getMenuItems} from "./use-menu";

export type PopoverMenuProps = Omit<MenuProps, "surface" | "onItemActivated" | "ref"> & {
  open: boolean;
  anchorRef: RefObject<HTMLElement | null>;
  /** Escape, an outside press or an activated item: the host closes the menu. */
  onClose(): void;
  side?: PlacementSide;
  align?: PlacementAlign;
  matchAnchorWidth?: boolean;
  /** Caps the menu height in px; the popover surface is its only scroll container. */
  maxHeight?: number;
  /**
   * The item focused as the menu opens: the checked item or else the first (default), or the first or last enabled
   * item (a trigger opened with ArrowDown or ArrowUp).
   */
  initialFocus?: "checked" | "first" | "last";
  /** Layout only (width) of the popover surface; `className` lays out the menu inside it. */
  popoverClassName?: string;
  /**
   * Where focus goes after an item is activated, in place of the anchor (called on the next frame). For an item whose
   * action can remove or move the anchor, the caller waits for the action to settle and focuses what replaced it.
   */
  returnFocus?(): void;
};

/**
 * A dropdown menu anchored to a button (a picker such as number format, wrap or icon style): a Popover holding a Menu.
 * Opening focuses the item `initialFocus` names (once one is enabled, if none is yet). Activating an item closes the menu and returns focus to the
 * anchor on the next frame, as Escape does; an item whose click is prevented closes the menu itself (e.g. to open a
 * dialog instead).
 */
export function PopoverMenu({open, anchorRef, onClose, side, align, matchAnchorWidth, maxHeight, initialFocus = "checked", popoverClassName, returnFocus, className, children, ...menu}: PopoverMenuProps) {
  const surface = useRef<HTMLDivElement>(null), focused = useRef(false);
  // On every render while open until an item took focus: items may become enabled after opening (availability that
  // resolves later), and the first one then gets focus. Afterwards the user's focus is left alone.
  useLayoutEffect(() => {
    if (!open) {focused.current = false; return;}
    if (focused.current || !surface.current || surface.current.contains(document.activeElement)) return;
    const items = getMenuItems(surface.current);
    const target = initialFocus === "last" ? items[items.length - 1]
      : initialFocus === "checked" ? items.find(item => item.getAttribute("aria-checked") === "true") ?? items[0] : items[0];
    focused.current = focusMenuElement(target);
  });
  return <Popover open={open} anchorRef={anchorRef} onClose={onClose} side={side} align={align} matchAnchorWidth={matchAnchorWidth} maxHeight={maxHeight} className={popoverClassName}>
    <Menu ref={surface} {...menu} surface={false} className={cx("p-1", className)}
      onItemActivated={() => {onClose(); requestAnimationFrame(() => {if (returnFocus) returnFocus(); else anchorRef.current?.focus();});}}>{children}</Menu>
  </Popover>;
}
