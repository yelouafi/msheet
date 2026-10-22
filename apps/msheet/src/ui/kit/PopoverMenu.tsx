import {useLayoutEffect, useRef, type RefObject} from "react";
import {focusMenuElement} from "../menu-keyboard";
import {cx} from "./class-names";
import {Menu, type MenuProps} from "./Menu";
import {Popover} from "./Popover";
import type {PlacementSide} from "./placement";
import {getMenuItems} from "./use-menu";

export type PopoverMenuProps = Omit<MenuProps, "surface" | "onItemActivated" | "ref"> & {
  open: boolean;
  anchorRef: RefObject<HTMLElement | null>;
  /** Escape, an outside press or an activated item: the host closes the menu. */
  onClose(): void;
  side?: PlacementSide;
  matchAnchorWidth?: boolean;
  /** Caps the menu height in px; the popover surface is its only scroll container. */
  maxHeight?: number;
  /** Layout only (width) of the popover surface; `className` lays out the menu inside it. */
  popoverClassName?: string;
};

/**
 * A dropdown menu anchored to a button (a picker such as number format, wrap or icon style): a Popover holding a Menu.
 * Opening focuses the checked item, or else the first one (once one is enabled, if none is yet). Activating an item closes the menu and returns focus to the
 * anchor on the next frame, as Escape does; an item whose click is prevented closes the menu itself (e.g. to open a
 * dialog instead).
 */
export function PopoverMenu({open, anchorRef, onClose, side, matchAnchorWidth, maxHeight, popoverClassName, className, children, ...menu}: PopoverMenuProps) {
  const surface = useRef<HTMLDivElement>(null), focused = useRef(false);
  // On every render while open until an item took focus: items may become enabled after opening (availability that
  // resolves later), and the first one then gets focus. Afterwards the user's focus is left alone.
  useLayoutEffect(() => {
    if (!open) {focused.current = false; return;}
    if (focused.current || !surface.current || surface.current.contains(document.activeElement)) return;
    const items = getMenuItems(surface.current);
    focused.current = focusMenuElement(items.find(item => item.getAttribute("aria-checked") === "true") ?? items[0]);
  });
  return <Popover open={open} anchorRef={anchorRef} onClose={onClose} side={side} matchAnchorWidth={matchAnchorWidth} maxHeight={maxHeight} className={popoverClassName}>
    <Menu ref={surface} {...menu} surface={false} className={cx("p-1", className)}
      onItemActivated={() => {onClose(); requestAnimationFrame(() => anchorRef.current?.focus());}}>{children}</Menu>
  </Popover>;
}
