import {createContext, forwardRef, useContext, useEffect, useId, useLayoutEffect, useRef, useState, type ComponentProps, type ReactNode} from "react";
import {ChevronRightIcon} from "../icons";
import {cx} from "./class-names";
import {placeSubmenu} from "./placement";
import {PopoverOwner} from "./Popover";
import {focusMenuItem, useMenu} from "./use-menu";

export type MenuSize = "control" | "body";

interface MenuLevel {
  ownerId?: string;
  size: MenuSize;
  /** Called after any enabled item's click, so a popover host can close (a submenu's items inherit it). */
  onItemActivated?(): void;
  /** The open submenu of this menu level: at most one; hovering or focusing another item closes it. */
  submenu: string | null;
  setSubmenu(id: string | null): void;
}
const MenuContext = createContext<MenuLevel>({size: "control", submenu: null, setSubmenu: () => {}});

const surfaceClass = "rounded-popover border border-border bg-surface p-1 text-fg shadow-popover";
const textSizes: Record<MenuSize, string> = {control: "text-control", body: "text-body"};

export type MenuProps = Omit<ComponentProps<"div">, "role" | "aria-label"> & {
  /** Accessible name. */
  label: string;
  /** Draw the menu surface (border, background, shadow). False inside a Popover, which draws its own. Default true. */
  surface?: boolean;
  size?: MenuSize;
  /** Marks the menu (and its submenus) as owned by a popover or overlay, for its Tab and outside-press checks. */
  ownerId?: string;
  onItemActivated?(): void;
  testId?: string;
};

/**
 * A `role="menu"` surface with the kit menu keyboard model (`useMenu`: arrows, Home/End, typeahead, Enter/Space,
 * disabled items skipped). `onKeyDown` runs first; keys the model handles do not propagate (to the grid, the toolbar or
 * an enclosing menu). `className` is for layout only (position, width, overflow).
 */
export const Menu = forwardRef<HTMLDivElement, MenuProps>(function Menu({label, surface = true, size, ownerId, onItemActivated, testId, onKeyDown, className, children, ...props}, ref) {
  const parent = useContext(MenuContext), popoverOwner = useContext(PopoverOwner);
  const [submenu, setSubmenu] = useState<string | null>(null);
  const keys = useMenu({onKeyDown});
  const level: MenuLevel = {ownerId: ownerId ?? parent.ownerId ?? popoverOwner, size: size ?? parent.size,
    onItemActivated: onItemActivated ?? parent.onItemActivated, submenu, setSubmenu};
  return <MenuContext.Provider value={level}>
    <div ref={ref} {...props} {...keys} aria-label={label} data-testid={testId} data-menu-owned-by={level.ownerId}
      className={cx(surface && surfaceClass, textSizes[level.size], "outline-none", className)}>{children}</div>
  </MenuContext.Provider>;
});

const itemClass = (destructive: boolean) => cx("flex min-h-8 w-full items-center gap-2 whitespace-nowrap rounded-control px-2.5 py-1.5 text-left outline-none disabled:cursor-not-allowed disabled:opacity-40",
  destructive ? "text-danger enabled:hover:bg-danger-subtle enabled:focus:bg-danger-subtle" : "text-fg-secondary enabled:hover:bg-surface-hover enabled:focus:bg-surface-hover");
const iconSlot = (icon: ReactNode) => <span aria-hidden="true" className="flex h-5 w-5 shrink-0 items-center justify-center text-fg-muted">{icon}</span>;

export type MenuItemProps = Omit<ComponentProps<"button">, "role" | "type" | "onMouseEnter" | "onFocus"> & {
  /** Leading icon; pass `null` to keep an empty slot so labels line up. */
  icon?: ReactNode;
  /** A key chord shown at the end (hidden from the accessible name). */
  shortcut?: ReactNode;
  destructive?: boolean;
  role?: "menuitem" | "menuitemcheckbox" | "menuitemradio";
  /** For `menuitemcheckbox` and `menuitemradio`. */
  checked?: boolean;
  /** The text typeahead matches, when it differs from the accessible name (e.g. without a leading count). */
  typeaheadLabel?: string;
  testId?: string;
};

/** A menu item button. Its click runs `onClick`, then the menu's `onItemActivated` unless the click was prevented. */
export function MenuItem({icon, shortcut, destructive = false, role = "menuitem", checked, typeaheadLabel, testId, className, onClick, children, ...props}: MenuItemProps) {
  const level = useContext(MenuContext);
  return <button type="button" {...props} role={role} aria-checked={role === "menuitem" ? undefined : Boolean(checked)} data-testid={testId}
    data-typeahead-label={typeaheadLabel} className={cx(itemClass(destructive), className)}
    onMouseEnter={() => level.setSubmenu(null)} onFocus={() => level.setSubmenu(null)}
    onClick={event => {onClick?.(event); if (!event.defaultPrevented) level.onItemActivated?.();}}>
    {icon !== undefined ? iconSlot(icon) : null}
    {children}
    {shortcut ? <kbd aria-hidden="true" className="ml-auto shrink-0 text-caption text-fg-muted">{shortcut}</kbd> : null}
  </button>;
}

export function MenuSeparator() {
  return <div role="separator" className="my-1 h-px bg-border" />;
}

/** A labelled group of items; `separated` draws a rule above it. */
export function MenuGroup({label, separated = false, children}: {label?: string; separated?: boolean; children: ReactNode}) {
  return <div role="group" aria-label={label} className={separated ? "mt-1 border-t border-border pt-1" : undefined}>{children}</div>;
}

export interface MenuSubmenuProps {
  label: string;
  icon?: ReactNode;
  disabled?: boolean;
  /** Tooltip on the trigger, such as why the submenu is unavailable. */
  title?: string;
  /** Width of the submenu in px. Default 176. */
  width?: number;
  /** Open on hover as well as on click (desktop menus). */
  openOnHover?: boolean;
  triggerTestId?: string;
  menuTestId?: string;
  /** `data-menu-category` on the submenu surface (menu bar categories). */
  menuCategory?: string;
  children: ReactNode;
}

/**
 * A menu item that opens a nested Menu, rendered inside the parent menu (so it shares its layer, focus scope and
 * outside-press checks) with fixed positioning from `placeSubmenu` (right, or left at the viewport edge). ArrowRight, Enter and Space open it and focus its first item; ArrowLeft and Escape close it and
 * refocus the trigger; ArrowDown/ArrowUp on the trigger keep moving in the parent menu. Clicks without a pointer
 * (`detail` 0, as the browser synthesizes for Enter) are ignored: the keydown already opened it.
 */
export function MenuSubmenu({label, icon, disabled = false, title, width = 176, openOnHover = false, triggerTestId, menuTestId, menuCategory, children}: MenuSubmenuProps) {
  const level = useContext(MenuContext), id = useId(), trigger = useRef<HTMLButtonElement>(null), menu = useRef<HTMLDivElement>(null);
  // The enclosing Menu keeps at most one submenu open.
  const open = level.submenu === id, setOpen = (next: boolean) => level.setSubmenu(next ? id : null);
  const focusFirst = useRef(false), [position, setPosition] = useState({left: 0, top: 0});
  useEffect(() => {if (disabled && open) setOpen(false);}, [disabled, open]);
  useLayoutEffect(() => {
    if (!open || !trigger.current) return;
    const surface = menu.current;
    setPosition(placeSubmenu({trigger: trigger.current.getBoundingClientRect(), size: {width: surface?.offsetWidth || width, height: surface?.offsetHeight || 160},
      viewport: {width: window.innerWidth, height: window.innerHeight}}));
    if (focusFirst.current) {focusFirst.current = false; focusMenuItem(surface, "first");}
  }, [open, width]);
  const openAndFocus = () => {if (open) focusMenuItem(menu.current, "first"); else {focusFirst.current = true; setOpen(true);}};
  const close = () => {setOpen(false); trigger.current?.focus();};
  return <>
    <button ref={trigger} type="button" role="menuitem" aria-haspopup="menu" aria-expanded={open} aria-controls={open ? id : undefined}
      disabled={disabled} title={title} data-testid={triggerTestId} className={itemClass(false)}
      onClick={event => {if (event.detail === 0 || disabled) return; setOpen(openOnHover ? true : !open);}}
      onMouseEnter={() => {if (openOnHover && !disabled) setOpen(true);}}
      // Focus reaching another trigger closes the open sibling submenu, as focusing an item does.
      onFocus={() => {if (!open) level.setSubmenu(null);}}
      onKeyDown={event => {
        if (disabled) return;
        if (event.key === "ArrowRight" || event.key === "Enter" || event.key === " ") {event.preventDefault(); event.stopPropagation(); openAndFocus();}
        else if (event.key === "ArrowLeft" && open) {event.preventDefault(); event.stopPropagation(); setOpen(false);}
      }}>
      {icon !== undefined ? iconSlot(icon) : null}
      <span className="min-w-0 flex-1 text-left">{label}</span>
      <ChevronRightIcon />
    </button>
    {open ? <Menu ref={menu} id={id} label={label} testId={menuTestId} data-menu-category={menuCategory} data-own-escape=""
      className="fixed z-(--layer-popover) max-h-[calc(100vh-16px)] overflow-auto" style={{left: position.left, top: position.top, width}}
      onKeyDown={event => {
        if (event.key === "ArrowLeft" || event.key === "Escape") {event.preventDefault(); event.stopPropagation(); close();}
      }}>{children}</Menu> : null}
  </>;
}
