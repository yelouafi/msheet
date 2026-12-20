import {createContext, forwardRef, useContext, useEffect, useId, useLayoutEffect, useRef, useState, type ComponentProps, type ReactNode} from "react";
import {ChevronRightIcon} from "../icons";
import {cx} from "./class-names";
import {placeSubmenu} from "./placement";
import {PopoverOwner} from "./Popover";
import {focusMenuItem, useMenu} from "./use-menu";

export type MenuSize = "control" | "body";

/** How long the pointer must rest on another item of a menu level before its open submenu switches or closes. */
export const SUBMENU_HOVER_DELAY_MS = 250;

interface MenuLevel {
  ownerId?: string;
  size: MenuSize;
  /** Called after any enabled item's click, so a popover host can close (a submenu's items inherit it). */
  onItemActivated?(): void;
  /** The open submenu of this menu level: at most one. Focusing another item closes it at once; hovering another item
   * closes or switches it after `SUBMENU_HOVER_DELAY_MS` (`hoverSubmenu`). */
  submenu: string | null;
  /** Opens (an id) or closes (null) a submenu now, cancelling any pending hover change: keyboard, focus and clicks. */
  setSubmenu(id: string | null): void;
  /** A pointer request for `id` (null closes): opens now when no submenu is open (a close then does nothing),
   * otherwise applies after the hover delay unless cancelled first. A later request replaces a pending one;
   * requesting the open submenu cancels it. */
  hoverSubmenu(id: string | null, source: HTMLElement): void;
  /** Cancels a pending hover change (the pointer reached the open submenu, or a key was pressed). */
  cancelHover(): void;
  /** Drops a submenu that can no longer open (disabled or unmounted): cancels a pending change to it; if it is the open
   * one, closes it and cancels any pending change. */
  forget(id: string): void;
}
const MenuContext = createContext<MenuLevel>({size: "control", submenu: null, setSubmenu: () => {}, hoverSubmenu: () => {}, cancelHover: () => {},
  forget: () => {}});

interface PendingHover {timer: ReturnType<typeof setTimeout>; target: string | null; source: HTMLElement}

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
  const [submenu, setOpenSubmenu] = useState<string | null>(null);
  // The open id at event time (state may lag a render behind) and the one pending hover change.
  const current = useRef<string | null>(null), pending = useRef<PendingHover | null>(null);
  const keys = useMenu({onKeyDown});
  const cancelHover = () => {if (pending.current) {clearTimeout(pending.current.timer); pending.current = null;}};
  const apply = (id: string | null) => {current.current = id; setOpenSubmenu(id);};
  const setSubmenu = (id: string | null) => {cancelHover(); apply(id);};
  const hoverSubmenu = (target: string | null, source: HTMLElement) => {
    if (current.current === null) {if (target !== null) setSubmenu(target); return;}
    if (target === current.current) {cancelHover(); return;}
    cancelHover();
    pending.current = {target, source, timer: setTimeout(() => {
      const change = pending.current; pending.current = null;
      if (!change) return;
      // Closing the submenu that holds focus would strand it on a removed element: focus the hovered item instead, or,
      // when that cannot take focus (disabled or removed meanwhile), the closing submenu's trigger, else this menu's first item.
      const closing = current.current === null ? null : document.getElementById(current.current);
      if (closing?.contains(document.activeElement)) {
        if (change.source.isConnected) change.source.focus({preventScroll: true});
        if (closing.contains(document.activeElement)) {
          const trigger = Array.from(document.querySelectorAll<HTMLElement>("[aria-controls]")).find(element => element.getAttribute("aria-controls") === closing.id);
          trigger?.focus({preventScroll: true});
          const surface = closing.parentElement?.closest<HTMLElement>('[role="menu"]');
          if (closing.contains(document.activeElement)) focusMenuItem(surface, "first");
        }
      }
      apply(change.target);
    }, SUBMENU_HOVER_DELAY_MS)};
  };
  const forget = (id: string) => {
    if (pending.current?.target === id) cancelHover();
    // Losing the open submenu resets the level, including a switch queued away from it.
    if (current.current === id) setSubmenu(null);
  };
  useEffect(() => cancelHover, []);
  const level: MenuLevel = {ownerId: ownerId ?? parent.ownerId ?? popoverOwner, size: size ?? parent.size,
    onItemActivated: onItemActivated ?? parent.onItemActivated, submenu, setSubmenu, hoverSubmenu, cancelHover, forget};
  return <MenuContext.Provider value={level}>
    <div ref={ref} {...props} {...keys} aria-label={label} data-testid={testId} data-menu-owned-by={level.ownerId}
      onKeyDownCapture={event => {cancelHover(); props.onKeyDownCapture?.(event);}}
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
  /** A secondary line under the label (part of the accessible name), such as a date telling apart items of the same name. */
  description?: ReactNode;
  testId?: string;
};

/** A menu item button. Its click runs `onClick`, then the menu's `onItemActivated` unless the click was prevented. */
export function MenuItem({icon, shortcut, destructive = false, role = "menuitem", checked, typeaheadLabel, description, testId, className, onClick, children, ...props}: MenuItemProps) {
  const level = useContext(MenuContext);
  return <button type="button" {...props} role={role} aria-checked={role === "menuitem" ? undefined : Boolean(checked)} data-testid={testId}
    data-typeahead-label={typeaheadLabel} className={cx(itemClass(destructive), className)}
    // hoverSubmenu ignores the hover when no submenu is open (by the level's current state, not the last render).
    onMouseEnter={event => level.hoverSubmenu(null, event.currentTarget)} onFocus={() => level.setSubmenu(null)}
    onClick={event => {onClick?.(event); if (!event.defaultPrevented) level.onItemActivated?.();}}>
    {icon !== undefined ? iconSlot(icon) : null}
    {description === undefined ? children : <span className="flex min-w-0 flex-1 flex-col">
      {/* The space keeps the two lines apart in the accessible name; a flex container does not render it. */}
      <span className="truncate">{children}</span>{" "}<span className="truncate text-caption text-fg-muted">{description}</span>
    </span>}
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
  /** Its items are still arriving: a keyboard open focuses the first enabled item once they have (`DynamicMenuSubmenu`). */
  loading?: boolean;
  /** Called before paint whenever the submenu opens or closes. */
  onOpenChange?(open: boolean): void;
  children: ReactNode;
}

/**
 * A menu item that opens a nested Menu, rendered inside the parent menu (so it shares its layer, focus scope and
 * outside-press checks) with fixed positioning from `placeSubmenu` (right, or left at the viewport edge). ArrowRight, Enter and Space open it and focus its first item; ArrowLeft and Escape close it and
 * refocus the trigger; ArrowDown/ArrowUp on the trigger keep moving in the parent menu. Clicks without a pointer
 * (`detail` 0, as the browser synthesizes for Enter) are ignored: the keydown already opened it.
 */
export function MenuSubmenu({label, icon, disabled = false, title, width = 176, openOnHover = false, triggerTestId, menuTestId, menuCategory, loading = false, onOpenChange, children}: MenuSubmenuProps) {
  const level = useContext(MenuContext), id = useId(), trigger = useRef<HTMLButtonElement>(null), menu = useRef<HTMLDivElement>(null);
  // The enclosing Menu keeps at most one submenu open.
  const open = level.submenu === id, setOpen = (next: boolean) => level.setSubmenu(next ? id : null);
  const focusFirst = useRef(false), [position, setPosition] = useState({left: 0, top: 0});
  useEffect(() => {if (disabled && open) setOpen(false); else if (disabled) level.forget(id);}, [disabled, open]);
  // A pending or open id must not outlive its trigger.
  useEffect(() => () => level.forget(id), []);
  const latestOpenChange = useRef(onOpenChange); latestOpenChange.current = onOpenChange;
  useLayoutEffect(() => {latestOpenChange.current?.(open);}, [open]);
  useLayoutEffect(() => {
    if (!open) {focusFirst.current = false; return;}
    if (!trigger.current) return;
    const surface = menu.current;
    // Placed again once loaded items change its size.
    setPosition(placeSubmenu({trigger: trigger.current.getBoundingClientRect(), size: {width: surface?.offsetWidth || width, height: surface?.offsetHeight || 160},
      viewport: {width: window.innerWidth, height: window.innerHeight}}));
    // A keyboard open moves focus into the submenu at once (onto the surface itself while its items load, so Escape
    // closes only the submenu) and to its first enabled item once they have arrived, unless focus left it meanwhile.
    if (!focusFirst.current || !surface) return;
    if (loading) {if (!surface.contains(document.activeElement)) surface.focus({preventScroll: true}); return;}
    focusFirst.current = false;
    if (surface.contains(document.activeElement) || document.activeElement === trigger.current) focusMenuItem(surface, "first");
  }, [open, width, loading]);
  const openAndFocus = () => {
    if (!open) {focusFirst.current = true; setOpen(true);}
    else if (loading) {focusFirst.current = true; menu.current?.focus({preventScroll: true});}
    else focusMenuItem(menu.current, "first");
  };
  const close = () => {setOpen(false); trigger.current?.focus();};
  return <>
    <button ref={trigger} type="button" role="menuitem" aria-haspopup="menu" aria-expanded={open} aria-controls={open ? id : undefined}
      disabled={disabled} title={title} data-testid={triggerTestId} className={itemClass(false)}
      onClick={event => {if (event.detail === 0 || disabled) return; setOpen(openOnHover ? true : !open);}}
      // Returning to the open submenu's trigger cancels a pending change; hovering another trigger opens it (deferred
      // while a sibling submenu is open).
      onMouseEnter={event => {if (open || openOnHover && !disabled) level.hoverSubmenu(id, event.currentTarget);}}
      // Focus reaching another trigger closes the open sibling submenu, as focusing an item does; reaching the open
      // submenu's own trigger keeps it and cancels a pending hover switch.
      onFocus={() => {if (open) level.cancelHover(); else level.setSubmenu(null);}}
      onKeyDown={event => {
        if (disabled) return;
        if (event.key === "ArrowRight" || event.key === "Enter" || event.key === " ") {event.preventDefault(); event.stopPropagation(); openAndFocus();}
        else if (event.key === "ArrowLeft" && open) {event.preventDefault(); event.stopPropagation(); setOpen(false);}
      }}>
      {icon !== undefined ? iconSlot(icon) : null}
      <span className="min-w-0 flex-1 text-left">{label}</span>
      <ChevronRightIcon />
    </button>
    {open ? <Menu ref={menu} id={id} label={label} testId={menuTestId} tabIndex={-1} aria-busy={loading || undefined} data-menu-category={menuCategory} data-own-escape=""
      className="fixed z-(--layer-popover) max-h-[calc(100vh-16px)] overflow-auto" style={{left: position.left, top: position.top, width}}
      // The pointer reached this submenu: keep it open (cancels a switch scheduled by crossing a sibling on the way).
      onMouseEnter={() => level.cancelHover()}
      onKeyDown={event => {
        if (event.key === "ArrowLeft" || event.key === "Escape") {event.preventDefault(); event.stopPropagation(); close();}
      }}>{children}</Menu> : null}
  </>;
}

/** What a `DynamicMenuSubmenu` has for its items: loading, the loaded value, or the load's failure. */
export type MenuItemsState<T> = {status: "loading"} | {status: "ready"; value: T} | {status: "failed"; error: unknown};

export interface DynamicMenuSubmenuProps<T> extends Omit<MenuSubmenuProps, "children" | "loading" | "onOpenChange"> {
  /** Called each time the submenu opens; a result that arrives after it closed (or reopened) is ignored. */
  load(): Promise<T>;
  /** Called when the current load fails (not a superseded one), e.g. to report the error. */
  onFailed?(error: unknown): void;
  /** Renders the submenu's items for the current state (a disabled "Loading…" item, the items, or a failure item). */
  children(state: MenuItemsState<T>): ReactNode;
}

/**
 * A MenuSubmenu whose items are provided when it opens (docs/ui-shell.md, "Reusable building blocks"): every open calls
 * `load` and starts from the loading state, so it never shows an earlier list. Keys, hover intent and typeahead are
 * those of MenuSubmenu; a keyboard open focuses the first enabled item once the items have arrived.
 */
export function DynamicMenuSubmenu<T>({load, onFailed, children, ...props}: DynamicMenuSubmenuProps<T>) {
  const [state, setState] = useState<MenuItemsState<T>>({status: "loading"});
  const request = useRef(0), latestLoad = useRef(load), latestFailed = useRef(onFailed);
  latestLoad.current = load; latestFailed.current = onFailed;
  const fail = (error: unknown) => {setState({status: "failed", error}); latestFailed.current?.(error);};
  useEffect(() => () => {request.current++;}, []);
  const openChanged = (open: boolean) => {
    const id = ++request.current;
    setState({status: "loading"});
    if (!open) return;
    let loading: Promise<T>;
    try {loading = latestLoad.current();} catch (error) {fail(error); return;}
    loading.then(value => {if (request.current === id) setState({status: "ready", value});},
      (error: unknown) => {if (request.current === id) fail(error);});
  };
  return <MenuSubmenu {...props} loading={state.status === "loading"} onOpenChange={openChanged}>{children(state)}</MenuSubmenu>;
}
