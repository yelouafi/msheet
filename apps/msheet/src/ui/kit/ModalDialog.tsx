import {createContext, forwardRef, useContext, useEffect, useId, useImperativeHandle, useLayoutEffect, useRef, useState, type FocusEvent, type FormEvent, type ReactNode,
  type RefObject} from "react";
import {cx} from "./class-names";
import {OWN_ESCAPE_ATTRIBUTE} from "./Popover";
import {FocusScopeDepth, InsideModal, useFocusScope} from "./use-focus-scope";

/** `xl` and `2xl` are for dialogs built around a list or a data preview (workbook library, CSV import). */
export type ModalDialogSize = "sm" | "md" | "lg" | "xl" | "2xl";

/**
 * Matches every open dialog surface (modal dialogs, the command finder, the Find card, print preview, popover dialogs),
 * for guards that leave keys inside a dialog to it.
 */
export const DIALOG_SURFACE_SELECTOR = '[role="dialog"]';
/** Open dialog surfaces that suspend the workbook's shortcuts while open: all but anchored popovers (`data-popover`). */
export const BLOCKING_DIALOG_SELECTOR = '[role="dialog"]:not([data-popover])';
/** Marks a range field that picks from the grid (ReferenceField's input). */
export const PICK_FIELD_ATTRIBUTE = "data-pick-field";
/**
 * The element range fields pick from (the grid), provided by the workspace. While a range field inside a modal has
 * focus, the backdrop leaves this element's area open to the pointer, so a cell-selection gesture there starts the
 * field's pick (Excel's RefEdit); the rest of the page stays blocked.
 */
export const ModalPickSurface = createContext<RefObject<HTMLElement | null> | null>(null);
/**
 * Marks the elements of the pick surface that take cell and header selection gestures (the grid itself and its
 * canvas). While the opening is shown the surface carries `data-pick-only`: pointer events on anything else in it (filter
 * buttons, overlays, sheet objects) stand down, and the grid itself only starts selection gestures there.
 */
export const PICK_TARGET_ATTRIBUTE = "data-pick-target";
export const PICK_ONLY_ATTRIBUTE = "data-pick-only";
const pickOnlyEvents = ["pointerdown", "mousedown", "pointerup", "mouseup", "click", "dblclick", "auxclick", "contextmenu"] as const;
/** Gestures that never pick, wherever they land (a context menu, a double click that would edit). */
const nonPickEvents: ReadonlySet<string> = new Set(["dblclick", "auxclick", "contextmenu"]);

export interface ModalDialogHandle {
  /** Asks the dialog to close, as Cancel or Escape do, returning focus afterwards. */
  close(): void;
  /** Whether no surface is open above the dialog (a range picker inside it handles Escape only then). */
  isTopmost(): boolean;
}

export interface ModalDialogProps {
  /** Visible title; it also names the dialog (`aria-labelledby`). */
  title: ReactNode;
  /** Optional line under the title; it also describes the dialog (`aria-describedby`). */
  description?: ReactNode;
  /** Accessible name when it must differ from the visible title: `aria-label` replaces `aria-labelledby`. */
  label?: string;
  /** A control at the end of the title row, such as a header Close button. */
  headerAction?: ReactNode;
  /** Called at most once per mount, when Escape, `close()` or (with `dismissOnBackdrop`) a backdrop press closes it. */
  onClose(): void;
  /** Return false to keep the dialog open, for example while its commit is running. */
  canClose?(): boolean;
  /** Replaces returning focus to the opener once the dialog closed. */
  onReturnFocus?(): void;
  initialFocusRef?: RefObject<HTMLElement | null>;
  onInitialFocus?(): void;
  /**
   * Only confirmations and read-only dialogs close on a backdrop press (docs/ui-shell.md, "Apply semantics"); a form
   * dialog keeps its draft.
   */
  dismissOnBackdrop?: boolean;
  /**
   * The picking strip (`useModalPickCollapse`): while a range field picks from the grid there is no backdrop, the grid
   * stays usable, Escape and Tab are left to the picker, the header action and footer are hidden, and the dialog
   * collapses to a narrow strip at the top-right corner of the pick surface, clear of the name box and formula bar (the
   * caller renders only the picked field). Toggling it never
   * remounts the dialog's subtree, so its draft and focus-return target survive.
   */
  collapsed?: boolean;
  size?: ModalDialogSize;
  /**
   * The body fills the height left between the title and the footer (a flex column) and scrolls its own regions, so a
   * data preview scrolls while the footer stays visible; the dialog is at most 90% of the viewport height. Without it
   * the whole dialog scrolls.
   */
  fillHeight?: boolean;
  /** With `onSubmit` the dialog is a form: Enter in a field submits, and the browser submission is prevented. */
  onSubmit?(event: FormEvent<HTMLFormElement>): void;
  /** Action buttons, right-aligned (kit Buttons, primary action last). */
  footer?: ReactNode;
  testId?: string;
  /** While a commit runs: `aria-busy`, and focus is held on the dialog itself (its controls are usually disabled). */
  busy?: boolean;
  children?: ReactNode;
}

const sizes: Record<ModalDialogSize, string> = {sm: "max-w-xs", md: "max-w-sm", lg: "max-w-md", xl: "max-w-2xl", "2xl": "max-w-5xl"};

/**
 * The one modal dialog shell: backdrop, focus scope, Escape, title wiring and footer (docs/ui-shell.md, "Kit"). Escape
 * from inside an element marked `OWN_ESCAPE_ATTRIBUTE` (a search box that clears first) is left to that element.
 */
export const ModalDialog = forwardRef<ModalDialogHandle, ModalDialogProps>(function ModalDialog({
  title, description, label, headerAction, onClose, canClose, onReturnFocus, initialFocusRef, onInitialFocus, dismissOnBackdrop = false, collapsed = false,
  size = "md", fillHeight = false, onSubmit, footer, testId, busy, children,
}, ref) {
  const id = useId(), titleId = `${id}-title`, descriptionId = `${id}-description`;
  const container = useRef<HTMLElement | null>(null), closed = useRef(false);
  const latest = useRef({onClose, canClose});
  latest.current = {onClose, canClose};
  const scope = useFocusScope({
    mode: "modal", containerRef: container, escapeIgnoreSelector: `[${OWN_ESCAPE_ATTRIBUTE}]`, initialFocusRef, onInitialFocus, onReturnFocus, active: !collapsed, holdFocus: busy,
    onClose: () => {
      if (closed.current || latest.current.canClose?.() === false) return false;
      closed.current = true;
      latest.current.onClose();
    },
  });
  useImperativeHandle(ref, () => ({close: scope.close, isTopmost: scope.isTopmost}), [scope.close, scope.isTopmost]);
  useEffect(() => {if (busy) container.current?.focus();}, [busy]);

  // While a range field in the dialog has focus, the pick surface's rectangle is open to the pointer (`ModalPickSurface`).
  const pickSurface = useContext(ModalPickSurface);
  const [opening, setOpening] = useState<{left: number; top: number; right: number; bottom: number} | null>(null);
  const measureOpening = (target: EventTarget | null) => {
    const rect = target instanceof Element && target.hasAttribute(PICK_FIELD_ATTRIBUTE) ? pickSurface?.current?.getBoundingClientRect() : undefined;
    setOpening(rect && rect.width > 0 && rect.height > 0 ? {left: rect.left, top: rect.top, right: rect.right, bottom: rect.bottom} : null);
  };
  const remeasure = useRef(measureOpening);
  remeasure.current = measureOpening;
  const measured = opening !== null;
  useEffect(() => {
    if (!measured) return undefined;
    const handleResize = () => remeasure.current(document.activeElement);
    window.addEventListener("resize", handleResize);
    return () => window.removeEventListener("resize", handleResize);
  }, [measured]);
  const hole = collapsed ? null : opening;
  const open = hole !== null;
  // The collapsed strip sits at the top-right corner of the pick surface, below the name box and formula bar.
  const [strip, setStrip] = useState<{top: number; right: number} | null>(null);
  useLayoutEffect(() => {
    if (!collapsed) {setStrip(null); return undefined;}
    const place = () => {
      const rect = pickSurface?.current?.getBoundingClientRect();
      setStrip(rect && rect.width > 0 ? {top: rect.top + 8, right: window.innerWidth - rect.right + 8} : null);
    };
    place();
    window.addEventListener("resize", place);
    return () => window.removeEventListener("resize", place);
  }, [collapsed, pickSurface]);
  useEffect(() => {
    const surface = open ? pickSurface?.current : null;
    if (!surface) return undefined;
    surface.setAttribute(PICK_ONLY_ATTRIBUTE, "");
    // Captured on the surface before the grid's own handlers: only a gesture on a pick target goes on.
    const standDown = (event: Event) => {
      if (!nonPickEvents.has(event.type) && event.target instanceof Element && event.target.hasAttribute(PICK_TARGET_ATTRIBUTE)) return;
      event.preventDefault();
      event.stopPropagation();
    };
    for (const type of pickOnlyEvents) surface.addEventListener(type, standDown, true);
    return () => {
      surface.removeAttribute(PICK_ONLY_ATTRIBUTE);
      for (const type of pickOnlyEvents) surface.removeEventListener(type, standDown, true);
    };
  }, [open, pickSurface]);

  const setContainer = (node: HTMLElement | null) => {container.current = node;};
  const heading = <>
    <h2 id={titleId} className="text-title font-semibold text-fg">{title}</h2>
    {description ? <p id={descriptionId} className="mt-1 text-control text-fg-muted">{description}</p> : null}
  </>;
  const body = <FocusScopeDepth.Provider value={scope.depth}><InsideModal.Provider value>{children}</InsideModal.Provider></FocusScopeDepth.Provider>;
  const content = <>
    {headerAction && !collapsed ? <div className="flex shrink-0 items-start justify-between gap-4"><div className="min-w-0">{heading}</div>{headerAction}</div>
      : fillHeight ? <div className="shrink-0">{heading}</div> : heading}
    {fillHeight ? <div data-modal-body="" className="flex min-h-0 min-w-0 flex-1 flex-col">{body}</div> : body}
    {footer && !collapsed ? <div className="mt-4 flex shrink-0 flex-wrap justify-end gap-2">{footer}</div> : null}
  </>;
  const dialog = {
    role: "dialog", tabIndex: -1, "aria-modal": collapsed ? undefined : true, "aria-labelledby": label ? undefined : titleId, "aria-label": label,
    "aria-describedby": description ? descriptionId : undefined, "aria-busy": busy || undefined, "data-testid": testId,
    "data-collapsed": collapsed || undefined,
    onFocus: (event: FocusEvent) => measureOpening(event.target), onBlur: () => setOpening(null),
    className: cx("pointer-events-auto w-full rounded-dialog outline-none border border-border bg-surface text-body text-fg shadow-dialog",
      collapsed ? "max-h-full max-w-md overflow-y-auto p-3"
        : cx("p-5", fillHeight ? "flex max-h-[90vh] min-w-0 flex-col overflow-hidden" : "max-h-full overflow-y-auto", sizes[size])),
  } as const;
  const dismiss = () => {if (dismissOnBackdrop && !collapsed) scope.close();};
  // The blocker keeps the backdrop's pointer rule outside the pick surface; its clip path cuts the surface out.
  return <div data-modal-backdrop="" className={cx("fixed inset-0 z-(--layer-modal) flex p-4", collapsed ? "pointer-events-none items-start justify-end"
    : cx("items-center justify-center bg-backdrop", hole && "pointer-events-none"))}
    style={collapsed && strip ? {paddingTop: strip.top, paddingRight: strip.right} : undefined}
    onMouseDown={event => {if (event.target === event.currentTarget) dismiss();}}>
    {hole ? <div data-modal-blocker="" aria-hidden className="pointer-events-auto absolute inset-0" onMouseDown={dismiss}
      style={{clipPath: `polygon(evenodd, 0 0, 100% 0, 100% 100%, 0 100%, 0 0, ${hole.left}px ${hole.top}px, ${hole.right}px ${hole.top}px, ${hole.right}px ${hole.bottom}px, ${hole.left}px ${hole.bottom}px, ${hole.left}px ${hole.top}px)`}} /> : null}
    {onSubmit
      ? <form ref={setContainer} {...dialog} onSubmit={event => {event.preventDefault(); onSubmit(event);}}>{content}</form>
      : <div ref={setContainer} {...dialog}>{content}</div>}
  </div>;
});
