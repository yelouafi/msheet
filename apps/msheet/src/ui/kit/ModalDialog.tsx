import {forwardRef, useEffect, useId, useImperativeHandle, useRef, type FormEvent, type ReactNode, type RefObject} from "react";
import {cx} from "./class-names";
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
   * While a range field picks from the grid: no backdrop, the grid stays usable, Escape and Tab are left to the
   * picker, and the dialog collapses to a narrow strip at the top-left corner (the caller renders only the picked
   * field). Toggling it never remounts the dialog's subtree, so its draft and focus-return target survive.
   */
  picking?: boolean;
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

/** The one modal dialog shell: backdrop, focus scope, Escape, title wiring and footer (docs/ui-shell.md, "Kit"). */
export const ModalDialog = forwardRef<ModalDialogHandle, ModalDialogProps>(function ModalDialog({
  title, description, label, headerAction, onClose, canClose, onReturnFocus, initialFocusRef, onInitialFocus, dismissOnBackdrop = false, picking = false,
  size = "md", fillHeight = false, onSubmit, footer, testId, busy, children,
}, ref) {
  const id = useId(), titleId = `${id}-title`, descriptionId = `${id}-description`;
  const container = useRef<HTMLElement | null>(null), closed = useRef(false);
  const latest = useRef({onClose, canClose});
  latest.current = {onClose, canClose};
  const scope = useFocusScope({
    mode: "modal", containerRef: container, initialFocusRef, onInitialFocus, onReturnFocus, active: !picking, holdFocus: busy,
    onClose: () => {
      if (closed.current || latest.current.canClose?.() === false) return false;
      closed.current = true;
      latest.current.onClose();
    },
  });
  useImperativeHandle(ref, () => ({close: scope.close, isTopmost: scope.isTopmost}), [scope.close, scope.isTopmost]);
  useEffect(() => {if (busy) container.current?.focus();}, [busy]);

  const setContainer = (node: HTMLElement | null) => {container.current = node;};
  const heading = <>
    <h2 id={titleId} className="text-title font-semibold text-fg">{title}</h2>
    {description ? <p id={descriptionId} className="mt-1 text-control text-fg-muted">{description}</p> : null}
  </>;
  const body = <FocusScopeDepth.Provider value={scope.depth}><InsideModal.Provider value>{children}</InsideModal.Provider></FocusScopeDepth.Provider>;
  const content = <>
    {headerAction ? <div className="flex shrink-0 items-start justify-between gap-4"><div className="min-w-0">{heading}</div>{headerAction}</div>
      : fillHeight ? <div className="shrink-0">{heading}</div> : heading}
    {fillHeight ? <div data-modal-body="" className="flex min-h-0 min-w-0 flex-1 flex-col">{body}</div> : body}
    {footer ? <div className="mt-4 flex shrink-0 flex-wrap justify-end gap-2">{footer}</div> : null}
  </>;
  const dialog = {
    role: "dialog", tabIndex: -1, "aria-modal": picking ? undefined : true, "aria-labelledby": label ? undefined : titleId, "aria-label": label,
    "aria-describedby": description ? descriptionId : undefined, "aria-busy": busy || undefined, "data-testid": testId,
    "data-picking": picking || undefined,
    className: cx("pointer-events-auto w-full rounded-dialog outline-none border border-border bg-surface text-body text-fg shadow-dialog",
      picking ? "max-h-full max-w-md overflow-y-auto p-3"
        : cx("p-5", fillHeight ? "flex max-h-[90vh] min-w-0 flex-col overflow-hidden" : "max-h-full overflow-y-auto", sizes[size])),
  } as const;
  return <div data-modal-backdrop="" className={cx("fixed inset-0 z-(--layer-modal) flex p-4", picking ? "pointer-events-none items-start justify-start" : "items-center justify-center bg-backdrop")}
    onMouseDown={event => {if (dismissOnBackdrop && !picking && event.target === event.currentTarget) scope.close();}}>
    {onSubmit
      ? <form ref={setContainer} {...dialog} onSubmit={event => {event.preventDefault(); onSubmit(event);}}>{content}</form>
      : <div ref={setContainer} {...dialog}>{content}</div>}
  </div>;
});
