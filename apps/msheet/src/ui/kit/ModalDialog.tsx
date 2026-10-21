import {forwardRef, useEffect, useId, useImperativeHandle, useRef, type FormEvent, type ReactNode, type RefObject} from "react";
import {cx} from "./class-names";
import {FocusScopeDepth, useFocusScope} from "./use-focus-scope";

export type ModalDialogSize = "sm" | "md" | "lg";

export interface ModalDialogHandle {
  /** Asks the dialog to close, as Cancel or Escape do, returning focus afterwards. */
  close(): void;
}

export interface ModalDialogProps {
  /** Visible title; it also names the dialog (`aria-labelledby`). */
  title: ReactNode;
  /** Optional line under the title; it also describes the dialog (`aria-describedby`). */
  description?: ReactNode;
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
   * While a range field picks from the grid: no backdrop, the grid stays usable, and Escape and Tab are left to the
   * picker. Toggling it never remounts the dialog's subtree, so its draft and focus-return target survive.
   */
  picking?: boolean;
  size?: ModalDialogSize;
  /** With `onSubmit` the dialog is a form: Enter in a field submits, and the browser submission is prevented. */
  onSubmit?(event: FormEvent<HTMLFormElement>): void;
  /** Action buttons, right-aligned (kit Buttons, primary action last). */
  footer?: ReactNode;
  testId?: string;
  /** While a commit runs: `aria-busy`, and focus is held on the dialog itself (its controls are usually disabled). */
  busy?: boolean;
  children?: ReactNode;
}

const sizes: Record<ModalDialogSize, string> = {sm: "max-w-xs", md: "max-w-sm", lg: "max-w-md"};

/** The one modal dialog shell: backdrop, focus scope, Escape, title wiring and footer (docs/ui-shell.md, "Kit"). */
export const ModalDialog = forwardRef<ModalDialogHandle, ModalDialogProps>(function ModalDialog({
  title, description, onClose, canClose, onReturnFocus, initialFocusRef, onInitialFocus, dismissOnBackdrop = false, picking = false,
  size = "md", onSubmit, footer, testId, busy, children,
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
  useImperativeHandle(ref, () => ({close: scope.close}), [scope.close]);
  useEffect(() => {if (busy) container.current?.focus();}, [busy]);

  const setContainer = (node: HTMLElement | null) => {container.current = node;};
  const content = <>
    <h2 id={titleId} className="text-title font-semibold text-fg">{title}</h2>
    {description ? <p id={descriptionId} className="mt-1 text-control text-fg-muted">{description}</p> : null}
    <FocusScopeDepth.Provider value={scope.depth}>{children}</FocusScopeDepth.Provider>
    {footer ? <div className="mt-4 flex flex-wrap justify-end gap-2">{footer}</div> : null}
  </>;
  const dialog = {
    role: "dialog", tabIndex: -1, "aria-modal": picking ? undefined : true, "aria-labelledby": titleId,
    "aria-describedby": description ? descriptionId : undefined, "aria-busy": busy || undefined, "data-testid": testId,
    "data-picking": picking || undefined,
    className: cx("pointer-events-auto max-h-full w-full overflow-y-auto rounded-dialog outline-none border border-border bg-surface p-5 text-body text-fg shadow-dialog", sizes[size]),
  } as const;
  return <div data-modal-backdrop="" className={cx("fixed inset-0 z-(--layer-modal) flex items-center justify-center p-4", picking ? "pointer-events-none" : "bg-backdrop")}
    onMouseDown={event => {if (dismissOnBackdrop && !picking && event.target === event.currentTarget) scope.close();}}>
    {onSubmit
      ? <form ref={setContainer} {...dialog} onSubmit={event => {event.preventDefault(); onSubmit(event);}}>{content}</form>
      : <div ref={setContainer} {...dialog}>{content}</div>}
  </div>;
});
