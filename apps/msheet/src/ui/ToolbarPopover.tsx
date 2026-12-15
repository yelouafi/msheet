import {CloseIcon} from "./icons";
import {useCallback, useEffect, useRef, useState, type ReactNode, type RefObject} from "react";
import {Popover} from "./kit/Popover";
import {useUiStrings} from "./kit/ui-language";

/**
 * A toolbar text button that opens a kit Popover dialog with a small form (border style, view options, table options).
 * The content stays mounted while closed, so its state survives reopening. The wrapper carries `testId`; the trigger is
 * `${testId}-trigger` and the surface `${testId}-panel`. Escape returns focus to the trigger, or to `onReturnFocus`.
 */
export function ToolbarPopover({label, dialogLabel, testId, disabled = false, onReturnFocus, className = "w-64 max-w-[85vw]", children}: {
  label: ReactNode; dialogLabel: string; testId: string; disabled?: boolean; onReturnFocus?(): void;
  /** Layout only (width) of the surface. */
  className?: string;
  /** The content, or a function of `close` for content that closes the popover itself. */
  children: ReactNode | ((close: () => void) => ReactNode);
}) {
  const trigger = useRef<HTMLButtonElement>(null), [open, setOpen] = useState(false);
  const close = useCallback(() => setOpen(false), []);
  useEffect(() => {if (disabled) setOpen(false);}, [disabled]);
  return <div data-testid={testId} className="relative">
    <button ref={trigger} type="button" data-testid={`${testId}-trigger`} aria-haspopup="dialog" aria-expanded={open} disabled={disabled}
      className="whitespace-nowrap rounded-control px-2 py-1 text-body text-fg-secondary enabled:hover:bg-surface-active disabled:cursor-not-allowed disabled:opacity-40"
      onClick={() => setOpen(value => !value)}>{label}</button>
    <DialogPopover open={open} dialogLabel={dialogLabel} anchorRef={trigger} onClose={close} onReturnFocus={onReturnFocus}
      testId={`${testId}-panel`} className={className}>{children}</DialogPopover>
  </div>;
}

/**
 * A kit Popover dialog holding a small form, opened by its host (a toolbar trigger, or a menu command anchored to the
 * workspace's command-popover anchor). The content stays mounted while closed, so its state survives reopening.
 */
export function DialogPopover({open, anchorRef, onClose, onReturnFocus, dialogLabel, testId, className = "w-64 max-w-[85vw]", header = false, children}: {
  open: boolean; anchorRef: RefObject<HTMLElement | null>; onClose(): void; onReturnFocus?(): void; dialogLabel: string; testId: string;
  /** A title row naming the panel, with a Close button (for panels opened from a menu, away from any trigger). */
  header?: boolean;
  /** Layout only (width) of the surface. */
  className?: string;
  /** The content, or a function of `close` for content that closes the popover itself. */
  children: ReactNode | ((close: () => void) => ReactNode);
}) {
  const {t} = useUiStrings();
  return <Popover open={open} keepMounted dialog label={dialogLabel} anchorRef={anchorRef} onClose={onClose} onReturnFocus={onReturnFocus}
    testId={testId} className={className}>
    {header ? <div className="flex items-center justify-between gap-2 border-b border-border px-3 py-2">
      <h2 className="text-control font-semibold">{dialogLabel}</h2>
      <button type="button" aria-label={t("popover.close")} title={t("popover.close")} className="rounded-control px-2 py-0.5 text-fg-muted hover:bg-surface-active"
        onClick={() => {onClose(); onReturnFocus?.();}}><CloseIcon /></button>
    </div> : null}
    <div className="p-3">{typeof children === "function" ? children(onClose) : children}</div>
  </Popover>;
}
