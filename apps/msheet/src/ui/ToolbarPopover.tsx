import {useCallback, useEffect, useRef, useState, type ReactNode} from "react";
import {Popover} from "./kit/Popover";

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
    <Popover open={open} keepMounted dialog label={dialogLabel} anchorRef={trigger} onClose={close} onReturnFocus={onReturnFocus}
      testId={`${testId}-panel`} className={className}>
      <div className="p-3">{typeof children === "function" ? children(close) : children}</div>
    </Popover>
  </div>;
}
