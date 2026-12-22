import {
  createContext,
  useContext,
  type AriaAttributes,
  type KeyboardEventHandler,
  type ReactNode,
  type RefObject,
} from "react";

/**
 * True inside a toolbar group shown in the overflow ("More tools"): there each group draws its own divider, so the
 * separators placed between controls in the toolbar row are left out.
 */
export const ToolbarOverflowGroup = createContext(false);

export function ToolButton({
  children,
  onClick,
  title,
  active,
  disabled,
  className,
  commandId,
  testId,
  pressed,
  buttonRef,
  ariaControls,
  ariaExpanded,
  ariaHasPopup,
  onKeyDown,
  role,
  hidden,
  shortcut,
  description,
}: {
  children: ReactNode;
  onClick: () => void;
  title: string;
  active?: boolean;
  disabled?: boolean;
  className?: string;
  commandId?: string;
  testId?: string;
  pressed?: boolean;
  buttonRef?: RefObject<HTMLButtonElement | null>;
  ariaControls?: string;
  ariaExpanded?: boolean;
  ariaHasPopup?: AriaAttributes["aria-haspopup"];
  onKeyDown?: KeyboardEventHandler<HTMLButtonElement>;
  role?: "menuitem";
  hidden?: boolean;
  /** A shortcut label shown in the tooltip only; the accessible name stays the bare title. */
  shortcut?: string;
  /** A second tooltip line (e.g. why the command is disabled), also exposed as the accessible description. */
  description?: string;
}) {
  return (
    <button
      type="button"
      role={role}
      hidden={hidden}
      ref={buttonRef}
      data-command-id={commandId}
      data-testid={testId}
      className={`flex h-[26px] min-w-[28px] items-center justify-center rounded px-2 py-1 text-body ${
        disabled
          ? "text-fg-muted cursor-not-allowed"
          : active
            ? "bg-accent/15 text-accent-hover ring-1 ring-inset ring-focus/30 hover:bg-accent/25"
            : "hover:bg-surface-active active:bg-border-strong"
      } ${className ?? ""}`}
      onClick={onClick}
      title={(shortcut ? `${title} (${shortcut})` : title) + (description ? `\n${description}` : "")}
      aria-label={title}
      aria-description={description}
      aria-pressed={pressed ?? (active === undefined ? undefined : active)}
      aria-controls={ariaControls}
      aria-expanded={ariaExpanded}
      aria-haspopup={ariaHasPopup}
      disabled={disabled}
      onKeyDown={onKeyDown}
    >
      {children}
    </button>
  );
}

export function FormatShortcutButton({
  children,
  title,
  active,
  onClick,
  disabled,
}: {
  children: ReactNode;
  title: string;
  active?: boolean;
  onClick: () => void;
  disabled?: boolean;
}) {
  return (
    <button
      type="button"
      title={title}
      aria-label={title}
      onClick={onClick}
      disabled={disabled}
      className={`flex h-[28px] min-w-[30px] items-center justify-center rounded-md px-2 text-title text-fg-secondary transition-colors ${
        disabled
          ? "cursor-not-allowed text-fg-disabled"
          : active
            ? "bg-accent/15 text-accent-hover ring-1 ring-inset ring-focus/30 hover:bg-accent/25"
            : "hover:bg-surface-active active:bg-border-strong"
      }`}
    >
      {children}
    </button>
  );
}

export function Separator() {
  if (useContext(ToolbarOverflowGroup)) return null;
  return <div className="w-px h-[20px] bg-border-strong mx-1" />;
}
