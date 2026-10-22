import {
  type AriaAttributes,
  type KeyboardEventHandler,
  type ReactNode,
  type RefObject,
} from "react";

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
  hidden,
  shortcut,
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
  hidden?: boolean;
  /** A shortcut label shown in the tooltip only; the accessible name stays the bare title. */
  shortcut?: string;
}) {
  return (
    <button
      type="button"
      hidden={hidden}
      ref={buttonRef}
      data-command-id={commandId}
      data-testid={testId}
      className={`flex h-[26px] min-w-[28px] items-center justify-center rounded px-2 py-1 text-[13px] ${
        disabled
          ? "text-gray-400 cursor-not-allowed"
          : active
            ? "bg-blue-100 text-blue-900 ring-1 ring-inset ring-blue-200 hover:bg-blue-200"
            : "hover:bg-gray-200 active:bg-gray-300"
      } ${className ?? ""}`}
      onClick={onClick}
      title={shortcut ? `${title} (${shortcut})` : title}
      aria-label={title}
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
      className={`flex h-[28px] min-w-[30px] items-center justify-center rounded-md px-2 text-[18px] text-gray-700 transition-colors ${
        disabled
          ? "cursor-not-allowed text-gray-300"
          : active
            ? "bg-blue-100 text-blue-900 ring-1 ring-inset ring-blue-200 hover:bg-blue-200"
            : "hover:bg-gray-200 active:bg-gray-300"
      }`}
    >
      {children}
    </button>
  );
}

export function Separator() {
  return <div className="w-px h-[20px] bg-gray-300 mx-1" />;
}
