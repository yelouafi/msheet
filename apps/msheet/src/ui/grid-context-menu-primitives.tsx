import type { ReactNode } from "react";

function MenuIcon({
  children,
  disabled = false,
}: {
  children: ReactNode;
  disabled?: boolean;
}) {
  return (
    <span
      className={`flex h-5 w-5 shrink-0 items-center justify-center ${
        disabled ? "text-gray-400" : "text-gray-500"
      }`}
    >
      {children}
    </span>
  );
}

export function GridContextMenuButton({
  children,
  icon,
  testId,
  disabled = false,
  onClick,
}: {
  children: ReactNode;
  icon: ReactNode;
  testId: string;
  disabled?: boolean;
  onClick: () => void;
}) {
  return (
    <button
      type="button"
      data-testid={testId}
      role="menuitem"
      disabled={disabled}
      className={`flex w-full items-center gap-2 whitespace-nowrap rounded px-2 py-1.5 text-left text-[13px] ${
        disabled
          ? "cursor-not-allowed text-gray-400"
          : "text-gray-700 hover:bg-gray-100"
      }`}
      onClick={onClick}
    >
      <MenuIcon disabled={disabled}>{icon}</MenuIcon>
      <span className="min-w-0 flex-1">{children}</span>
    </button>
  );
}

export function GridContextMenuIcon({
  children,
  disabled,
}: {
  children: ReactNode;
  disabled?: boolean;
}) {
  return <MenuIcon disabled={disabled}>{children}</MenuIcon>;
}

export function GridContextMenuSeparator() {
  return <div className="my-1 h-px bg-gray-200" />;
}
