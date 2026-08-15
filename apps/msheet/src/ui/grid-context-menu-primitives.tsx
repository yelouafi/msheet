import type { ReactNode } from "react";
import {
  getMenuItemClass,
  MenuSeparator,
} from "./menu-primitives";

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
  commandId,
  testId,
  disabled = false,
  onClick,
}: {
  children: ReactNode;
  icon: ReactNode;
  commandId?: string;
  testId: string;
  disabled?: boolean;
  onClick: () => void;
}) {
  return (
    <button
      type="button"
      data-command-id={commandId}
      data-testid={testId}
      role="menuitem"
      disabled={disabled}
      className={`${getMenuItemClass({ disabled })} whitespace-nowrap text-[13px]`}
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
  return <MenuSeparator />;
}
