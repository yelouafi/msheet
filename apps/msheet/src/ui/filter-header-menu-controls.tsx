import type {
  InputHTMLAttributes,
  ReactNode,
  SelectHTMLAttributes,
} from "react";
import type { WorksheetColorTarget } from "./spreadsheet-ui-session";
import {
  CheckIcon,
  ChevronDownIcon,
  ChevronRightIcon,
} from "./icons";

export function fieldBaseClasses(disabled?: boolean): string {
  return `h-[30px] w-full rounded-md border px-2 text-[12px] outline-none transition ${
    disabled
      ? "border-gray-200 bg-gray-100 text-gray-400"
      : "border-gray-300 bg-white text-gray-800 focus:border-blue-500 focus:ring-2 focus:ring-blue-100"
  }`;
}

export function MenuSelect({
  children,
  className = "",
  ...props
}: SelectHTMLAttributes<HTMLSelectElement>) {
  return (
    <div className="relative">
      <select
        {...props}
        className={`${fieldBaseClasses(props.disabled)} appearance-none pr-7 ${className}`.trim()}
      >
        {children}
      </select>
      <span className="pointer-events-none absolute inset-y-0 right-2 flex items-center text-gray-500">
        <ChevronDownIcon />
      </span>
    </div>
  );
}

export function MenuTextInput(props: InputHTMLAttributes<HTMLInputElement>) {
  return (
    <input
      {...props}
      className={`${fieldBaseClasses(props.disabled)} ${props.className ?? ""}`.trim()}
    />
  );
}

export function SectionLabel({ children }: { children: ReactNode }) {
  return <div className="text-[9px] font-semibold uppercase tracking-[0.08em] text-gray-500">{children}</div>;
}

export function ColorChoiceSwatch({
  target,
  color,
}: {
  target: WorksheetColorTarget;
  color: string;
}) {
  if (target === "bgColor") {
    return (
      <span
        aria-hidden="true"
        className="h-4 min-w-[88px] flex-1 rounded-sm border border-gray-300"
        style={{ backgroundColor: color }}
      />
    );
  }

  return (
    <span className="flex min-w-[88px] flex-1 items-center justify-center rounded-sm border border-gray-300 bg-white px-2">
      <span
        aria-hidden="true"
        className="text-[14px] font-semibold leading-none"
        style={{ color }}
      >
        A
      </span>
    </span>
  );
}

export function SortButton({
  active = false,
  testId,
  icon,
  label,
  tone = "blue",
  onClick,
}: {
  active?: boolean;
  testId: string;
  icon: ReactNode;
  label: string;
  tone?: "blue" | "green";
  onClick: () => void;
}) {
  const activeClasses = tone === "green"
    ? "border-green-700 bg-green-50 text-green-800"
    : "border-blue-300 bg-blue-50 text-blue-800";
  return (
    <button
      type="button"
      data-testid={testId}
      aria-pressed={active}
      className={`inline-flex h-8 items-center justify-center gap-1 whitespace-nowrap rounded-md border px-2 text-[12px] font-medium shadow-sm transition ${
        active
          ? activeClasses
          : "border-gray-300 bg-white text-gray-800 hover:bg-gray-50"
      }`}
      onClick={onClick}
    >
      {icon}
      <span>{label}</span>
    </button>
  );
}

export function ColorFieldTrigger({
  valueLabel,
  disabled,
}: {
  valueLabel: string;
  disabled?: boolean;
}) {
  return (
    <span
      className={`${fieldBaseClasses(disabled)} flex items-center justify-between gap-2 px-2 ${
        disabled ? "" : "cursor-pointer"
      }`.trim()}
    >
      <span className="min-w-0 flex-1 truncate whitespace-nowrap">{valueLabel}</span>
      <ChevronDownIcon />
    </span>
  );
}

export function ColorTargetRow({
  label,
  selected = false,
  disabled = false,
}: {
  label: string;
  selected?: boolean;
  disabled?: boolean;
}) {
  return (
    <span className="flex w-full items-center gap-1.5 whitespace-nowrap">
      {selected ? (
        <span className="flex h-4 w-4 items-center justify-center text-blue-600">
          <CheckIcon />
        </span>
      ) : null}
      <span className="min-w-0 flex-1 overflow-hidden text-ellipsis">{label}</span>
      <ChevronRightIcon className={disabled ? "text-gray-300" : "text-gray-400"} />
    </span>
  );
}
