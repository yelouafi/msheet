import {useId, useRef, type KeyboardEvent, type ReactNode} from "react";
import {cx} from "./class-names";

export type ListBoxOption<Value extends string> = {value: Value; label: ReactNode; disabled?: boolean};

/**
 * A single-select list with listbox semantics. One tab stop (the selected option, else the first enabled one); arrow
 * keys, Home and End move the selection over enabled options; clicking an option selects it. `className` is for
 * layout only.
 */
export function ListBox<const Value extends string>({label, options, value, onChange, className}: {
  label: string; options: readonly ListBoxOption<Value>[]; value: Value | undefined; onChange(value: Value): void; className?: string;
}) {
  const id = useId(), list = useRef<HTMLDivElement>(null);
  const enabled = options.filter(option => !option.disabled);
  const focusable = enabled.some(option => option.value === value) ? value : enabled[0]?.value;
  const select = (next: Value) => {
    onChange(next);
    [...list.current?.querySelectorAll<HTMLElement>('[role="option"]') ?? []].find(option => option.dataset.value === next)?.focus();
  };
  const onKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    if (!enabled.length) return;
    const index = enabled.findIndex(option => option.value === value);
    const target = event.key === "ArrowDown" ? enabled[Math.min(enabled.length - 1, index + 1)]
      : event.key === "ArrowUp" ? enabled[Math.max(0, index < 0 ? 0 : index - 1)]
      : event.key === "Home" ? enabled[0] : event.key === "End" ? enabled[enabled.length - 1] : undefined;
    if (!target) return;
    event.preventDefault(); event.stopPropagation();
    select(target.value);
  };
  return <div ref={list} role="listbox" aria-label={label} onKeyDown={onKeyDown}
    className={cx("flex min-w-0 flex-col overflow-y-auto rounded-control border border-border-strong bg-surface py-1", className)}>
    {options.map((option, index) => <div key={option.value} id={`${id}-${index}`} role="option" data-value={option.value}
      aria-selected={option.value === value} aria-disabled={option.disabled || undefined}
      tabIndex={option.value === focusable ? 0 : -1}
      className={cx("px-2 py-1 text-control outline-none focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-focus/30",
        option.disabled ? "cursor-not-allowed text-fg-muted" : "cursor-pointer text-fg hover:bg-surface-hover",
        option.value === value && "bg-accent-subtle text-accent")}
      onClick={() => {if (!option.disabled) select(option.value);}}>{option.label}</div>)}
  </div>;
}
