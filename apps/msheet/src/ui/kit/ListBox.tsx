import {useId, useRef, type KeyboardEvent, type MouseEvent, type ReactNode} from "react";
import {cx} from "./class-names";

export type ListBoxOption<Value extends string> = {value: Value; label: ReactNode; disabled?: boolean};

type SingleProps<Value extends string> = {multiple?: false; value: Value | undefined; onChange(value: Value): void};
/**
 * Multi-select (WAI-ARIA listbox, selection follows focus): `value` is the selection and `active` the focused option.
 * Click selects one option; Shift+click or Shift+arrows select the range from the anchor (the last option chosen without
 * Shift); Ctrl/Cmd+click or Ctrl/Cmd+Space toggle one option; Ctrl/Cmd+A selects every enabled option.
 */
type MultipleProps<Value extends string> = {multiple: true; value: readonly Value[]; active: Value | undefined;
  onChange(value: readonly Value[], active: Value): void};
export type ListBoxProps<Value extends string> = {label: string; options: readonly ListBoxOption<Value>[]; className?: string}
  & (SingleProps<Value> | MultipleProps<Value>);

/**
 * A list with listbox semantics, single-select unless `multiple`. One tab stop (the active or selected option, else the
 * first enabled one); arrow keys, Home and End move over enabled options; clicking an option selects it. `className`
 * is for layout only.
 */
export function ListBox<const Value extends string>(props: ListBoxProps<Value>) {
  const {label, options, className} = props;
  const id = useId(), list = useRef<HTMLDivElement>(null), anchor = useRef<Value | undefined>(undefined);
  const enabled = options.filter(option => !option.disabled), order = enabled.map(option => option.value);
  const current = props.multiple ? props.active : props.value;
  const isSelected = (value: Value) => props.multiple ? props.value.includes(value) : value === props.value;
  const focusable = current !== undefined && order.includes(current) ? current : order.find(isSelected) ?? order[0];
  const focus = (value: Value) =>
    [...list.current?.querySelectorAll<HTMLElement>('[role="option"]') ?? []].find(option => option.dataset.value === value)?.focus();
  /** Selects `next` alone, the range from the anchor to it (`extend`), or toggles it (`toggle`). */
  const choose = (next: Value, how: "only" | "extend" | "toggle" = "only") => {
    if (!props.multiple) props.onChange(next);
    else if (how === "extend" && anchor.current !== undefined && order.includes(anchor.current)) {
      const [from, to] = [order.indexOf(anchor.current), order.indexOf(next)].sort((a, b) => a - b);
      props.onChange(order.slice(from, to + 1), next);
    } else {
      anchor.current = next;
      props.onChange(how === "toggle" ? props.value.includes(next) ? props.value.filter(value => value !== next) : order.filter(value => value === next || props.value.includes(value))
        : [next], next);
    }
    focus(next);
  };
  const onKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    if (!order.length) return;
    const modifier = event.ctrlKey || event.metaKey;
    if (props.multiple && modifier && (event.key === " " || event.key.toLowerCase() === "a")) {
      event.preventDefault(); event.stopPropagation();
      if (event.key === " ") {if (focusable !== undefined) choose(focusable, "toggle");}
      else props.onChange(order, focusable ?? order[0]);
      return;
    }
    const index = current === undefined ? -1 : order.indexOf(current);
    const target = event.key === "ArrowDown" ? order[Math.min(order.length - 1, index + 1)]
      : event.key === "ArrowUp" ? order[Math.max(0, index < 0 ? 0 : index - 1)]
      : event.key === "Home" ? order[0] : event.key === "End" ? order[order.length - 1] : undefined;
    if (target === undefined) return;
    event.preventDefault(); event.stopPropagation();
    if (props.multiple && event.shiftKey && anchor.current === undefined && current !== undefined) anchor.current = current;
    choose(target, props.multiple && event.shiftKey ? "extend" : "only");
  };
  const onClick = (event: MouseEvent, option: ListBoxOption<Value>) => {
    if (option.disabled) return;
    if (props.multiple && event.shiftKey && anchor.current === undefined && current !== undefined) anchor.current = current;
    choose(option.value, !props.multiple ? "only" : event.shiftKey ? "extend" : event.ctrlKey || event.metaKey ? "toggle" : "only");
  };
  return <div ref={list} role="listbox" aria-label={label} aria-multiselectable={props.multiple || undefined} onKeyDown={onKeyDown}
    className={cx("flex min-w-0 flex-col overflow-y-auto rounded-control border border-border-strong bg-surface py-1", className)}>
    {options.map((option, index) => <div key={option.value} id={`${id}-${index}`} role="option" data-value={option.value}
      aria-selected={isSelected(option.value)} aria-disabled={option.disabled || undefined}
      tabIndex={option.value === focusable ? 0 : -1}
      className={cx("px-2 py-1 text-control outline-none select-none focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-focus/30",
        option.disabled ? "cursor-not-allowed text-fg-muted" : "cursor-pointer text-fg hover:bg-surface-hover",
        isSelected(option.value) && "bg-accent-subtle text-accent")}
      onClick={event => onClick(event, option)}>{option.label}</div>)}
  </div>;
}
