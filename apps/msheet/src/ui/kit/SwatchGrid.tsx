import {useRef, type KeyboardEvent, type Ref} from "react";
import {cx} from "./class-names";

export interface SwatchGridProps {
  /** `#rrggbb` colors, in grid order. */
  colors: readonly string[];
  /** The checked color, compared exactly (callers normalize). */
  selected: string | undefined;
  label(color: string): string;
  /** `undefined` is the `none` choice. */
  onSelect(color: string | undefined): void;
  /**
   * `radio`: a roving radio set (one tab stop; arrows, Home and End move and select). `menuitemradio`: items of an
   * enclosing menu, whose keyboard handling is the menu's.
   */
  role?: "radio" | "menuitemradio";
  /** A leading full-width "no color" choice (`selected` undefined), part of the same radio set. */
  none?: {label: string; testId?: string};
  /** Ref to the swatch that should take focus when the set opens (the checked one, else the first choice). */
  initialFocusRef?: Ref<HTMLButtonElement>;
  /** False: no choice holds the tab stop (focus starts elsewhere, e.g. a custom color input). */
  tabStop?: boolean;
  swatchTestId?: string;
  className?: string;
}

/**
 * A grid of color swatches with the checked one ringed (docs/ui-shell.md, kit). Used by the color picker menu and the
 * sheet tab color dialog.
 */
export function SwatchGrid({colors, selected, label, onSelect, role = "radio", none, initialFocusRef, tabStop = true, swatchTestId, className}: SwatchGridProps) {
  const items = useRef<Array<HTMLButtonElement | null>>([]);
  const choices: Array<string | undefined> = none ? [undefined, ...colors] : [...colors];
  const checkedIndex = choices.findIndex(choice => choice === selected);
  const stopIndex = tabStop ? (checkedIndex >= 0 ? checkedIndex : 0) : -1;
  const select = (index: number) => onSelect(choices[index]);
  const keyDown = (event: KeyboardEvent<HTMLButtonElement>, index: number) => {
    if (role !== "radio") return;
    const last = choices.length - 1;
    const next = event.key === "ArrowRight" || event.key === "ArrowDown" ? (index + 1) % choices.length
      : event.key === "ArrowLeft" || event.key === "ArrowUp" ? (index - 1 + choices.length) % choices.length
      : event.key === "Home" ? 0 : event.key === "End" ? last : null;
    if (next === null) return;
    event.preventDefault();
    select(next);
    items.current[next]?.focus();
  };
  const ref = (index: number) => (node: HTMLButtonElement | null) => {
    items.current[index] = node;
    if (index === (checkedIndex >= 0 ? checkedIndex : 0) && initialFocusRef) {
      if (typeof initialFocusRef === "function") initialFocusRef(node);
      else (initialFocusRef as {current: HTMLButtonElement | null}).current = node;
    }
  };
  const common = (index: number, checked: boolean) => ({
    ref: ref(index), type: "button" as const, role, "aria-checked": checked,
    tabIndex: role === "radio" ? (index === stopIndex ? 0 : -1) : undefined,
    onClick: () => select(index), onKeyDown: (event: KeyboardEvent<HTMLButtonElement>) => keyDown(event, index),
  });
  const ring = (checked: boolean) => checked ? "ring-2 ring-accent ring-offset-2 ring-offset-surface" : "";
  return <div className={className}>
    {none ? <button {...common(0, selected === undefined)} aria-label={none.label} data-testid={none.testId}
      className={cx("mb-3 flex h-control-lg w-full items-center gap-2 rounded-popover border bg-surface px-3 text-left text-control font-medium text-fg-secondary outline-none focus-visible:ring-2 focus-visible:ring-focus/40",
        selected === undefined ? "border-accent ring-2 ring-accent/25" : "border-border-strong hover:border-fg-muted")}>
      <span className="relative h-5 w-5 rounded border border-border-strong bg-surface" aria-hidden>
        <span className="absolute left-1/2 top-1/2 h-px w-5 -translate-x-1/2 -translate-y-1/2 -rotate-45 bg-danger" />
      </span>
      {none.label}
    </button> : null}
    <div className="grid grid-cols-9 justify-items-center gap-1.5">
      {colors.map((color, position) => {
        const index = none ? position + 1 : position, checked = color === selected;
        return <button key={color} {...common(index, checked)} aria-label={label(color)} title={label(color)} data-color={color} data-testid={swatchTestId}
          className={cx("size-6.5 rounded-full border border-fg/10 outline-none transition-transform hover:scale-105 focus-visible:ring-2 focus-visible:ring-focus/60 focus-visible:ring-offset-1", ring(checked))}
          style={{backgroundColor: color}} />;
      })}
    </div>
  </div>;
}
