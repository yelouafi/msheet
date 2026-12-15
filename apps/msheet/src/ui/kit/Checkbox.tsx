import type {ComponentProps, ReactNode} from "react";
import {cx} from "./class-names";

export type CheckboxProps = Omit<ComponentProps<"input">, "type"> & {label: ReactNode};

/** Native checkbox with its label. `className` (layout only) applies to the label wrapper. */
export function Checkbox({label, className, disabled, ...props}: CheckboxProps) {
  return <label className={cx("inline-flex items-center gap-2 text-control", disabled ? "cursor-not-allowed text-fg-muted" : "cursor-pointer text-fg", className)}>
    <input type="checkbox" disabled={disabled} className="size-4 shrink-0 accent-accent outline-none focus-visible:ring-2 focus-visible:ring-focus/30" {...props} />
    <span className="min-w-0">{label}</span>
  </label>;
}
