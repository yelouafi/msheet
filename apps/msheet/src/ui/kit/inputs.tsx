import type {ComponentProps} from "react";
import {cx} from "./class-names";

type AriaInvalid = ComponentProps<"input">["aria-invalid"];
// An invalid control keeps its danger border while focused.
const control = "h-control min-w-0 rounded-control border bg-surface px-2 text-control text-fg outline-none focus:border-accent focus:ring-2 focus:ring-focus/20 aria-invalid:border-danger aria-invalid:focus:border-danger aria-invalid:focus:ring-danger/20 disabled:cursor-not-allowed disabled:bg-surface-muted disabled:text-fg-muted";
const border = (invalid: AriaInvalid) => invalid === true || invalid === "true" ? "border-danger" : "border-border-strong";

export type TextInputProps = Omit<ComponentProps<"input">, "type"> & {type?: "text" | "search" | "email" | "url" | "password"};

/** Single-line text input. `className` is for layout only. */
export function TextInput({type = "text", className, ...props}: TextInputProps) {
  return <input type={type} className={cx(control, border(props["aria-invalid"]), className)} {...props} />;
}

export type NumberInputProps = Omit<ComponentProps<"input">, "type" | "inputMode">;

/** Numeric entry: a text input with `inputMode="decimal"`, never `type="number"`; the caller parses (locale-aware). */
export function NumberInput({className, ...props}: NumberInputProps) {
  return <input type="text" inputMode="decimal" className={cx(control, border(props["aria-invalid"]), className)} {...props} />;
}

/** Native select. `className` is for layout only. */
export function Select({className, ...props}: ComponentProps<"select">) {
  return <select className={cx(control, "pr-6", border(props["aria-invalid"]), className)} {...props} />;
}
