import type {ComponentProps} from "react";
import {cx} from "./class-names";

/** `danger-subtle`: a secondary destructive action next to a blue primary (remove link, delete note). */
export type ButtonVariant = "primary" | "secondary" | "danger" | "danger-subtle" | "ghost";
export type ButtonSize = "sm" | "md";

const base = "inline-flex shrink-0 items-center justify-center gap-1.5 rounded-control font-medium outline-none focus-visible:ring-2 focus-visible:ring-focus/30 disabled:cursor-not-allowed disabled:opacity-40";
const variants: Record<ButtonVariant, string> = {
  primary: "bg-accent text-accent-fg enabled:hover:bg-accent-hover",
  secondary: "border border-border-strong bg-surface text-fg enabled:hover:bg-surface-hover",
  danger: "bg-danger text-accent-fg enabled:hover:opacity-90",
  "danger-subtle": "border border-danger bg-surface text-danger enabled:hover:bg-danger-subtle",
  ghost: "text-fg-secondary enabled:hover:bg-surface-hover",
};
const sizes: Record<ButtonSize, string> = {sm: "h-control-sm px-2 text-caption", md: "h-control px-3 text-control"};

export type ButtonProps = ComponentProps<"button"> & {variant?: ButtonVariant; size?: ButtonSize};

/** Kit button. `type` defaults to "button"; `className` is for layout only (margin, width, placement). */
export function Button({variant = "secondary", size = "md", type = "button", className, ...props}: ButtonProps) {
  return <button type={type} className={cx(base, variants[variant], sizes[size], className)} {...props} />;
}

export type IconButtonProps = Omit<ComponentProps<"button">, "aria-label" | "title"> & {
  /** Accessible name, also shown as the tooltip. Required: the button has no visible text. */
  label: string; variant?: "secondary" | "ghost"; size?: ButtonSize;
};

/** Icon-only button with a required accessible name and a `title` tooltip; with `aria-pressed` it is a toggle that shows
 * its pressed state. `className` is for layout only. */
export function IconButton({label, variant = "ghost", size = "md", type = "button", className, ...props}: IconButtonProps) {
  return <button type={type} aria-label={label} title={label}
    className={cx(base, variants[variant], "aria-pressed:bg-accent-subtle aria-pressed:text-accent",
      size === "sm" ? "size-control-sm" : "size-control", className)} {...props} />;
}
