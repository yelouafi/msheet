import type {ComponentProps} from "react";
import {cx} from "./class-names";

export type BadgeTone = "neutral" | "accent";

const tones: Record<BadgeTone, string> = {neutral: "bg-surface-hover text-fg-secondary", accent: "bg-accent-subtle text-accent"};

/** A short status or category label (a "Current" marker, a file kind). `className` is for layout only. */
export function Badge({tone = "neutral", className, ...props}: ComponentProps<"span"> & {tone?: BadgeTone}) {
  return <span className={cx("inline-flex shrink-0 items-center whitespace-nowrap rounded-control px-2 py-0.5 text-caption", tones[tone], className)} {...props} />;
}
