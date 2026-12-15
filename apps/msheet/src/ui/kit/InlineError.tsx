import type {ComponentProps} from "react";
import {cx} from "./class-names";

/** Inline validation or operation error, announced as an alert. `className` is for layout only. */
export function InlineError({className, ...props}: ComponentProps<"p">) {
  return <p role="alert" className={cx("text-caption text-danger", className)} {...props} />;
}
