import {cloneElement, useId, type ReactElement, type ReactNode} from "react";
import {cx} from "./class-names";

/**
 * Alternative actions of a decision dialog, one per row, each followed by the consequence it has. Cancel belongs in
 * the dialog footer, not in the list. `className` is for layout only.
 */
export function ChoiceList({className, children}: {className?: string; children: ReactNode}) {
  return <ul className={cx("flex flex-col divide-y divide-border", className)}>{children}</ul>;
}

/**
 * One choice: its action (a kit Button) with a one-line consequence and an optional warning under it, both wired to
 * the action with `aria-describedby` so they read as part of this choice, not as a caption of the next.
 */
export function Choice({action, description, warning}: {
  action: ReactElement<{"aria-describedby"?: string}>; description: ReactNode; warning?: ReactNode;
}) {
  const id = useId(), descriptionId = `${id}-description`, warningId = warning ? `${id}-warning` : undefined;
  const describedBy = [action.props["aria-describedby"], descriptionId, warningId].filter(Boolean).join(" ");
  return <li className="flex flex-col items-start gap-1 py-3 first:pt-0 last:pb-0">
    {cloneElement(action, {"aria-describedby": describedBy})}
    <p id={descriptionId} className="text-control text-fg-muted">{description}</p>
    {warning ? <p id={warningId} className="text-control text-danger">{warning}</p> : null}
  </li>;
}
