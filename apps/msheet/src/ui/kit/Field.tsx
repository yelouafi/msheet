import {cloneElement, useId, type ReactElement, type ReactNode} from "react";
import {cx} from "./class-names";
import {InlineError} from "./InlineError";

type FieldControlProps = {id?: string; "aria-describedby"?: string; "aria-invalid"?: boolean | "true" | "false" | "grammar" | "spelling"};

/**
 * A labelled form field. The single child control receives `id` (unless it has one), `aria-describedby` naming the
 * hint and error (merged with its own), and `aria-invalid` while `error` is set. `className` is for layout only.
 */
export function Field({label, hint, error, className, children}: {
  label: ReactNode; hint?: ReactNode; error?: ReactNode; className?: string; children: ReactElement<FieldControlProps>;
}) {
  const generated = useId();
  const id = children.props.id ?? `${generated}-control`;
  const hintId = hint ? `${generated}-hint` : undefined, errorId = error ? `${generated}-error` : undefined;
  const describedBy = [children.props["aria-describedby"], hintId, errorId].filter(Boolean).join(" ") || undefined;
  const control = cloneElement(children, {id, "aria-describedby": describedBy, ...(error ? {"aria-invalid": true} : {})});
  return <div className={cx("flex min-w-0 flex-col gap-1", className)}>
    <label htmlFor={id} className="text-control font-medium text-fg-secondary">{label}</label>
    {control}
    {hint ? <p id={hintId} className="text-caption text-fg-muted">{hint}</p> : null}
    {error ? <InlineError id={errorId}>{error}</InlineError> : null}
  </div>;
}
