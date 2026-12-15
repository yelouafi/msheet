import {Fragment, useId, type ReactNode} from "react";
import {cx} from "./class-names";
import {InlineError} from "./InlineError";

/** `description`: a one-line consequence under the option's label, read with it (`aria-describedby`). */
export type RadioOption<Value extends string> = {value: Value; label: ReactNode; description?: ReactNode; disabled?: boolean};

/**
 * Native radio buttons in a fieldset with a legend: arrow keys move the choice and Tab enters at the checked option.
 * `className` is for layout only.
 */
export function RadioGroup<Value extends string>({legend, options, value, onChange, name, disabled, hint, error, orientation = "vertical", className}: {
  legend: ReactNode; options: readonly RadioOption<Value>[]; value: Value | undefined; onChange: (value: Value) => void;
  name?: string; disabled?: boolean; hint?: ReactNode; error?: ReactNode; orientation?: "vertical" | "horizontal"; className?: string;
}) {
  const generated = useId();
  const groupName = name ?? `${generated}-radio`;
  const hintId = hint ? `${generated}-hint` : undefined, errorId = error ? `${generated}-error` : undefined;
  const describedBy = [hintId, errorId].filter(Boolean).join(" ") || undefined;
  return <fieldset disabled={disabled} aria-describedby={describedBy} className={cx("flex min-w-0 flex-col gap-1", className)}>
    <legend className="mb-1 text-control font-medium text-fg-secondary">{legend}</legend>
    <div className={cx("flex gap-x-4 gap-y-1", orientation === "vertical" ? "flex-col" : "flex-row flex-wrap")}>
      {options.map(option => {
        const optionDisabled = disabled || option.disabled;
        const descriptionId = option.description ? `${generated}-${option.value}-description` : undefined;
        const radio = <label className={cx("inline-flex items-center gap-2 text-control", optionDisabled ? "cursor-not-allowed text-fg-muted" : "cursor-pointer text-fg")}>
          <input type="radio" name={groupName} value={option.value} checked={value === option.value} disabled={option.disabled}
            aria-invalid={error ? true : undefined} aria-describedby={descriptionId} onChange={() => onChange(option.value)}
            className="size-4 shrink-0 accent-accent outline-none focus-visible:ring-2 focus-visible:ring-focus/30" />
          <span>{option.label}</span>
        </label>;
        // The description sits outside the label, so it describes the radio without joining its name.
        return option.description ? <div key={option.value} className="flex min-w-0 flex-col">
          {radio}
          <span id={descriptionId} className="pl-6 text-caption text-fg-muted">{option.description}</span>
        </div> : <Fragment key={option.value}>{radio}</Fragment>;
      })}
    </div>
    {hint ? <p id={hintId} className="text-caption text-fg-muted">{hint}</p> : null}
    {error ? <InlineError id={errorId}>{error}</InlineError> : null}
  </fieldset>;
}
