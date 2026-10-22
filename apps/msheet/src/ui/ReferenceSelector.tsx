import {
  forwardRef,
  useId,
  type HTMLInputTypeAttribute,
  type InputHTMLAttributes,
  type ReactNode,
} from "react";
import { CheckIcon, RangeSelectIcon } from "./icons";
import { Button } from "./kit/Button";
import { PICK_FIELD_ATTRIBUTE } from "./kit/ModalDialog";
import { InlineError } from "./kit/InlineError";

type ReferenceSelectorSize = "xs" | "sm" | "md";

export interface ReferenceSelectorProps {
  ariaDescribedBy?: string;
  ariaLabel?: string;
  autoCapitalize?: string;
  autoCorrect?: string;
  cancelLabel?: string;
  className?: string;
  dataFormulaOnly?: boolean;
  disabled?: boolean;
  doneLabel: string;
  errorMessage?: string | null;
  errorTestId?: string;
  hint?: ReactNode;
  id?: string;
  inputClassName?: string;
  inputMode?: InputHTMLAttributes<HTMLInputElement>["inputMode"];
  inputTestId: string;
  invalid?: boolean;
  label?: ReactNode;
  labelClassName?: string;
  monospace?: boolean;
  pickLabel: string;
  pickTestId?: string;
  picking?: boolean;
  placeholder?: string;
  readOnly?: boolean;
  required?: boolean;
  size?: ReferenceSelectorSize;
  spellCheck?: boolean;
  type?: HTMLInputTypeAttribute;
  value: string;
  onBlur?: InputHTMLAttributes<HTMLInputElement>["onBlur"];
  onCancelPicking?: () => void;
  onFocus?: InputHTMLAttributes<HTMLInputElement>["onFocus"];
  onKeyDown?: InputHTMLAttributes<HTMLInputElement>["onKeyDown"];
  onKeyUp?: InputHTMLAttributes<HTMLInputElement>["onKeyUp"];
  onMouseUp?: InputHTMLAttributes<HTMLInputElement>["onMouseUp"];
  onPick: () => void;
  onSelect?: InputHTMLAttributes<HTMLInputElement>["onSelect"];
  onValueChange: (value: string, input: HTMLInputElement) => void;
}

const SIZE_STYLES: Record<ReferenceSelectorSize, {
  button: string;
  field: string;
  input: string;
  label: string;
}> = {
  xs: {button: "size-5", field: "h-7 pl-2 pr-1", input: "text-control", label: "text-caption"},
  sm: {button: "size-6", field: "h-8 pl-2 pr-1", input: "text-control", label: "text-caption"},
  md: {button: "size-7", field: "h-9 pl-3 pr-1.5", input: "text-body", label: "text-body"},
};

export const ReferenceSelector = forwardRef<HTMLInputElement, ReferenceSelectorProps>(
  function ReferenceSelector({
    ariaDescribedBy,
    ariaLabel,
    autoCapitalize,
    autoCorrect,
    cancelLabel,
    className = "",
    dataFormulaOnly = false,
    disabled = false,
    doneLabel,
    errorMessage = null,
    errorTestId,
    hint,
    id,
    inputClassName = "",
    inputMode = "text",
    inputTestId,
    invalid = false,
    label,
    labelClassName = "",
    monospace = false,
    pickLabel,
    pickTestId = `${inputTestId}-pick`,
    picking,
    placeholder,
    readOnly = false,
    required,
    size = "md",
    spellCheck,
    type = "text",
    value,
    onBlur,
    onCancelPicking,
    onFocus,
    onKeyDown,
    onKeyUp,
    onMouseUp,
    onPick,
    onSelect,
    onValueChange,
  }, ref) {
    const generatedId = useId();
    const errorId = `${generatedId}-error`;
    const inputId = id ?? generatedId;
    const styles = SIZE_STYLES[size];
    const isPicking = picking === true;
    const activeLabel = isPicking ? doneLabel : pickLabel;
    const fieldStateClass = invalid
      ? "border-danger focus-within:ring-danger/20"
      : isPicking
        ? "border-accent focus-within:ring-focus/20"
        : "border-border-strong focus-within:border-accent focus-within:ring-focus/20";

    return (
      <div className={`min-w-0 ${className}`.trim()}>
        {label ? (
          <label
            htmlFor={inputId}
            className={`mb-1 block font-medium text-fg-secondary ${styles.label} ${labelClassName}`.trim()}
          >
            {label}
          </label>
        ) : null}
        <span className={`flex w-full items-center rounded-control border focus-within:ring-2 ${
          styles.field
        } ${fieldStateClass} ${disabled ? "bg-surface-muted" : "bg-surface"}`}>
          <input
            id={inputId}
            ref={ref}
            type={type}
            inputMode={inputMode}
            data-testid={inputTestId}
            data-formula-only={dataFormulaOnly ? "true" : "false"}
            data-picking={isPicking ? "true" : "false"}
            {...{[PICK_FIELD_ATTRIBUTE]: ""}}
            className={`min-w-0 flex-1 bg-transparent text-fg outline-none disabled:text-fg-muted ${
              styles.input
            } ${monospace ? "font-mono" : ""} ${inputClassName}`.trim()}
            value={value}
            disabled={disabled}
            readOnly={readOnly}
            required={required}
            spellCheck={spellCheck}
            autoCapitalize={autoCapitalize}
            autoCorrect={autoCorrect}
            placeholder={placeholder}
            aria-label={ariaLabel}
            aria-invalid={invalid || undefined}
            aria-describedby={[ariaDescribedBy, errorMessage ? errorId : undefined].filter(Boolean).join(" ") || undefined}
            onBlur={onBlur}
            onFocus={onFocus}
            onKeyDown={onKeyDown}
            onKeyUp={onKeyUp}
            onMouseUp={onMouseUp}
            onSelect={onSelect}
            onChange={(event) => onValueChange(event.currentTarget.value, event.currentTarget)}
          />
          <button
            type="button"
            data-testid={pickTestId}
            aria-label={activeLabel}
            aria-pressed={picking === undefined ? undefined : isPicking}
            title={activeLabel}
            disabled={disabled}
            className={`ml-2 flex shrink-0 items-center justify-center rounded-control border disabled:cursor-not-allowed disabled:opacity-40 ${
              styles.button
            } ${
              isPicking
                ? "border-accent bg-accent text-accent-fg hover:bg-accent-hover"
                : "border-border-strong bg-surface text-fg-muted hover:bg-surface-hover"
            }`}
            onClick={onPick}
          >
            {isPicking ? <CheckIcon /> : <RangeSelectIcon />}
          </button>
        </span>
        {errorMessage ? (
          <InlineError id={errorId} className="mt-1 font-medium" data-testid={errorTestId}>
            {errorMessage}
          </InlineError>
        ) : hint ? (
          <span className="mt-1 block text-caption text-fg-muted">{hint}</span>
        ) : null}
        {isPicking && cancelLabel && onCancelPicking ? (
          <div
            className="mt-2 flex justify-end gap-2"
            data-testid={`${inputTestId}-picker-actions`}
          >
            <Button size="sm" data-testid={`${inputTestId}-cancel`} onClick={onCancelPicking}>
              {cancelLabel}
            </Button>
            <Button size="sm" variant="primary" data-testid={`${inputTestId}-done`} onClick={onPick}>
              {doneLabel}
            </Button>
          </div>
        ) : null}
      </div>
    );
  },
);
