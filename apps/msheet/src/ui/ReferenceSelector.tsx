import {
  forwardRef,
  useId,
  type HTMLInputTypeAttribute,
  type InputHTMLAttributes,
  type ReactNode,
} from "react";
import { CheckIcon, RangeSelectIcon } from "./icons";

type ReferenceSelectorSize = "xs" | "sm" | "md" | "lg";
type ReferenceSelectorTone = "blue" | "green";

interface ReferenceSelectorProps {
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
  size?: ReferenceSelectorSize;
  spellCheck?: boolean;
  tone?: ReferenceSelectorTone;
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
  xs: {
    button: "h-5 w-5",
    field: "h-7 rounded-md pl-2 pr-1",
    input: "text-[12px]",
    label: "text-[11px]",
  },
  sm: {
    button: "h-6 w-6",
    field: "h-8 rounded-md pl-2 pr-1",
    input: "text-[12px]",
    label: "text-[11px]",
  },
  md: {
    button: "h-7 w-7",
    field: "h-9 rounded-lg pl-3 pr-1.5",
    input: "text-[13px]",
    label: "text-[13px]",
  },
  lg: {
    button: "h-7 w-7",
    field: "h-[38px] rounded-lg pl-3 pr-1.5",
    input: "text-[14px]",
    label: "text-[14px]",
  },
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
    size = "md",
    spellCheck,
    tone = "green",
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
    const inputId = id ?? generatedId;
    const styles = SIZE_STYLES[size];
    const isPicking = picking === true;
    const activeLabel = isPicking ? doneLabel : pickLabel;
    const fieldStateClass = invalid
      ? "border-red-400 focus-within:border-red-500 focus-within:ring-red-500/20"
      : isPicking
        ? "border-blue-500 focus-within:border-blue-600 focus-within:ring-blue-500/20"
        : tone === "blue"
          ? "border-gray-300 focus-within:border-blue-600 focus-within:ring-blue-600/20"
          : "border-gray-300 focus-within:border-green-700 focus-within:ring-green-700/25";

    return (
      <div className={`min-w-0 ${className}`.trim()}>
        {label ? (
          <label
            htmlFor={inputId}
            className={`mb-1 block font-medium ${
              tone === "blue" ? "text-gray-600" : "text-gray-900"
            } ${styles.label} ${labelClassName}`.trim()}
          >
            {label}
          </label>
        ) : null}
        <span className={`flex w-full items-center border focus-within:ring-2 ${
          styles.field
        } ${fieldStateClass} ${disabled ? "bg-gray-100" : "bg-white"}`}>
          <input
            id={inputId}
            ref={ref}
            type={type}
            inputMode={inputMode}
            data-testid={inputTestId}
            data-formula-only={dataFormulaOnly ? "true" : "false"}
            data-picking={isPicking ? "true" : "false"}
            className={`min-w-0 flex-1 bg-transparent text-gray-900 outline-none disabled:text-gray-500 ${
              styles.input
            } ${monospace ? "font-mono" : ""} ${inputClassName}`.trim()}
            value={value}
            disabled={disabled}
            readOnly={readOnly}
            spellCheck={spellCheck}
            autoCapitalize={autoCapitalize}
            autoCorrect={autoCorrect}
            placeholder={placeholder}
            aria-label={ariaLabel}
            aria-invalid={invalid || undefined}
            aria-describedby={ariaDescribedBy}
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
            className={`ml-2 flex shrink-0 items-center justify-center rounded-md border disabled:cursor-not-allowed disabled:opacity-40 ${
              styles.button
            } ${
              isPicking
                ? "border-blue-600 bg-blue-600 text-white hover:bg-blue-700"
                : "border-gray-300 bg-white text-gray-600 hover:bg-gray-50"
            }`}
            onClick={onPick}
          >
            {isPicking ? <CheckIcon /> : <RangeSelectIcon />}
          </button>
        </span>
        {errorMessage ? (
          <span
            className="mt-1 block text-[11px] font-medium text-red-600"
            data-testid={errorTestId}
          >
            {errorMessage}
          </span>
        ) : hint ? (
          <span className="mt-1 block text-[11px] text-gray-500">{hint}</span>
        ) : null}
        {isPicking && cancelLabel && onCancelPicking ? (
          <div
            className="mt-2 flex justify-end gap-2"
            data-testid={`${inputTestId}-picker-actions`}
          >
            <button
              type="button"
              className="rounded-md bg-gray-100 px-3 py-1.5 text-[12px] text-gray-700 hover:bg-gray-200"
              data-testid={`${inputTestId}-cancel`}
              onClick={onCancelPicking}
            >
              {cancelLabel}
            </button>
            <button
              type="button"
              className={`rounded-md px-3 py-1.5 text-[12px] font-medium text-white ${
                tone === "blue" ? "bg-blue-600 hover:bg-blue-700" : "bg-green-700 hover:bg-green-800"
              }`}
              data-testid={`${inputTestId}-done`}
              onClick={onPick}
            >
              {doneLabel}
            </button>
          </div>
        ) : null}
      </div>
    );
  },
);
