import {
  forwardRef,
  type InputHTMLAttributes,
} from "react";
import { CheckIcon, RangeSelectIcon } from "./icons";

interface DataValidationFormulaEntryProps {
  id: string;
  label: string;
  value: string;
  onValueChange: (value: string) => void;
  onSelectionActivity: (input: HTMLInputElement) => void;
  onTogglePicking: () => void;
  pickLabel: string;
  testId: string;
  invalid?: boolean;
  formulaOnly?: boolean;
  picking?: boolean;
  placeholder?: string;
  inputMode?: InputHTMLAttributes<HTMLInputElement>["inputMode"];
}

export const DataValidationFormulaEntry = forwardRef<
  HTMLInputElement,
  DataValidationFormulaEntryProps
>(function DataValidationFormulaEntry({
  id,
  label,
  value,
  onValueChange,
  onSelectionActivity,
  onTogglePicking,
  pickLabel,
  testId,
  invalid = false,
  formulaOnly = false,
  picking = false,
  placeholder,
  inputMode = "text",
}, ref) {
  return (
    <div className="block min-w-0">
      <label
        htmlFor={id}
        className="mb-1 block text-[13px] font-medium text-gray-900"
      >
        {label}
      </label>
      <span className={`flex h-9 items-center rounded-lg border bg-white pl-3 pr-1.5 focus-within:ring-2 ${
        invalid
          ? "border-red-400 focus-within:border-red-500 focus-within:ring-red-500/20"
          : picking
            ? "border-blue-500 focus-within:border-blue-600 focus-within:ring-blue-500/20"
            : "border-gray-300 focus-within:border-green-700 focus-within:ring-green-700/25"
      }`}>
        <input
          id={id}
          ref={ref}
          data-testid={testId}
          data-formula-only={formulaOnly ? "true" : "false"}
          data-picking={picking ? "true" : "false"}
          inputMode={inputMode}
          spellCheck={false}
          autoCapitalize="off"
          autoCorrect="off"
          className={`min-w-0 flex-1 bg-transparent text-[13px] text-gray-900 outline-none ${
            formulaOnly || value.trimStart().startsWith("=") ? "font-mono" : ""
          }`}
          value={value}
          aria-invalid={invalid ? "true" : undefined}
          onSelect={(event) => onSelectionActivity(event.currentTarget)}
          onKeyUp={(event) => onSelectionActivity(event.currentTarget)}
          onMouseUp={(event) => onSelectionActivity(event.currentTarget)}
          onChange={(event) => {
            onValueChange(event.currentTarget.value);
            onSelectionActivity(event.currentTarget);
          }}
          placeholder={placeholder}
        />
        <button
          type="button"
          data-testid={`${testId}-pick`}
          aria-label={pickLabel}
          aria-pressed={picking}
          title={pickLabel}
          className={`ml-2 flex h-7 w-7 shrink-0 items-center justify-center rounded-md border ${
            picking
              ? "border-blue-600 bg-blue-600 text-white hover:bg-blue-700"
              : "border-gray-300 bg-white text-gray-600 hover:bg-gray-50"
          }`}
          onClick={onTogglePicking}
        >
          {picking ? <CheckIcon /> : <RangeSelectIcon />}
        </button>
      </span>
    </div>
  );
});
