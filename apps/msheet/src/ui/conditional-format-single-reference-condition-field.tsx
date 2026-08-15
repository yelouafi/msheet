import type { ConditionalFormatReferenceTarget } from "./conditional-format-reference-target";
import {
  ConditionalFormatReferenceInput,
  type ConditionalFormatReferenceInputBridge,
} from "./conditional-format-reference-input";

interface ConditionalFormatSingleReferenceConditionFieldProps {
  ariaLabel: string;
  bridge: ConditionalFormatReferenceInputBridge;
  errorId: string;
  errorMessage: string;
  invalid: boolean;
  target: ConditionalFormatReferenceTarget;
  value: string;
  onValueChange: (value: string) => void;
  monospace?: boolean;
}

export function ConditionalFormatSingleReferenceConditionField({
  ariaLabel,
  bridge,
  errorId,
  errorMessage,
  invalid,
  target,
  value,
  onValueChange,
  monospace = false,
}: ConditionalFormatSingleReferenceConditionFieldProps) {
  return (
    <div>
      <ConditionalFormatReferenceInput
        ariaLabel={ariaLabel}
        baseClassName={`h-[32px] w-full min-w-0 rounded-md border px-2 ${monospace ? "font-mono " : ""}text-[13px] text-gray-800`}
        bridge={bridge}
        errorId={errorId}
        errorMessage={errorMessage}
        invalid={invalid}
        target={target}
        value={value}
        onValueChange={onValueChange}
      />
    </div>
  );
}
