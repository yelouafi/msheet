import type { ConditionalFormatReferenceTarget } from "./conditional-format-reference-target";
import { ConditionalFormatReferenceInput } from "./conditional-format-reference-input";
import type { ConditionalFormatReferenceEditing } from "./use-conditional-format-reference-editing";

interface ConditionalFormatSingleReferenceConditionFieldProps {
  ariaLabel: string;
  bridge: ConditionalFormatReferenceEditing;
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
        editing={bridge}
        errorId={errorId}
        errorMessage={errorMessage}
        invalid={invalid}
        monospace={monospace}
        target={target}
        value={value}
        onValueChange={onValueChange}
      />
    </div>
  );
}
