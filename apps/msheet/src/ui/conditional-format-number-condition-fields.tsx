import {
  ConditionalFormatReferenceInput,
  type ConditionalFormatReferenceInputBridge,
} from "./conditional-format-reference-input";

interface ConditionalFormatNumberConditionFieldsProps {
  bridge: ConditionalFormatReferenceInputBridge;
  invalidMessage: string;
  needsSecondThreshold: boolean;
  threshold: string;
  threshold2: string;
  threshold2ErrorVisible: boolean;
  thresholdErrorVisible: boolean;
  threshold2Label: string;
  thresholdLabel: string;
  setThreshold: (value: string) => void;
  setThreshold2: (value: string) => void;
}

export function ConditionalFormatNumberConditionFields({
  bridge,
  invalidMessage,
  needsSecondThreshold,
  threshold,
  threshold2,
  threshold2ErrorVisible,
  thresholdErrorVisible,
  threshold2Label,
  thresholdLabel,
  setThreshold,
  setThreshold2,
}: ConditionalFormatNumberConditionFieldsProps) {
  return (
    <div className={needsSecondThreshold ? "grid grid-cols-2 gap-2" : ""}>
      <div className="min-w-0">
        <ConditionalFormatReferenceInput
          ariaLabel={thresholdLabel}
          baseClassName="h-[32px] w-full min-w-0 rounded-md border px-2 text-[13px] text-gray-800"
          bridge={bridge}
          errorId="conditional-format-threshold-error"
          errorMessage={invalidMessage}
          inputMode="decimal"
          invalid={thresholdErrorVisible}
          target="threshold"
          value={threshold}
          onValueChange={setThreshold}
        />
      </div>
      {needsSecondThreshold ? (
        <div className="min-w-0">
          <ConditionalFormatReferenceInput
            ariaLabel={threshold2Label}
            baseClassName="h-[32px] w-full min-w-0 rounded-md border px-2 text-[13px] text-gray-800"
            bridge={bridge}
            errorId="conditional-format-threshold2-error"
            errorMessage={invalidMessage}
            inputMode="decimal"
            invalid={threshold2ErrorVisible}
            target="threshold2"
            value={threshold2}
            onValueChange={setThreshold2}
          />
        </div>
      ) : null}
    </div>
  );
}
