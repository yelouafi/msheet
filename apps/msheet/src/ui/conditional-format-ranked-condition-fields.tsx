interface ConditionalFormatRankedConditionFieldsProps {
  clearReferenceTarget: () => void;
  rankModeItemsLabel: string;
  rankModeLabel: string;
  rankModePercentLabel: string;
  rankedMode: "count" | "percent";
  rankedValue: string;
  rankedValueLabel: string;
  setRankedMode: (value: "count" | "percent") => void;
  setRankedValue: (value: string) => void;
}

export function ConditionalFormatRankedConditionFields({
  clearReferenceTarget,
  rankModeItemsLabel,
  rankModeLabel,
  rankModePercentLabel,
  rankedMode,
  rankedValue,
  rankedValueLabel,
  setRankedMode,
  setRankedValue,
}: ConditionalFormatRankedConditionFieldsProps) {
  return (
    <div className="grid grid-cols-2 gap-2">
      <label className="block">
        <span className="mb-1 block text-body font-medium text-fg-secondary">
          {rankedValueLabel}
        </span>
        <input
          type="number"
          min={rankedMode === "count" ? 1 : 0.01}
          max={rankedMode === "percent" ? 100 : undefined}
          step={rankedMode === "count" ? 1 : 0.01}
          className="h-[32px] w-full min-w-0 rounded-md border border-border-strong px-2 text-body text-fg"
          value={rankedValue}
          onFocus={clearReferenceTarget}
          onChange={(event) => setRankedValue(event.target.value)}
          aria-label={rankedValueLabel}
        />
      </label>
      <div>
        <span className="mb-1 block text-body font-medium text-fg-secondary">
          {rankModeLabel}
        </span>
        <div
          className="grid h-[32px] grid-cols-2 rounded-md border border-border-strong bg-surface-muted p-0.5"
          role="group"
          aria-label={rankModeLabel}
        >
          {(["count", "percent"] as const).map((mode) => (
            <button
              key={mode}
              type="button"
              className={`rounded px-2 text-control font-medium ${
                rankedMode === mode
                  ? "bg-surface text-accent-hover shadow-sm"
                  : "text-fg-secondary hover:bg-surface/70"
              }`}
              onClick={() => {
                clearReferenceTarget();
                setRankedMode(mode);
              }}
              aria-pressed={rankedMode === mode}
            >
              {mode === "count" ? rankModeItemsLabel : rankModePercentLabel}
            </button>
          ))}
        </div>
      </div>
    </div>
  );
}
