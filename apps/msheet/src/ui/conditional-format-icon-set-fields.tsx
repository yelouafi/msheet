import type { ConditionalFormatIconSetId } from "./spreadsheet-ui-session";
import type { ConditionalFormatReferenceEditing } from "./use-conditional-format-reference-editing";
import {
  ICON_SET_THRESHOLD_OPTIONS,
  type ColorScaleStopType,
} from "./conditional-format-visual-model";
import { ConditionalFormatStopControl } from "./conditional-format-stop-control";
import { ConditionalFormatIconGlyph } from "./conditional-format-icon-set-preview";
import { ConditionalFormatIconSetPicker } from "./conditional-format-icon-set-picker";
import {useUiStrings} from "./kit/ui-language";

interface Props {
  iconSet: ConditionalFormatIconSetId;
  iconSetReverse: boolean;
  iconSetShowValue: boolean;
  lowInvalid: boolean;
  lowType: ColorScaleStopType;
  lowValue: string;
  highInvalid: boolean;
  highType: ColorScaleStopType;
  highValue: string;
  clearReferenceTarget: () => void;
  referenceEditing: ConditionalFormatReferenceEditing;
  selectColorScaleStopType: (target: "min" | "mid" | "max", stopType: ColorScaleStopType) => void;
  setIconSet: (value: ConditionalFormatIconSetId) => void;
  setIconSetReverse: (value: boolean) => void;
  setIconSetShowValue: (value: boolean) => void;
  setLowValue: (value: string) => void;
  setHighValue: (value: string) => void;
}

export function ConditionalFormatIconSetFields(props: Props) {
  const { t } = useUiStrings();
  const displayIconIndices: Array<0 | 1 | 2> = props.iconSetReverse
    ? [0, 1, 2]
    : [2, 1, 0];
  const formatThresholdLabel = (value: string) => {
    const trimmed = value.trim();
    return /^[=+]/.test(trimmed)
      ? t("conditionalFormat.stopFormula")
      : trimmed || "—";
  };
  const highValueLabel = formatThresholdLabel(props.highValue);
  const lowValueLabel = formatThresholdLabel(props.lowValue);

  return (
    <>
      <div className="block">
        <span className="mb-1 block text-body font-medium text-fg-secondary">
          {t("conditionalFormat.iconSetStyle")}
        </span>
        <ConditionalFormatIconSetPicker
          value={props.iconSet}
          onChange={props.setIconSet}
          onFocus={props.clearReferenceTarget}
        />
      </div>
      <div>
        <span className="mb-1.5 block text-body font-medium text-fg-secondary">
          {t("conditionalFormat.iconSetOptions")}
        </span>
        <div className="space-y-1.5">
          <label className="flex items-center gap-2 text-body text-fg-secondary">
            <input data-testid="conditional-format-icon-set-reverse" type="checkbox" checked={props.iconSetReverse} onFocus={props.clearReferenceTarget} onChange={(event) => props.setIconSetReverse(event.currentTarget.checked)} />
            <span>{t("conditionalFormat.reverseIconOrder")}</span>
          </label>
          <label className="flex items-center gap-2 text-body text-fg-secondary">
            <input data-testid="conditional-format-icon-set-show-icon-only" type="checkbox" checked={!props.iconSetShowValue} onFocus={props.clearReferenceTarget} onChange={(event) => props.setIconSetShowValue(!event.currentTarget.checked)} />
            <span>{t("conditionalFormat.showIconOnly")}</span>
          </label>
        </div>
      </div>
      <div className="border-t border-accent/20 pt-3">
        <div className="mb-1 grid grid-cols-[48px_minmax(0,1fr)] gap-2 text-caption font-semibold uppercase tracking-wide text-fg-muted">
          <span>{t("conditionalFormat.iconSetDisplay")}</span>
          <span className="grid grid-cols-[minmax(0,1fr)_100px] gap-1.5">
            <span>{t("conditionalFormat.iconSetValue")}</span>
            <span>{t("conditionalFormat.iconSetType")}</span>
          </span>
        </div>
        <div className="space-y-1.5">
          <div data-testid="conditional-format-icon-condition-high" className="grid grid-cols-[48px_minmax(0,1fr)] gap-2 rounded-md border border-border bg-surface p-1.5">
            <span className="flex h-7 w-8 items-center justify-center rounded bg-surface-hover">
              <ConditionalFormatIconGlyph iconSet={props.iconSet} iconIndex={displayIconIndices[0]!} className="h-4 w-4" />
            </span>
            <div className="min-w-0">
              <div className="mb-1 text-caption text-fg-secondary">
                {t("conditionalFormat.iconSetWhenAtLeast")}
              </div>
              <ConditionalFormatStopControl
                target="max"
                layout="inline"
                label={t("conditionalFormat.iconSetHighThreshold")}
                typeLabel={t("conditionalFormat.iconSetHighThresholdType")}
                stopType={props.highType}
                value={props.highValue}
                invalid={props.highInvalid}
                options={ICON_SET_THRESHOLD_OPTIONS}
                setValue={props.setHighValue}
                clearReferenceTarget={props.clearReferenceTarget}
                referenceEditing={props.referenceEditing}
                selectColorScaleStopType={props.selectColorScaleStopType}
              />
            </div>
          </div>
          <div data-testid="conditional-format-icon-condition-middle" className="grid grid-cols-[48px_minmax(0,1fr)] gap-2 rounded-md border border-border bg-surface p-1.5">
            <span className="flex h-7 w-8 items-center justify-center rounded bg-surface-hover">
              <ConditionalFormatIconGlyph iconSet={props.iconSet} iconIndex={displayIconIndices[1]!} className="h-4 w-4" />
            </span>
            <div className="min-w-0">
              <div className="mb-1 text-caption text-fg-secondary">
                {t("conditionalFormat.iconSetWhenBelowAndAtLeast", { value: highValueLabel })}
              </div>
              <ConditionalFormatStopControl
                target="min"
                layout="inline"
                label={t("conditionalFormat.iconSetLowThreshold")}
                typeLabel={t("conditionalFormat.iconSetLowThresholdType")}
                stopType={props.lowType}
                value={props.lowValue}
                invalid={props.lowInvalid}
                options={ICON_SET_THRESHOLD_OPTIONS}
                setValue={props.setLowValue}
                clearReferenceTarget={props.clearReferenceTarget}
                referenceEditing={props.referenceEditing}
                selectColorScaleStopType={props.selectColorScaleStopType}
              />
            </div>
          </div>
          <div data-testid="conditional-format-icon-condition-low" className="grid min-h-[42px] grid-cols-[48px_minmax(0,1fr)] items-center gap-2 rounded-md border border-border bg-surface p-1.5">
            <span className="flex h-7 w-8 items-center justify-center rounded bg-surface-hover">
              <ConditionalFormatIconGlyph iconSet={props.iconSet} iconIndex={displayIconIndices[2]!} className="h-4 w-4" />
            </span>
            <span className="text-caption text-fg-secondary">
              {t("conditionalFormat.iconSetWhenBelow", { value: lowValueLabel })}
            </span>
          </div>
        </div>
      </div>
    </>
  );
}
