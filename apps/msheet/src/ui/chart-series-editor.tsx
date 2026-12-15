import {DEFAULT_CHART_MARKER_LINE_COLOR} from "./spreadsheet-ui-session";
import type {
  KeyboardEvent as ReactKeyboardEvent,
  ReactNode,
} from "react";
import type {
  ChartAxisGroup,
  ChartLineDashStyle,
  ChartMarkerShape,
  ChartSeriesStyle,
  ChartType,
  WorkbookChartPanelReadModel,
} from "./spreadsheet-ui-session";
import { ColorPicker } from "./controls/ColorPicker";
import {
  ChevronDownIcon,
  ChevronRightIcon,
  DeleteIcon,
  MoveDownIcon,
  MoveUpIcon,
} from "./icons";
import {ReferenceField} from "./controls/ReferenceField";
import {useReferencePickField, type ReferencePickFieldOptions} from "./controls/use-reference-pick-field";
import type {WorkbookReferencePickRequest} from "./spreadsheet-ui-session";
import {useUiStrings} from "./kit/ui-language";
import {Button, IconButton} from "./kit/Button";
import {Field} from "./kit/Field";
import {Select} from "./kit/inputs";
import {useCommitField, useCommitOnRelease} from "./kit/use-commit-field";
import {ChartNumberCommitField} from "./chart-editor-fields";

const CHART_LINE_DASH_STYLES: readonly ChartLineDashStyle[] = [
  "solid",
  "dash",
  "dot",
  "dashDot",
  "longDash",
];

const CHART_MARKER_SHAPES: readonly ChartMarkerShape[] = [
  "automatic",
  "circle",
  "square",
  "diamond",
  "triangle",
  "dash",
  "dot",
  "plus",
  "x",
  "star",
  "none",
];

export type RangeEditTarget =
  | { kind: "source" }
  | { kind: "category" }
  | { kind: "values"; seriesIndex: number | "new" }
  | { kind: "xValues"; seriesIndex: number }
  | { kind: "bubbleSizes"; seriesIndex: number }
  | { kind: "nameCell"; seriesIndex: number };

export interface RangeEdit {
  invalid: boolean;
  errorCode?: string;
  pickedSheetId: string | null;
  target: RangeEditTarget;
  text: string;
}

export interface ChartRangeFieldHandlers {
  onBlur: () => void;
  onChangeText: (text: string) => void;
  onEnter: () => void;
  onEscape: () => void;
  onFocus: () => void;
  pick: ReferencePickFieldOptions;
}

const PICK_TARGET_PREFIX = "chart:";
/** One pick target per chart field. Chart ranges may be on any sheet; the chart's sheet leaves them unqualified. */
export function chartPickRequest(objectId: string, chartSheetId: string, target: RangeEditTarget): WorkbookReferencePickRequest {
  return {targetId: `${PICK_TARGET_PREFIX}${objectId}:${target.kind}${"seriesIndex" in target ? `:${target.seriesIndex}` : ""}`,
    mode: "range", allowMultiple: target.kind !== "nameCell", sheetPolicy: "any", ownerSheetId: chartSheetId};
}
/** The chart field a pick target names, if it is one of this chart's. */
export function parseChartPickTargetId(objectId: string, targetId: string): RangeEditTarget | null {
  const prefix = `${PICK_TARGET_PREFIX}${objectId}:`;
  if (!targetId.startsWith(prefix)) return null;
  const [kind, position] = targetId.slice(prefix.length).split(":");
  if (kind === "source" || kind === "category") return position === undefined ? {kind} : null;
  if (kind === "values" && position === "new") return {kind, seriesIndex: "new"};
  const seriesIndex = Number(position);
  return (kind === "values" || kind === "xValues" || kind === "bubbleSizes" || kind === "nameCell") && Number.isSafeInteger(seriesIndex)
    ? {kind, seriesIndex} : null;
}

export function targetsEqual(a: RangeEditTarget, b: RangeEditTarget): boolean {
  if (a.kind !== b.kind) return false;
  if (a.kind === "values" && b.kind === "values") return a.seriesIndex === b.seriesIndex;
  if (a.kind === "xValues" && b.kind === "xValues") return a.seriesIndex === b.seriesIndex;
  if (a.kind === "bubbleSizes" && b.kind === "bubbleSizes") {
    return a.seriesIndex === b.seriesIndex;
  }
  if (a.kind === "nameCell" && b.kind === "nameCell") return a.seriesIndex === b.seriesIndex;
  return true;
}

export function ChartSeriesRow({
  cancelLabel,
  countMismatchHint,
  doneLabel,
  expanded,
  index,
  invalidRangeMessage,
  isFirst,
  isLast,
  pickingHint,
  rangeEditFor,
  rangeFieldHandlers,
  removable,
  series,
  viewModel,
  onAxisGroupChange,
  onChartTypeChange,
  onColorChange,
  onCommitName,
  onMove,
  onRememberCustomColor,
  onRemove,
  onResetName,
  onStyleChange,
  onStylePatch,
  onFieldStylePatch,
  onToggleExpanded,
}: {
  cancelLabel: string;
  countMismatchHint: string | null;
  doneLabel: string;
  expanded: boolean;
  index: number;
  invalidRangeMessage: string;
  isFirst: boolean;
  isLast: boolean;
  pickingHint: string;
  rangeEditFor: (target: RangeEditTarget) => RangeEdit | null;
  rangeFieldHandlers: (target: RangeEditTarget) => ChartRangeFieldHandlers;
  removable: boolean;
  series: WorkbookChartPanelReadModel["series"][number];
  viewModel: WorkbookChartPanelReadModel;
  onAxisGroupChange: (axisGroup: ChartAxisGroup) => void;
  onChartTypeChange: (chartType: ChartType | undefined) => void;
  onColorChange: (objectId: string, seriesIndex: number, color: string | undefined) => boolean | Promise<boolean>;
  /** Commits the series name text (empty restores the automatic name). */
  onCommitName: (text: string) => unknown;
  onMove: (direction: -1 | 1) => void;
  onRememberCustomColor: (color: string) => boolean | Promise<boolean>;
  onRemove: () => void;
  onResetName: () => void;
  onStylePatch?: (objectId: string, seriesIndex: number, patch: ChartSeriesStyle) => boolean | Promise<boolean>;
  /** Style patches from commit fields: failures throw so the field shows them inline. */
  onFieldStylePatch?: (objectId: string, seriesIndex: number, patch: ChartSeriesStyle) => boolean | Promise<boolean>;
  onStyleChange: (
    objectId: string,
    seriesIndex: number,
    style: ChartSeriesStyle | undefined,
  ) => boolean | Promise<boolean>;
  onToggleExpanded: () => void;
}) {
  const { t } = useUiStrings();
  const nameField = useCommitField({value: series.name, format: (name: string) => name, parse: (text: string) => ({ok: true as const, value: text}),
    commit: onCommitName, failureMessage: t("inspector.commitFailed")});
  const valuesTarget: RangeEditTarget = { kind: "values", seriesIndex: index };
  const xValuesTarget: RangeEditTarget = { kind: "xValues", seriesIndex: index };
  const bubbleSizesTarget: RangeEditTarget = { kind: "bubbleSizes", seriesIndex: index };
  const nameTarget: RangeEditTarget = { kind: "nameCell", seriesIndex: index };
  const nameEdit = rangeEditFor(nameTarget);
  const nameError = nameEdit?.invalid && nameEdit.errorCode === "wholeAxisUnsupported"
    ? t("referenceField.wholeAxisUnsupported") : nameField.error;
  const valuesEdit = rangeEditFor(valuesTarget);
  const xValuesEdit = rangeEditFor(xValuesTarget);
  const bubbleSizesEdit = rangeEditFor(bubbleSizesTarget);
  const namePick = useReferencePickField(rangeFieldHandlers(nameTarget).pick);
  const nameOverridden = Boolean(series.nameOverride) || series.nameSourceOverridden;
  const compatibleSeriesTypes = series.compatibleChartTypes;
  const seriesTypeEditable = compatibleSeriesTypes.some(
    (chartType) => chartType !== viewModel.chartType,
  );
  const axisGroupEditable = series.allowedAxisGroups.length > 1;
  const updateStyle = (style: ChartSeriesStyle | undefined) => {
    return onStyleChange(viewModel.objectId, series.index, style);
  };
  const updateFill = (fill: NonNullable<ChartSeriesStyle["fill"]>) => {
    return onStylePatch ? onStylePatch(viewModel.objectId, series.index, {fill}) : updateStyle({ ...series.style, fill: {...series.style?.fill, ...fill} });
  };
  const updateLine = (line: NonNullable<ChartSeriesStyle["line"]>) => {
    return onStylePatch ? onStylePatch(viewModel.objectId, series.index, {line}) : updateStyle({ ...series.style, line: {...series.style?.line, ...line} });
  };
  const updateMarker = (marker: NonNullable<ChartSeriesStyle["marker"]>) => {
    return onStylePatch ? onStylePatch(viewModel.objectId, series.index, {marker}) : updateStyle({ ...series.style, marker: {...series.style?.marker, ...marker, ...(marker.fill ? {fill: {...series.style?.marker?.fill, ...marker.fill}} : {}), ...(marker.line ? {line: {...series.style?.marker?.line, ...marker.line}} : {})} });
  };
  const fillColor = series.style?.fill?.color ?? series.color;
  const lineColor = series.style?.line?.color ?? series.color;
  const markerFillColor = series.style?.marker?.fill?.color ?? series.color;
  const markerLineColor = series.style?.marker?.line?.color ?? DEFAULT_CHART_MARKER_LINE_COLOR;
  const effectiveSeriesType = series.chartTypeOverride ?? viewModel.chartType;

  return (
    <div
      className="rounded-control border border-border bg-surface-muted"
      data-testid={`chart-editor-series-row-${index}`}
    >
      <div className="flex items-center gap-1 px-1.5 py-1">
        <button
          type="button"
          aria-expanded={expanded}
          aria-label={expanded
            ? t("chartEditor.collapseSeries", { series: series.name })
            : t("chartEditor.expandSeries", { series: series.name })}
          className="flex h-control min-w-0 flex-1 items-center gap-1.5 rounded-control px-1 text-left hover:bg-surface-hover"
          data-testid={`chart-editor-series-toggle-${index}`}
          onClick={onToggleExpanded}
        >
          <span className="shrink-0 text-fg-muted">
            {expanded ? <ChevronDownIcon /> : <ChevronRightIcon />}
          </span>
          <span
            className="h-3 w-3 shrink-0 rounded-xs"
            style={{ backgroundColor: series.color }}
          />
          <span className="truncate text-control font-medium text-fg" title={series.name}>
            {series.name}
          </span>
        </button>
        <ColorPicker
          title={t("chartEditor.seriesColor", { series: series.name })}
          menuLabel={t("chartEditor.seriesColorOptions", { series: series.name })}
          getSwatchAriaLabel={(color) => t("chartEditor.useSeriesColor", { color, series: series.name })}
          moreColorsInputLabel={t("chartEditor.seriesColorMoreColors", { series: series.name })}
          moreColorsLabel={t("toolbar.moreColors")}
          customColorsLabel={t("toolbar.customColors")}
          resetLabel={t("toolbar.reset")}
          moreColorsInputTestId={`chart-series-color-more-input-${series.index}`}
          color={series.color}
          defaultColor={series.color}
          customColors={[...viewModel.customColors]}
          placement="top"
          icon={<ChartSeriesColorIcon color={series.color} />}
          onChange={(color) => onColorChange(viewModel.objectId, series.index, color)}
          onRememberCustomColor={(color) => {
            return onRememberCustomColor(color);
          }}
        />
      </div>
      {expanded ? (
        <div className="flex flex-col gap-2.5 border-t border-border px-2 py-2">
          <div className="flex items-center justify-end gap-0.5">
            <ChartDataIconButton
              disabled={isFirst}
              label={t("chartEditor.moveSeriesUp", { series: series.name })}
              onClick={() => onMove(-1)}
              testId={`chart-editor-series-up-${index}`}
            >
              <MoveUpIcon />
            </ChartDataIconButton>
            <ChartDataIconButton
              disabled={isLast}
              label={t("chartEditor.moveSeriesDown", { series: series.name })}
              onClick={() => onMove(1)}
              testId={`chart-editor-series-down-${index}`}
            >
              <MoveDownIcon />
            </ChartDataIconButton>
            <ChartDataIconButton
              disabled={!removable}
              label={t("chartEditor.removeSeries", { series: series.name })}
              onClick={onRemove}
              testId={`chart-editor-series-remove-${index}`}
            >
              <DeleteIcon />
            </ChartDataIconButton>
          </div>
          <div className="flex flex-col gap-1">
            <div className="flex items-center justify-between gap-2">
              <span className="text-caption font-medium text-fg-secondary">
                {t("chartEditor.seriesNameLabel")}
              </span>
              {nameOverridden ? (
                <Button variant="ghost" size="sm" data-testid={`chart-editor-series-name-reset-${index}`}
                  onClick={() => {nameField.revert(); onResetName();}}>
                  {t("chartEditor.resetSeriesName")}
                </Button>
              ) : null}
            </div>
            <ReferenceField
              pick={namePick}
              inputRef={nameField.inputProps.ref}
              ariaLabel={t("chartEditor.seriesNameLabel")}
              cancelLabel={cancelLabel}
              doneLabel={doneLabel}
              errorMessage={nameError}
              errorTestId={`chart-editor-series-name-${index}-error`}
              invalid={Boolean(nameError)}
              inputTestId={`chart-editor-series-name-${index}`}
              pickLabel={t("chartEditor.pickSeriesNameCell", { series: series.name })}
              pickTestId={`chart-editor-series-name-pick-${index}`}
              size="sm"
              value={nameField.text}
              onBlur={nameField.inputProps.onBlur}
              onKeyDown={nameField.inputProps.onKeyDown}
              onValueChange={nameField.setText}
            />
            {series.nameMode === "cell" && series.nameRangeText ? (
              <span className="text-caption text-fg-muted">
                {namePick.picking
                  ? pickingHint
                  : t("chartEditor.linkedNameCell", { cell: series.nameRangeText })}
              </span>
            ) : namePick.picking ? (
              <span className="text-caption text-fg-muted">{pickingHint}</span>
            ) : null}
          </div>
          <div className="flex flex-col gap-1">
            <span className="text-caption font-medium text-fg-secondary">
              {t("chartEditor.seriesValues")}
            </span>
            <ChartRangeField
              ariaLabel={t("chartEditor.seriesValues")}
              cancelLabel={cancelLabel}
              errorMessage={valuesEdit?.invalid ? valuesEdit.errorCode === "wholeAxisUnsupported" ? t("referenceField.wholeAxisUnsupported") : invalidRangeMessage : null}
              hint={countMismatchHint}
              pickingHint={pickingHint}
              inputTestId={`chart-editor-series-values-${index}`}
              invalid={Boolean(valuesEdit?.invalid)}
              pickLabel={t("chartEditor.pickSeriesValues", { series: series.name })}
              pickTestId={`chart-editor-series-values-pick-${index}`}
              value={valuesEdit?.text ?? series.valuesRangeText}
              doneLabel={doneLabel}
              {...rangeFieldHandlers(valuesTarget)}
            />
          </div>
          <div className="grid grid-cols-2 gap-2">
            <Field label={t("chartEditor.seriesType")}>
              <Select
                data-testid={`chart-editor-series-type-${index}`}
                disabled={!seriesTypeEditable}
                value={seriesTypeEditable && series.chartTypeOverride
                  && compatibleSeriesTypes.includes(series.chartTypeOverride)
                  ? series.chartTypeOverride
                  : ""}
                onChange={(event) => onChartTypeChange(
                  event.target.value ? event.target.value as ChartType : undefined,
                )}
              >
                <option value="">{t("chartEditor.inheritChartType")}</option>
                {compatibleSeriesTypes.map((chartType) => (
                  <option key={chartType} value={chartType}>
                    {getChartTypeLabel(t, chartType)}
                  </option>
                ))}
              </Select>
            </Field>
            <Field label={t("chartEditor.axisGroup")}>
              <Select
                data-testid={`chart-editor-series-axis-${index}`}
                disabled={!axisGroupEditable}
                value={series.axisGroup}
                onChange={(event) => onAxisGroupChange(event.target.value as ChartAxisGroup)}
              >
                {series.allowedAxisGroups.includes("primary") ? (
                  <option value="primary">{t("chartEditor.primaryAxis")}</option>
                ) : null}
                {series.allowedAxisGroups.includes("secondary") ? (
                  <option value="secondary">{t("chartEditor.secondaryAxis")}</option>
                ) : null}
              </Select>
            </Field>
          </div>
          <div
            className="flex flex-col gap-2 rounded-control border border-border bg-surface p-2"
            data-testid={`chart-editor-series-style-${index}`}
          >
            <div className="flex items-center justify-between gap-2">
              <span className="text-caption font-semibold text-fg-secondary">
                {t("chartEditor.seriesStyle")}
              </span>
              {series.style ? (
                <Button variant="ghost" size="sm" data-testid={`chart-editor-series-style-reset-${index}`} onClick={() => updateStyle(undefined)}>
                  {t("chartEditor.resetSeriesStyle")}
                </Button>
              ) : null}
            </div>
            {/* One cell pattern: label above its control; cells top-align so an inline error grows only its own cell. */}
            <div className="grid grid-cols-2 items-start gap-x-2 gap-y-2.5">
              <ChartSeriesStyleColorField
                color={series.style?.fill?.color}
                customColors={[...viewModel.customColors]}
                defaultColor={series.color}
                effectiveColor={fillColor}
                label={t("chartEditor.fillColor")}
                moreColorsInputTestId={`chart-series-fill-color-more-input-${series.index}`}
                title={t("chartEditor.seriesFillColor", { series: series.name })}
                onChange={(color) => updateFill({ color })}
                onRememberCustomColor={onRememberCustomColor}
              />
              <ChartSeriesStyleSliderField
                label={t("chartEditor.fillTransparency")}
                max={100}
                min={0}
                testId={`chart-editor-series-fill-transparency-${index}`}
                value={Math.round((series.style?.fill?.transparency ?? 0) * 100)}
                onChange={(value) => updateFill({
                  transparency: value / 100,
                })}
              />
              <ChartSeriesStyleColorField
                color={series.style?.line?.color}
                customColors={[...viewModel.customColors]}
                defaultColor={series.color}
                effectiveColor={lineColor}
                label={t("chartEditor.lineColor")}
                moreColorsInputTestId={`chart-series-line-color-more-input-${series.index}`}
                title={t("chartEditor.seriesLineColor", { series: series.name })}
                onChange={(color) => updateLine({ color })}
                onRememberCustomColor={onRememberCustomColor}
              />
              <ChartSeriesStyleNumberField
                label={t("chartEditor.lineWidth")}
                max={12}
                min={0.5}
                step={0.5}
                testId={`chart-editor-series-line-width-${index}`}
                value={series.style?.line?.width ?? 1.5}
                onChange={(width) => onFieldStylePatch ? onFieldStylePatch(viewModel.objectId, series.index, {line: {width}}) : updateLine({ width })}
              />
              <Field label={t("chartEditor.lineDash")}>
                <Select
                  data-testid={`chart-editor-series-line-dash-${index}`}
                  value={series.style?.line?.dash ?? "solid"}
                  onChange={(event) => updateLine({
                    dash: event.target.value as ChartLineDashStyle,
                  })}
                >
                  {CHART_LINE_DASH_STYLES.map((dash) => (
                    <option key={dash} value={dash}>
                      {getChartLineDashLabel(t, dash)}
                    </option>
                  ))}
                </Select>
              </Field>
              <ChartSeriesStyleSliderField
                label={t("chartEditor.lineTransparency")}
                max={100}
                min={0}
                testId={`chart-editor-series-line-transparency-${index}`}
                value={Math.round((series.style?.line?.transparency ?? 0) * 100)}
                onChange={(value) => updateLine({
                  transparency: value / 100,
                })}
              />
              <Field label={t("chartEditor.markerShape")}>
                <Select
                  data-testid={`chart-editor-series-marker-shape-${index}`}
                  value={series.style?.marker?.shape ?? "automatic"}
                  onChange={(event) => updateMarker({
                    shape: event.target.value as ChartMarkerShape,
                  })}
                >
                  {CHART_MARKER_SHAPES.map((shape) => (
                    <option key={shape} value={shape}>
                      {getChartMarkerShapeLabel(t, shape)}
                    </option>
                  ))}
                </Select>
              </Field>
              <ChartSeriesStyleNumberField
                label={t("chartEditor.markerSize")}
                max={32}
                min={2}
                testId={`chart-editor-series-marker-size-${index}`}
                value={series.style?.marker?.size ?? 8}
                onChange={(size) => onFieldStylePatch ? onFieldStylePatch(viewModel.objectId, series.index, {marker: {size}}) : updateMarker({ size })}
              />
              <ChartSeriesStyleColorField
                color={series.style?.marker?.fill?.color}
                customColors={[...viewModel.customColors]}
                defaultColor={series.color}
                effectiveColor={markerFillColor}
                label={t("chartEditor.markerFillColor")}
                moreColorsInputTestId={`chart-series-marker-fill-color-more-input-${series.index}`}
                title={t("chartEditor.seriesMarkerFillColor", { series: series.name })}
                onChange={(color) => updateMarker({
                  fill: { color },
                })}
                onRememberCustomColor={onRememberCustomColor}
              />
              <ChartSeriesStyleColorField
                color={series.style?.marker?.line?.color}
                customColors={[...viewModel.customColors]}
                defaultColor={DEFAULT_CHART_MARKER_LINE_COLOR}
                effectiveColor={markerLineColor}
                label={t("chartEditor.markerLineColor")}
                moreColorsInputTestId={`chart-series-marker-line-color-more-input-${series.index}`}
                title={t("chartEditor.seriesMarkerLineColor", { series: series.name })}
                onChange={(color) => updateMarker({
                  line: { color },
                })}
                onRememberCustomColor={onRememberCustomColor}
              />
            </div>
          </div>
          <div className="flex flex-col gap-1">
            <span className="text-caption font-medium text-fg-secondary">
              {t("chartEditor.seriesXValues")}
            </span>
            <ChartRangeField
              ariaLabel={t("chartEditor.seriesXValues")}
              cancelLabel={cancelLabel}
              errorMessage={xValuesEdit?.invalid ? xValuesEdit.errorCode === "wholeAxisUnsupported" ? t("referenceField.wholeAxisUnsupported") : invalidRangeMessage : null}
              pickingHint={pickingHint}
              inputTestId={`chart-editor-series-x-values-${index}`}
              invalid={Boolean(xValuesEdit?.invalid)}
              pickLabel={t("chartEditor.pickSeriesXValues", { series: series.name })}
              pickTestId={`chart-editor-series-x-values-pick-${index}`}
              placeholder={t("chartEditor.optionalRange")}
              value={xValuesEdit?.text ?? series.xValuesRangeText}
              doneLabel={doneLabel}
              {...rangeFieldHandlers(xValuesTarget)}
            />
          </div>
          {effectiveSeriesType === "bubble" ? (
            <div className="flex flex-col gap-1">
              <span className="text-caption font-medium text-fg-secondary">
                {t("chartEditor.bubbleSizes")}
              </span>
              <ChartRangeField
                ariaLabel={t("chartEditor.bubbleSizes")}
                cancelLabel={cancelLabel}
                errorMessage={bubbleSizesEdit?.invalid ? bubbleSizesEdit.errorCode === "wholeAxisUnsupported" ? t("referenceField.wholeAxisUnsupported") : invalidRangeMessage : null}
                pickingHint={pickingHint}
                inputTestId={`chart-editor-series-bubble-sizes-${index}`}
                invalid={Boolean(bubbleSizesEdit?.invalid)}
                pickLabel={t("chartEditor.pickBubbleSizes", { series: series.name })}
                pickTestId={`chart-editor-series-bubble-sizes-pick-${index}`}
                placeholder={t("chartEditor.optionalRange")}
                value={bubbleSizesEdit?.text ?? series.bubbleSizeRangeText}
                doneLabel={doneLabel}
                {...rangeFieldHandlers(bubbleSizesTarget)}
              />
            </div>
          ) : null}
        </div>
      ) : null}
    </div>
  );
}

function ChartSeriesStyleColorField({
  color,
  customColors,
  defaultColor,
  effectiveColor,
  label,
  moreColorsInputTestId,
  title,
  onChange,
  onRememberCustomColor,
}: {
  color: string | undefined;
  customColors: string[];
  defaultColor: string;
  effectiveColor: string;
  label: string;
  moreColorsInputTestId: string;
  title: string;
  onChange: (color: string | undefined) => void;
  onRememberCustomColor: (color: string) => boolean | Promise<boolean>;
}) {
  const { t } = useUiStrings();
  return (
    <div className="flex min-w-0 flex-col items-start gap-1">
      <span className="min-w-0 truncate text-control font-medium text-fg-secondary">
        {label}
      </span>
      <ColorPicker
        title={title}
        menuLabel={t("chartEditor.styleColorOptions", { label })}
        getSwatchAriaLabel={(nextColor) =>
          t("chartEditor.useStyleColor", { color: nextColor, label })}
        moreColorsInputLabel={t("chartEditor.styleColorMoreColors", { label })}
        moreColorsLabel={t("toolbar.moreColors")}
        customColorsLabel={t("toolbar.customColors")}
        resetLabel={t("toolbar.reset")}
        moreColorsInputTestId={moreColorsInputTestId}
        color={color}
        defaultColor={defaultColor}
        customColors={customColors}
        placement="top"
        icon={<ChartSeriesColorIcon color={effectiveColor} />}
        onChange={onChange}
        onRememberCustomColor={(nextColor) => {
          return onRememberCustomColor(nextColor);
        }}
      />
    </div>
  );
}

function ChartSeriesStyleNumberField({
  label,
  max,
  min,
  testId,
  value,
  onChange,
}: {
  label: string;
  max: number;
  min: number;
  step?: number;
  testId: string;
  value: number;
  onChange: (value: number) => unknown;
}) {
  return <ChartNumberCommitField label={label} max={max} min={min} required testId={testId} value={value}
    onCommit={(next) => next === undefined ? false : onChange(next)} />;
}

/** A percentage slider: dragging previews locally and commits once on release (one history entry per gesture). */
function ChartSeriesStyleSliderField({
  label,
  max,
  min,
  step = 1,
  testId,
  value,
  onChange,
}: {
  label: string;
  max: number;
  min: number;
  step?: number;
  testId: string;
  value: number;
  onChange: (value: number) => unknown;
}) {
  const gesture = useCommitOnRelease({value, commit: onChange});
  return (
    <label className="flex min-w-0 flex-col gap-1">
      <span className="text-control font-medium text-fg-secondary">{label}</span>
      <span className="flex min-w-0 items-center gap-2">
        <input
          type="range"
          aria-valuetext={`${gesture.value}%`}
          className="h-control min-w-0 flex-1 cursor-pointer accent-accent"
          data-testid={testId}
          max={max}
          min={min}
          step={step}
          value={gesture.value}
          onChange={(event) => {
            const parsed = Number(event.target.value);
            if (!Number.isFinite(parsed)) return;
            gesture.change(Math.min(max, Math.max(min, parsed)));
          }}
          onPointerUp={gesture.release}
          onKeyUp={gesture.release}
          onBlur={gesture.release}
        />
        <output
          className="w-8 shrink-0 text-right text-caption tabular-nums text-fg-muted"
          data-testid={`${testId}-value`}
        >
          {gesture.value}%
        </output>
      </span>
    </label>
  );
}

export function ChartRangeField({
  ariaLabel,
  cancelLabel,
  doneLabel,
  errorMessage,
  hint,
  inputTestId,
  invalid,
  pickLabel,
  pickTestId,
  pickingHint,
  placeholder,
  value,
  onBlur,
  onChangeText,
  onEnter,
  onEscape,
  onFocus,
  pick: pickOptions,
}: ChartRangeFieldHandlers & {
  ariaLabel: string;
  cancelLabel: string;
  doneLabel: string;
  errorMessage: string | null;
  hint?: string | null;
  inputTestId: string;
  invalid: boolean;
  pickLabel: string;
  pickTestId: string;
  pickingHint: string;
  placeholder?: string;
  value: string;
}) {
  const pick = useReferencePickField(pickOptions);
  return (
    <ReferenceField
      pick={pick}
      ariaLabel={ariaLabel}
      cancelLabel={cancelLabel}
      doneLabel={doneLabel}
      errorMessage={errorMessage}
      errorTestId={`${inputTestId}-error`}
      hint={pick.picking ? pickingHint : hint}
      inputTestId={inputTestId}
      invalid={invalid}
      pickLabel={pickLabel}
      pickTestId={pickTestId}
      placeholder={placeholder}
      size="sm"
      value={value}
      onBlur={onBlur}
      onFocus={onFocus}
      onKeyDown={(event: ReactKeyboardEvent<HTMLInputElement>) => {
        if (event.key === "Enter") {
          event.preventDefault();
          onEnter();
        } else if (event.key === "Escape") {
          event.preventDefault();
          onEscape();
        }
      }}
      onValueChange={onChangeText}
    />
  );
}

export function ChartSeriesColorIcon({ color }: { color: string }) {
  return (
    <span
      className="h-3.5 w-3.5 rounded-control border border-surface ring-1 ring-fg/20"
      style={{ backgroundColor: color }}
    />
  );
}

export function ChartDataIconButton({
  children,
  disabled,
  label,
  onClick,
  testId,
}: {
  children: ReactNode;
  disabled: boolean;
  label: string;
  onClick: () => void;
  testId: string;
}) {
  return <IconButton label={label} data-testid={testId} disabled={disabled} onClick={onClick}>{children}</IconButton>;
}


export function getChartTypeLabel(
  t: ReturnType<typeof useUiStrings>["t"],
  chartType: ChartType,
): string {
  switch (chartType) {
    case "bar":
      return t("chartEditor.chartType.bar");
    case "line":
      return t("chartEditor.chartType.line");
    case "column":
      return t("chartEditor.chartType.column");
    case "area":
      return t("chartEditor.chartType.area");
    case "doughnut":
      return t("chartEditor.chartType.doughnut");
    case "pie":
      return t("chartEditor.chartType.pie");
    case "scatter":
      return t("chartEditor.chartType.scatter");
    case "bubble":
      return t("chartEditor.chartType.bubble");
  }
}

function getChartLineDashLabel(
  t: ReturnType<typeof useUiStrings>["t"],
  dash: ChartLineDashStyle,
): string {
  switch (dash) {
    case "solid":
      return t("chartEditor.lineDash.solid");
    case "dash":
      return t("chartEditor.lineDash.dash");
    case "dot":
      return t("chartEditor.lineDash.dot");
    case "dashDot":
      return t("chartEditor.lineDash.dashDot");
    case "longDash":
      return t("chartEditor.lineDash.longDash");
  }
}

function getChartMarkerShapeLabel(
  t: ReturnType<typeof useUiStrings>["t"],
  shape: ChartMarkerShape,
): string {
  switch (shape) {
    case "automatic":
      return t("chartEditor.markerShape.automatic");
    case "circle":
      return t("chartEditor.markerShape.circle");
    case "dash":
      return t("chartEditor.markerShape.dash");
    case "diamond":
      return t("chartEditor.markerShape.diamond");
    case "dot":
      return t("chartEditor.markerShape.dot");
    case "none":
      return t("chartEditor.markerShape.none");
    case "plus":
      return t("chartEditor.markerShape.plus");
    case "square":
      return t("chartEditor.markerShape.square");
    case "star":
      return t("chartEditor.markerShape.star");
    case "triangle":
      return t("chartEditor.markerShape.triangle");
    case "x":
      return t("chartEditor.markerShape.x");
  }
}
