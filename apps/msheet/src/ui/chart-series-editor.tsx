import type {
  FocusEvent,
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
import { ColorPickerButton } from "./ColorPickerButton";
import {
  ChevronDownIcon,
  ChevronRightIcon,
  DeleteIcon,
  MoveDownIcon,
  MoveUpIcon,
} from "./icons";
import { ReferenceSelector } from "./ReferenceSelector";
import {useChartEditorUiStrings} from "./chart-editor-ui-language";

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
  pickedSheetId: string | null;
  picking: boolean;
  target: RangeEditTarget;
  text: string;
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
  nameText,
  pickingHint,
  rangeEdit,
  rangeFieldHandlers,
  removable,
  series,
  viewModel,
  onAxisGroupChange,
  onChartTypeChange,
  onColorChange,
  onCommitName,
  onEscapeName,
  onMove,
  onNameChange,
  onRememberCustomColor,
  onRemove,
  onResetName,
  onStyleChange,
  onStylePatch,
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
  nameText: string;
  pickingHint: string;
  rangeEdit: RangeEdit | null;
  rangeFieldHandlers: (target: RangeEditTarget) => {
    onBlur: () => void;
    onChangeText: (text: string) => void;
    onEnter: () => void;
    onEscape: () => void;
    onFocus: () => void;
    onPickToggle: () => void;
  };
  removable: boolean;
  series: WorkbookChartPanelReadModel["series"][number];
  viewModel: WorkbookChartPanelReadModel;
  onAxisGroupChange: (axisGroup: ChartAxisGroup) => void;
  onChartTypeChange: (chartType: ChartType | undefined) => void;
  onColorChange: (objectId: string, seriesIndex: number, color: string | undefined) => boolean | Promise<boolean>;
  onCommitName: (text: string) => void;
  onEscapeName: () => void;
  onMove: (direction: -1 | 1) => void;
  onNameChange: (text: string) => void;
  onRememberCustomColor: (color: string) => boolean | Promise<boolean>;
  onRemove: () => void;
  onResetName: () => void;
  onStylePatch?: (objectId: string, seriesIndex: number, patch: ChartSeriesStyle) => boolean | Promise<boolean>;
  onStyleChange: (
    objectId: string,
    seriesIndex: number,
    style: ChartSeriesStyle | undefined,
  ) => boolean | Promise<boolean>;
  onToggleExpanded: () => void;
}) {
  const { t } = useChartEditorUiStrings();
  const valuesTarget: RangeEditTarget = { kind: "values", seriesIndex: index };
  const xValuesTarget: RangeEditTarget = { kind: "xValues", seriesIndex: index };
  const bubbleSizesTarget: RangeEditTarget = { kind: "bubbleSizes", seriesIndex: index };
  const nameTarget: RangeEditTarget = { kind: "nameCell", seriesIndex: index };
  const valuesEdit = rangeEdit && targetsEqual(rangeEdit.target, valuesTarget) ? rangeEdit : null;
  const xValuesEdit = rangeEdit && targetsEqual(rangeEdit.target, xValuesTarget) ? rangeEdit : null;
  const bubbleSizesEdit = rangeEdit && targetsEqual(rangeEdit.target, bubbleSizesTarget)
    ? rangeEdit
    : null;
  const nameCellEdit = rangeEdit && targetsEqual(rangeEdit.target, nameTarget) ? rangeEdit : null;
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
  const markerLineColor = series.style?.marker?.line?.color ?? "#ffffff";
  const effectiveSeriesType = series.chartTypeOverride ?? viewModel.chartType;

  return (
    <div
      className="rounded-md border border-gray-200 bg-gray-50"
      data-testid={`chart-editor-series-row-${index}`}
    >
      <div className="flex items-center gap-1 px-1.5 py-1">
        <button
          type="button"
          aria-expanded={expanded}
          aria-label={expanded
            ? t("chartEditor.collapseSeries", { series: series.name })
            : t("chartEditor.expandSeries", { series: series.name })}
          className="flex h-7 min-w-0 flex-1 items-center gap-1.5 rounded-md px-1 text-left hover:bg-gray-100"
          data-testid={`chart-editor-series-toggle-${index}`}
          onClick={onToggleExpanded}
        >
          <span className="shrink-0 text-gray-500">
            {expanded ? <ChevronDownIcon /> : <ChevronRightIcon />}
          </span>
          <span
            className="h-3 w-3 shrink-0 rounded-[3px]"
            style={{ backgroundColor: series.color }}
          />
          <span className="truncate text-[12px] font-medium text-gray-800" title={series.name}>
            {series.name}
          </span>
        </button>
        <ColorPickerButton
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
        <div className="flex flex-col gap-2.5 border-t border-gray-200 px-2 py-2">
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
              <span className="text-[11px] font-medium text-gray-600">
                {t("chartEditor.seriesNameLabel")}
              </span>
              {nameOverridden ? (
                <button
                  type="button"
                  className="shrink-0 text-[11px] font-medium text-blue-700 hover:underline"
                  data-testid={`chart-editor-series-name-reset-${index}`}
                  onClick={onResetName}
                >
                  {t("chartEditor.resetSeriesName")}
                </button>
              ) : null}
            </div>
            <ReferenceSelector
              ariaLabel={t("chartEditor.seriesNameLabel")}
              cancelLabel={cancelLabel}
              doneLabel={doneLabel}
              inputTestId={`chart-editor-series-name-${index}`}
              pickLabel={t("chartEditor.pickSeriesNameCell", { series: series.name })}
              pickTestId={`chart-editor-series-name-pick-${index}`}
              picking={Boolean(nameCellEdit?.picking)}
              size="sm"
              tone="blue"
              value={nameText}
              onCancelPicking={rangeFieldHandlers(nameTarget).onEscape}
              onBlur={(event: FocusEvent<HTMLInputElement>) => onCommitName(event.target.value)}
              onKeyDown={(event: ReactKeyboardEvent<HTMLInputElement>) => {
                if (event.key === "Enter") {
                  event.preventDefault();
                  onCommitName(event.currentTarget.value);
                } else if (event.key === "Escape") {
                  event.preventDefault();
                  onEscapeName();
                }
              }}
              onPick={rangeFieldHandlers(nameTarget).onPickToggle}
              onValueChange={onNameChange}
            />
            {series.nameMode === "cell" && series.nameRangeText ? (
              <span className="text-[11px] text-gray-500">
                {nameCellEdit?.picking
                  ? pickingHint
                  : t("chartEditor.linkedNameCell", { cell: series.nameRangeText })}
              </span>
            ) : nameCellEdit?.picking ? (
              <span className="text-[11px] text-gray-500">{pickingHint}</span>
            ) : null}
          </div>
          <div className="flex flex-col gap-1">
            <span className="text-[11px] font-medium text-gray-600">
              {t("chartEditor.seriesValues")}
            </span>
            <ChartRangeField
              ariaLabel={t("chartEditor.seriesValues")}
              cancelLabel={cancelLabel}
              errorMessage={valuesEdit?.invalid ? invalidRangeMessage : null}
              hint={valuesEdit?.picking ? pickingHint : countMismatchHint}
              inputTestId={`chart-editor-series-values-${index}`}
              invalid={Boolean(valuesEdit?.invalid)}
              pickLabel={t("chartEditor.pickSeriesValues", { series: series.name })}
              pickTestId={`chart-editor-series-values-pick-${index}`}
              picking={Boolean(valuesEdit?.picking)}
              value={valuesEdit?.text ?? series.valuesRangeText}
              doneLabel={doneLabel}
              {...rangeFieldHandlers(valuesTarget)}
            />
          </div>
          <div className="grid grid-cols-2 gap-2">
            <label className="flex min-w-0 flex-col gap-1">
              <span className="text-[11px] font-medium text-gray-600">
                {t("chartEditor.seriesType")}
              </span>
              <select
                className="h-8 min-w-0 rounded-md border border-gray-300 bg-white px-1.5 text-[11px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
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
              </select>
            </label>
            <label className="flex min-w-0 flex-col gap-1">
              <span className="text-[11px] font-medium text-gray-600">
                {t("chartEditor.axisGroup")}
              </span>
              <select
                className="h-8 min-w-0 rounded-md border border-gray-300 bg-white px-1.5 text-[11px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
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
              </select>
            </label>
          </div>
          <div
            className="flex flex-col gap-2 rounded-md border border-gray-200 bg-white p-2"
            data-testid={`chart-editor-series-style-${index}`}
          >
            <div className="flex items-center justify-between gap-2">
              <span className="text-[11px] font-semibold text-gray-700">
                {t("chartEditor.seriesStyle")}
              </span>
              {series.style ? (
                <button
                  type="button"
                  className="text-[11px] font-medium text-blue-700 hover:underline"
                  data-testid={`chart-editor-series-style-reset-${index}`}
                  onClick={() => updateStyle(undefined)}
                >
                  {t("chartEditor.resetSeriesStyle")}
                </button>
              ) : null}
            </div>
            <div className="grid grid-cols-2 gap-2">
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
                onChange={(width) => updateLine({ width })}
              />
              <label className="flex min-w-0 flex-col gap-1">
                <span className="text-[10px] font-medium text-gray-600">
                  {t("chartEditor.lineDash")}
                </span>
                <select
                  className="h-7 min-w-0 rounded border border-gray-300 bg-white px-1.5 text-[11px]"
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
                </select>
              </label>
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
              <label className="flex min-w-0 flex-col gap-1">
                <span className="text-[10px] font-medium text-gray-600">
                  {t("chartEditor.markerShape")}
                </span>
                <select
                  className="h-7 min-w-0 rounded border border-gray-300 bg-white px-1.5 text-[11px]"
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
                </select>
              </label>
              <ChartSeriesStyleNumberField
                label={t("chartEditor.markerSize")}
                max={32}
                min={2}
                testId={`chart-editor-series-marker-size-${index}`}
                value={series.style?.marker?.size ?? 8}
                onChange={(size) => updateMarker({ size })}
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
                defaultColor="#ffffff"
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
            <span className="text-[11px] font-medium text-gray-600">
              {t("chartEditor.seriesXValues")}
            </span>
            <ChartRangeField
              ariaLabel={t("chartEditor.seriesXValues")}
              cancelLabel={cancelLabel}
              errorMessage={xValuesEdit?.invalid ? invalidRangeMessage : null}
              hint={xValuesEdit?.picking ? pickingHint : null}
              inputTestId={`chart-editor-series-x-values-${index}`}
              invalid={Boolean(xValuesEdit?.invalid)}
              pickLabel={t("chartEditor.pickSeriesXValues", { series: series.name })}
              pickTestId={`chart-editor-series-x-values-pick-${index}`}
              picking={Boolean(xValuesEdit?.picking)}
              placeholder={t("chartEditor.optionalRange")}
              value={xValuesEdit?.text ?? series.xValuesRangeText}
              doneLabel={doneLabel}
              {...rangeFieldHandlers(xValuesTarget)}
            />
          </div>
          {effectiveSeriesType === "bubble" ? (
            <div className="flex flex-col gap-1">
              <span className="text-[11px] font-medium text-gray-600">
                {t("chartEditor.bubbleSizes")}
              </span>
              <ChartRangeField
                ariaLabel={t("chartEditor.bubbleSizes")}
                cancelLabel={cancelLabel}
                errorMessage={bubbleSizesEdit?.invalid ? invalidRangeMessage : null}
                hint={bubbleSizesEdit?.picking ? pickingHint : null}
                inputTestId={`chart-editor-series-bubble-sizes-${index}`}
                invalid={Boolean(bubbleSizesEdit?.invalid)}
                pickLabel={t("chartEditor.pickBubbleSizes", { series: series.name })}
                pickTestId={`chart-editor-series-bubble-sizes-pick-${index}`}
                picking={Boolean(bubbleSizesEdit?.picking)}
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
  const { t } = useChartEditorUiStrings();
  return (
    <div className="flex min-w-0 items-center justify-between gap-1">
      <span className="min-w-0 truncate text-[10px] font-medium text-gray-600">
        {label}
      </span>
      <ColorPickerButton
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
  step = 1,
  suffix,
  testId,
  value,
  onChange,
}: {
  label: string;
  max: number;
  min: number;
  step?: number;
  suffix?: string;
  testId: string;
  value: number;
  onChange: (value: number) => void;
}) {
  return (
    <label className="flex min-w-0 flex-col gap-1">
      <span className="text-[10px] font-medium text-gray-600">{label}</span>
      <div className="flex items-center gap-1">
        <input
          type="number"
          className="h-7 min-w-0 flex-1 rounded border border-gray-300 bg-white px-1.5 text-[11px]"
          data-testid={testId}
          max={max}
          min={min}
          step={step}
          value={value}
          onChange={(event) => {
            const parsed = Number(event.target.value);
            if (!Number.isFinite(parsed)) return;
            onChange(Math.min(max, Math.max(min, parsed)));
          }}
        />
        {suffix ? <span className="text-[10px] text-gray-500">{suffix}</span> : null}
      </div>
    </label>
  );
}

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
  onChange: (value: number) => void;
}) {
  return (
    <label className="flex min-w-0 flex-col gap-1">
      <span className="text-[10px] font-medium text-gray-600">{label}</span>
      <span className="flex min-w-0 items-center gap-2">
        <input
          type="range"
          aria-valuetext={`${value}%`}
          className="h-7 min-w-0 flex-1 cursor-pointer accent-blue-600"
          data-testid={testId}
          max={max}
          min={min}
          step={step}
          value={value}
          onChange={(event) => {
            const parsed = Number(event.target.value);
            if (!Number.isFinite(parsed)) return;
            onChange(Math.min(max, Math.max(min, parsed)));
          }}
        />
        <output
          className="w-8 shrink-0 text-right text-[10px] tabular-nums text-gray-500"
          data-testid={`${testId}-value`}
        >
          {value}%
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
  picking,
  placeholder,
  value,
  onBlur,
  onChangeText,
  onEnter,
  onEscape,
  onFocus,
  onPickToggle,
}: {
  ariaLabel: string;
  cancelLabel: string;
  doneLabel: string;
  errorMessage: string | null;
  hint?: string | null;
  inputTestId: string;
  invalid: boolean;
  pickLabel: string;
  pickTestId: string;
  picking: boolean;
  placeholder?: string;
  value: string;
  onBlur: () => void;
  onChangeText: (text: string) => void;
  onEnter: () => void;
  onEscape: () => void;
  onFocus: () => void;
  onPickToggle: () => void;
}) {
  return (
    <ReferenceSelector
      ariaLabel={ariaLabel}
      cancelLabel={cancelLabel}
      doneLabel={doneLabel}
      errorMessage={errorMessage}
      errorTestId={`${inputTestId}-error`}
      hint={hint}
      inputTestId={inputTestId}
      invalid={invalid}
      pickLabel={pickLabel}
      pickTestId={pickTestId}
      picking={picking}
      placeholder={placeholder}
      size="sm"
      tone="blue"
      value={value}
      onCancelPicking={onEscape}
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
      onPick={onPickToggle}
      onValueChange={onChangeText}
    />
  );
}

export function ChartSeriesColorIcon({ color }: { color: string }) {
  return (
    <span
      className="h-3.5 w-3.5 rounded-[4px] border border-white shadow-[0_0_0_1px_rgba(15,23,42,0.18)]"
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
  return (
    <button
      type="button"
      aria-label={label}
      title={label}
      className="flex h-7 w-7 items-center justify-center rounded-md text-gray-600 hover:bg-gray-200 disabled:cursor-not-allowed disabled:text-gray-300 disabled:hover:bg-transparent"
      data-testid={testId}
      disabled={disabled}
      onClick={onClick}
    >
      {children}
    </button>
  );
}


export function getChartTypeLabel(
  t: ReturnType<typeof useChartEditorUiStrings>["t"],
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
  t: ReturnType<typeof useChartEditorUiStrings>["t"],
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
  t: ReturnType<typeof useChartEditorUiStrings>["t"],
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
