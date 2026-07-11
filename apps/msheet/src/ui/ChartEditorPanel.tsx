import {
  useEffect,
  useRef,
  useState,
} from "react";
import type {
  KeyboardEvent,
  MouseEvent,
  PointerEvent,
} from "react";
import type {
  ChartType,
  ChartSourceOrientation,
  SelectionRange,
  SpreadsheetChartEditorReadModel,
  SpreadsheetChartEditorSeriesReadModel,
} from "./spreadsheet-ui-session";
import { ColorPickerButton } from "./ColorPickerButton";
import { useChartEditorModel } from "./use-chart-editor-model";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings } from "./ui-i18n";

const ORIENTATION_OPTIONS: readonly ChartSourceOrientation[] = ["columns", "rows"];
const SOURCE_DIALOG_MARGIN = 8;

interface SourceDialogPosition {
  left: number;
  top: number;
}

interface SourceDialogDragState {
  height: number;
  offsetX: number;
  offsetY: number;
  pointerId: number;
  width: number;
}

function getOrientationButtonClass(active: boolean): string {
  return `h-8 flex-1 border px-2 text-[12px] font-medium outline-none transition-colors ${
    active
      ? "border-blue-600 bg-blue-50 text-blue-700"
      : "border-gray-300 bg-white text-gray-700 hover:bg-gray-50"
  } first:rounded-l-md last:rounded-r-md disabled:cursor-not-allowed disabled:bg-gray-100 disabled:text-gray-400`;
}

export function ChartEditorPanel() {
  const { t } = useUiStrings();
  const { actions, selection, viewModel } = useChartEditorModel();
  const returnFocusToGrid = useGridFocusReturn();
  const [lastViewModel, setLastViewModel] =
    useState<SpreadsheetChartEditorReadModel | null>(null);
  const [titleDraft, setTitleDraft] = useState("");
  const [sourceDraft, setSourceDraft] = useState("");
  const [sourcePickerOpen, setSourcePickerOpen] = useState(false);
  const [sourceInvalid, setSourceInvalid] = useState(false);
  const [rangePicking, setRangePicking] = useState(false);
  const [sourceDialogPosition, setSourceDialogPosition] =
    useState<SourceDialogPosition | null>(null);
  const sourceDialogDragRef = useRef<SourceDialogDragState | null>(null);
  const sourceDialogRef = useRef<HTMLElement | null>(null);
  const selectionBaselineRef = useRef<string | null>(null);
  const activeViewModel = viewModel ?? (sourcePickerOpen ? lastViewModel : null);

  useEffect(() => {
    if (!viewModel) return;
    setLastViewModel(viewModel);
    setTitleDraft(viewModel.title);
    if (!sourcePickerOpen) {
      setSourceDraft(viewModel.sourceRangeText);
      setSourceInvalid(false);
    }
  }, [
    sourcePickerOpen,
    viewModel,
  ]);

  useEffect(() => {
    if (!activeViewModel?.sourceSheetId) {
      actions.clearSourceHighlight();
      return undefined;
    }

    const draftRange = actions.parseSourceRangeText(sourceDraft);
    const highlightRange = sourcePickerOpen
      ? draftRange
      : activeViewModel.sourceRange;
    const lineStyle = sourcePickerOpen
      ? "dashed"
      : "solid";
    actions.setSourceHighlight(
      activeViewModel.sourceSheetId,
      highlightRange,
      lineStyle,
      sourcePickerOpen,
    );
    return () => {
      actions.clearSourceHighlight();
    };
  }, [
    actions,
    activeViewModel?.sourceRange,
    activeViewModel?.sourceSheetId,
    sourcePickerOpen,
    sourceDraft,
  ]);

  useEffect(() => {
    if (!sourcePickerOpen || !activeViewModel) return;
    if (selection.activeSheetId !== activeViewModel.activeSheetId) return;
    if (selection.selectionRanges.length !== 1) return;

    const selectionKey = getSelectionSnapshotKey(selection.activeSheetId, selection.selectionRanges);
    if (selectionBaselineRef.current === selectionKey) return;
    selectionBaselineRef.current = selectionKey;

    const range = selection.selectionRanges[0];
    if (!range) return;

    setRangePicking(true);
    setSourceDraft(actions.formatSourceRange(range));
    setSourceInvalid(false);
  }, [
    actions,
    activeViewModel?.activeSheetId,
    selection,
    sourcePickerOpen,
  ]);

  if (!activeViewModel) return null;

  const commitTitle = () => {
    if (titleDraft !== activeViewModel.title) {
      actions.setTitle(activeViewModel.objectId, titleDraft);
    }
  };
  const finishSourcePicker = () => {
    selectionBaselineRef.current = null;
    setRangePicking(false);
    setSourcePickerOpen(false);
    setSourceInvalid(false);
  };
  const saveSourceRange = () => {
    const range = actions.parseSourceRangeText(sourceDraft);
    if (!range) {
      setSourceInvalid(true);
      return false;
    }

    const applied = actions.setSourceRange(activeViewModel.objectId, range);
    if (applied) {
      actions.selectObject(activeViewModel.objectId);
      setSourceDraft(actions.formatSourceRange(range));
      finishSourcePicker();
    }
    return applied;
  };
  const cancelSourceRange = () => {
    actions.selectObject(activeViewModel.objectId);
    setSourceDraft(activeViewModel.sourceRangeText);
    finishSourcePicker();
  };
  const closePanel = (event: MouseEvent<HTMLButtonElement>) => {
    actions.clearSourceHighlight();
    actions.close();
    returnFocusToGrid(event.currentTarget);
  };
  const handleTitleKeyDown = (event: KeyboardEvent<HTMLInputElement>) => {
    if (event.key !== "Enter") return;
    event.preventDefault();
    commitTitle();
  };
  const handleSourceRangeKeyDown = (event: KeyboardEvent<HTMLInputElement>) => {
    if (event.key === "Enter") {
      event.preventDefault();
      if (saveSourceRange()) {
        event.currentTarget.blur();
      }
      return;
    }

    if (event.key === "Escape") {
      event.preventDefault();
      cancelSourceRange();
    }
  };
  const sourceRangeInputClass = `h-8 rounded-md border px-2 text-[13px] text-gray-900 outline-none focus:ring-2 ${
    sourceInvalid
      ? "border-red-400 focus:border-red-500 focus:ring-red-100"
      : sourcePickerOpen || rangePicking
        ? "border-blue-500 focus:border-blue-600 focus:ring-blue-600/20"
        : "border-gray-300 focus:border-blue-600 focus:ring-blue-600/20"
  }`;
  const openSourcePicker = () => {
    setLastViewModel(activeViewModel);
    setSourceDraft(activeViewModel.sourceRangeText);
    setSourceDialogPosition(null);
    selectionBaselineRef.current = getSelectionSnapshotKey(
      selection.activeSheetId,
      selection.selectionRanges,
    );
    setSourcePickerOpen(true);
    setRangePicking(false);
    setSourceInvalid(false);
  };
  const handleSourceDialogPointerDown = (event: PointerEvent<HTMLElement>) => {
    if (event.button !== 0) return;
    const dialog = sourceDialogRef.current;
    if (!dialog) return;

    const rect = dialog.getBoundingClientRect();
    sourceDialogDragRef.current = {
      height: rect.height,
      offsetX: event.clientX - rect.left,
      offsetY: event.clientY - rect.top,
      pointerId: event.pointerId,
      width: rect.width,
    };
    setSourceDialogPosition(clampSourceDialogPosition(rect.left, rect.top, rect.width, rect.height));
    try {
      event.currentTarget.setPointerCapture(event.pointerId);
    } catch {
      // Synthetic test events may not register an active pointer for capture.
    }
    event.preventDefault();
  };
  const handleSourceDialogPointerMove = (event: PointerEvent<HTMLElement>) => {
    const drag = sourceDialogDragRef.current;
    if (!drag || drag.pointerId !== event.pointerId) return;

    setSourceDialogPosition(clampSourceDialogPosition(
      event.clientX - drag.offsetX,
      event.clientY - drag.offsetY,
      drag.width,
      drag.height,
    ));
  };
  const finishSourceDialogDrag = (event: PointerEvent<HTMLElement>) => {
    const drag = sourceDialogDragRef.current;
    if (!drag || drag.pointerId !== event.pointerId) return;

    sourceDialogDragRef.current = null;
    if (event.currentTarget.hasPointerCapture(event.pointerId)) {
      event.currentTarget.releasePointerCapture(event.pointerId);
    }
  };
  const sourceDialogStyle = sourceDialogPosition
    ? {
        left: sourceDialogPosition.left,
        top: sourceDialogPosition.top,
      }
    : {
        left: "50%",
        top: 64,
        transform: "translateX(-50%)",
      };

  return (
    <aside
      role="complementary"
      aria-label={t("chartEditor.title")}
      data-testid="chart-editor-panel"
      className="flex w-[280px] shrink-0 flex-col border-l border-gray-300 bg-white"
    >
      <div className="flex h-[45px] items-center justify-between border-b border-gray-200 px-4">
        <h2 className="text-[15px] font-semibold text-gray-900">
          {t("chartEditor.title")}
        </h2>
        <button
          type="button"
          className="rounded-md px-2 py-1 text-[13px] text-gray-500 hover:bg-gray-100"
          onClick={closePanel}
          aria-label={t("chartEditor.close")}
        >
          {t("chartEditor.close")}
        </button>
      </div>
      <div className="flex flex-1 flex-col gap-5 overflow-y-auto px-4 py-4">
        <label className="flex flex-col gap-1.5">
          <span className="text-[12px] font-medium text-gray-700">
            {t("chartEditor.chartTitle")}
          </span>
          <input
            type="text"
            className="h-8 rounded-md border border-gray-300 px-2 text-[13px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
            data-testid="chart-editor-title-input"
            value={titleDraft}
            onBlur={commitTitle}
            onChange={(event) => setTitleDraft(event.target.value)}
            onKeyDown={handleTitleKeyDown}
          />
        </label>

        <label className="flex flex-col gap-1.5">
          <span className="text-[12px] font-medium text-gray-700">
            {t("chartEditor.chartType")}
          </span>
          <select
            className="h-8 rounded-md border border-gray-300 bg-white px-2 text-[13px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
            data-testid="chart-editor-type-select"
            value={activeViewModel.chartType}
            onChange={(event) =>
              actions.setType(activeViewModel.objectId, event.target.value as ChartType)
            }
          >
            {activeViewModel.chartTypes.map((chartType) => (
              <option key={chartType} value={chartType}>
                {getChartTypeLabel(t, chartType)}
              </option>
            ))}
          </select>
        </label>

        <label className="flex flex-col gap-1.5">
          <span className="text-[12px] font-medium text-gray-700">
            {t("chartEditor.dataRange")}
          </span>
          <div className="flex items-center gap-2">
            <input
              type="text"
              readOnly
              aria-readonly="true"
              className="h-8 min-w-0 flex-1 rounded-md border border-gray-300 bg-gray-50 px-2 text-[13px] text-gray-900 outline-none"
              data-testid="chart-editor-source-range-input"
              value={activeViewModel.sourceRangeText}
            />
            <button
              type="button"
              aria-haspopup="dialog"
              className="h-8 rounded-md border border-gray-300 bg-white px-2.5 text-[12px] font-medium text-gray-700 hover:bg-gray-50"
              data-testid="chart-editor-source-change"
              onClick={openSourcePicker}
            >
              {t("chartEditor.changeDataRange")}
            </button>
          </div>
        </label>

        <section className="flex flex-col gap-2" aria-label={t("chartEditor.sourceOrientation")}>
          <div className="text-[12px] font-medium text-gray-700">
            {t("chartEditor.sourceOrientation")}
          </div>
          <div className="flex">
            {ORIENTATION_OPTIONS.map((orientation) => {
              const active = activeViewModel.sourceOrientation === orientation;
              const label = orientation === "columns"
                ? t("chartEditor.orientation.columns")
                : t("chartEditor.orientation.rows");
              return (
                <button
                  key={orientation}
                  type="button"
                  aria-label={label}
                  aria-pressed={active}
                  className={getOrientationButtonClass(active)}
                  data-testid={`chart-editor-orientation-${orientation}`}
                  disabled={activeViewModel.sourceOrientation === null}
                  onClick={() => actions.setSourceOrientation(activeViewModel.objectId, orientation)}
                >
                  {orientation === "columns"
                    ? t("chartEditor.orientation.columnsShort")
                    : t("chartEditor.orientation.rowsShort")}
                </button>
              );
            })}
          </div>
        </section>

        <label className="flex items-center justify-between gap-3 text-[13px] text-gray-800">
          <span>{t("chartEditor.legend")}</span>
          <input
            type="checkbox"
            className="h-4 w-4 rounded border-gray-300 text-blue-600 focus:ring-blue-600"
            data-testid="chart-editor-legend-toggle"
            checked={activeViewModel.showLegend}
            onChange={(event) => actions.setLegendVisible(activeViewModel.objectId, event.target.checked)}
          />
        </label>

        {activeViewModel.series.length > 0 ? (
          <section className="flex flex-col gap-2" aria-label={t("chartEditor.seriesColors")}>
            <div className="text-[12px] font-medium text-gray-700">
              {t("chartEditor.seriesColors")}
            </div>
            <div className="flex flex-col gap-1">
              {activeViewModel.series.map((series) => (
                <ChartSeriesColorControl
                  key={`${series.index}:${series.name}`}
                  customColors={activeViewModel.customColors}
                  objectId={activeViewModel.objectId}
                  series={series}
                  onChange={actions.setSeriesColor}
                  onRememberCustomColor={actions.rememberCustomColor}
                />
              ))}
            </div>
          </section>
        ) : null}

        <dl className="grid grid-cols-2 gap-2 border-t border-gray-200 pt-4 text-[12px]">
          <div>
            <dt className="text-gray-500">{t("chartEditor.series")}</dt>
            <dd className="mt-1 font-medium text-gray-900" data-testid="chart-editor-series-count">
              {activeViewModel.seriesCount}
            </dd>
          </div>
          <div>
            <dt className="text-gray-500">{t("chartEditor.categories")}</dt>
            <dd className="mt-1 font-medium text-gray-900" data-testid="chart-editor-category-count">
              {activeViewModel.categoryCount}
            </dd>
          </div>
        </dl>
      </div>
      {sourcePickerOpen ? (
        <div className="pointer-events-none fixed inset-0 z-50">
          <section
            ref={sourceDialogRef}
            role="dialog"
            aria-label={t("chartEditor.dataRangeDialogLabel")}
            className="pointer-events-auto fixed flex w-[calc(100vw-32px)] max-w-[360px] flex-col gap-3 rounded-xl border border-gray-200 bg-white p-4 shadow-[0_20px_48px_rgba(15,23,42,0.22)]"
            data-testid="chart-editor-source-dialog"
            style={sourceDialogStyle}
          >
            <div
              className="cursor-move select-none rounded-md py-1 text-[14px] font-semibold text-gray-900"
              data-testid="chart-editor-source-dialog-drag-handle"
              onPointerCancel={finishSourceDialogDrag}
              onPointerDown={handleSourceDialogPointerDown}
              onPointerMove={handleSourceDialogPointerMove}
              onPointerUp={finishSourceDialogDrag}
            >
              {t("chartEditor.dataRangeDialogLabel")}
            </div>
            <label className="flex flex-col gap-1.5">
              <span className="text-[12px] font-medium text-gray-700">
                {t("chartEditor.dataRange")}
              </span>
              <input
                type="text"
                aria-invalid={sourceInvalid}
                className={sourceRangeInputClass}
                data-range-picking={rangePicking ? "true" : "false"}
                data-source-active={sourcePickerOpen ? "true" : "false"}
                data-testid="chart-editor-source-picker-input"
                value={sourceDraft}
                onChange={(event) => {
                  setSourceDraft(event.target.value);
                  setSourceInvalid(false);
                }}
                onKeyDown={handleSourceRangeKeyDown}
              />
              {sourceInvalid ? (
                <span className="text-[11px] font-medium text-red-600">
                  {t("chartEditor.invalidDataRange")}
                </span>
              ) : null}
            </label>
            <div className="flex items-center justify-end gap-2 pt-1">
              <button
                type="button"
                className="h-8 rounded-md border border-gray-300 bg-white px-3 text-[12px] font-medium text-gray-700 hover:bg-gray-50"
                data-testid="chart-editor-source-cancel"
                onClick={cancelSourceRange}
              >
                {t("chartEditor.cancelDataRange")}
              </button>
              <button
                type="button"
                className="h-8 rounded-md border border-blue-600 bg-blue-600 px-3 text-[12px] font-medium text-white hover:bg-blue-700"
                data-testid="chart-editor-source-save"
                onClick={saveSourceRange}
              >
                {t("chartEditor.saveDataRange")}
              </button>
            </div>
          </section>
        </div>
      ) : null}
    </aside>
  );
}

function ChartSeriesColorControl({
  customColors,
  objectId,
  series,
  onChange,
  onRememberCustomColor,
}: {
  customColors: string[];
  objectId: string;
  series: SpreadsheetChartEditorSeriesReadModel;
  onChange: (objectId: string, seriesIndex: number, color: string | undefined) => boolean;
  onRememberCustomColor: (color: string) => boolean;
}) {
  const { t } = useUiStrings();
  return (
    <div
      className="flex min-h-8 items-center justify-between gap-2 rounded-md border border-gray-200 bg-gray-50 px-2 py-1"
      data-testid={`chart-editor-series-color-row-${series.index}`}
    >
      <div className="flex min-w-0 items-center gap-2">
        <span
          className="h-2.5 w-2.5 shrink-0 rounded-[3px]"
          style={{ backgroundColor: series.color }}
        />
        <span className="truncate text-[12px] font-medium text-gray-800" title={series.name}>
          {series.name}
        </span>
      </div>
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
        customColors={customColors}
        placement="top"
        icon={<ChartSeriesColorIcon color={series.color} />}
        onChange={(color) => onChange(objectId, series.index, color)}
        onRememberCustomColor={(color) => {
          onRememberCustomColor(color);
        }}
      />
    </div>
  );
}

function ChartSeriesColorIcon({ color }: { color: string }) {
  return (
    <span
      className="h-3.5 w-3.5 rounded-[4px] border border-white shadow-[0_0_0_1px_rgba(15,23,42,0.18)]"
      style={{ backgroundColor: color }}
    />
  );
}

function getSelectionSnapshotKey(
  activeSheetId: string,
  ranges: readonly Pick<SelectionRange, "start" | "end">[],
): string {
  return JSON.stringify({
    activeSheetId,
    ranges,
  });
}

function clampSourceDialogPosition(
  left: number,
  top: number,
  width: number,
  height: number,
): SourceDialogPosition {
  const maxLeft = Math.max(SOURCE_DIALOG_MARGIN, window.innerWidth - width - SOURCE_DIALOG_MARGIN);
  const maxTop = Math.max(SOURCE_DIALOG_MARGIN, window.innerHeight - height - SOURCE_DIALOG_MARGIN);
  return {
    left: Math.min(Math.max(SOURCE_DIALOG_MARGIN, left), maxLeft),
    top: Math.min(Math.max(SOURCE_DIALOG_MARGIN, top), maxTop),
  };
}

function getChartTypeLabel(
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
    case "doughnut":
    case "pie":
    case "scatter":
      return chartType;
  }
}
