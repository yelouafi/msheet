import {
  useEffect,
  useRef,
  useState,
} from "react";
import type {
  CSSProperties,
  KeyboardEvent,
  MouseEvent,
  PointerEvent,
  ReactNode,
} from "react";
import type {
  ChartType,
  ChartSeriesSpec,
  ChartSourceOrientation,
  SelectionRange,
  SpreadsheetChartEditorReadModel,
  SpreadsheetChartEditorSeriesReadModel,
} from "./spreadsheet-ui-session";
import { ColorPickerButton } from "./ColorPickerButton";
import { AddIcon, DeleteIcon, MoveDownIcon, MoveUpIcon } from "./icons";
import { useChartEditorModel } from "./use-chart-editor-model";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings } from "./ui-i18n";

const ORIENTATION_OPTIONS: readonly ChartSourceOrientation[] = ["columns", "rows"];
const DIALOG_MARGIN = 8;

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

interface ChartSeriesDraft {
  color: string;
  draftId: string;
  name: string;
  nameMode: "cell" | "text";
  nameOverride?: string;
  nameRangeText: string;
  nameSheetId: string;
  nameSourceOverridden: boolean;
  sourceIndex: number | null;
  valuesRangeText: string;
  valuesSheetId: string;
  valuesSourceOverridden: boolean;
}

interface ChartDataRangePicker {
  draftId?: string;
  kind: "category" | "name" | "values";
}

interface ChartSeriesInvalidState {
  draftId: string;
  field: "name" | "values";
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
  const [dataEditorOpen, setDataEditorOpen] = useState(false);
  const [seriesDraft, setSeriesDraft] = useState<ChartSeriesDraft[]>([]);
  const [selectedSeriesDraftId, setSelectedSeriesDraftId] = useState<string | null>(null);
  const [dataRangePicker, setDataRangePicker] = useState<ChartDataRangePicker | null>(null);
  const [seriesInvalid, setSeriesInvalid] = useState<ChartSeriesInvalidState | null>(null);
  const [categoryDraft, setCategoryDraft] = useState("");
  const [categoryInvalid, setCategoryInvalid] = useState(false);
  const selectionBaselineRef = useRef<string | null>(null);
  const nextDraftIdRef = useRef(1);
  const activeViewModel = viewModel ?? (sourcePickerOpen || dataEditorOpen ? lastViewModel : null);

  useEffect(() => {
    if (!viewModel) return;
    setLastViewModel(viewModel);
    setTitleDraft(viewModel.title);
    if (!sourcePickerOpen && !dataEditorOpen) {
      setSourceDraft(viewModel.sourceRangeText);
      setSourceInvalid(false);
    }
  }, [
    dataEditorOpen,
    sourcePickerOpen,
    viewModel,
  ]);

  useEffect(() => {
    if (!activeViewModel?.sourceSheetId) {
      actions.clearSourceHighlight();
      return undefined;
    }

    const pickerDraft = dataRangePicker?.draftId
      ? seriesDraft.find((series) => series.draftId === dataRangePicker.draftId)
      : undefined;
    const dataPickerText = dataRangePicker?.kind === "category"
      ? categoryDraft
      : dataRangePicker?.kind === "name"
        ? pickerDraft?.nameRangeText ?? ""
        : pickerDraft?.valuesRangeText ?? "";
    const draftRange = actions.parseSourceRangeText(
      dataRangePicker ? dataPickerText : sourceDraft,
    );
    const pickingRange = sourcePickerOpen || Boolean(dataRangePicker);
    const highlightRange = pickingRange ? draftRange : activeViewModel.sourceRange;
    const lineStyle = pickingRange ? "dashed" : "solid";
    actions.setSourceHighlight(
      activeViewModel.sourceSheetId,
      highlightRange,
      lineStyle,
      pickingRange,
    );
    return () => {
      actions.clearSourceHighlight();
    };
  }, [
    actions,
    activeViewModel?.sourceRange,
    activeViewModel?.sourceSheetId,
    categoryDraft,
    dataRangePicker,
    dataEditorOpen,
    seriesDraft,
    sourcePickerOpen,
    sourceDraft,
  ]);

  useEffect(() => {
    if ((!sourcePickerOpen && !dataRangePicker) || !activeViewModel) return;
    if (selection.activeSheetId !== activeViewModel.activeSheetId) return;
    if (selection.selectionRanges.length !== 1) return;

    const selectionKey = getSelectionSnapshotKey(selection.activeSheetId, selection.selectionRanges);
    if (selectionBaselineRef.current === selectionKey) return;
    selectionBaselineRef.current = selectionKey;

    const range = selection.selectionRanges[0];
    if (!range) return;

    if (dataRangePicker) {
      const text = actions.formatSourceRange(range);
      if (dataRangePicker.kind === "category") {
        setCategoryDraft(text);
        setCategoryInvalid(false);
      } else if (dataRangePicker.draftId) {
        setSeriesDraft((current) => current.map((series) => (
          series.draftId === dataRangePicker.draftId
            ? dataRangePicker.kind === "name"
              ? {
                  ...series,
                  nameRangeText: text,
                  nameSheetId: selection.activeSheetId,
                  nameSourceOverridden: true,
                }
              : {
                  ...series,
                  valuesRangeText: text,
                  valuesSheetId: selection.activeSheetId,
                  valuesSourceOverridden: true,
                }
            : series
        )));
        setSeriesInvalid(null);
      }
    } else {
      setRangePicking(true);
      setSourceDraft(actions.formatSourceRange(range));
      setSourceInvalid(false);
    }
  }, [
    actions,
    activeViewModel?.activeSheetId,
    dataRangePicker,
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
    selectionBaselineRef.current = getSelectionSnapshotKey(
      selection.activeSheetId,
      selection.selectionRanges,
    );
    setSourcePickerOpen(true);
    setRangePicking(false);
    setSourceInvalid(false);
  };
  const openDataEditor = () => {
    setLastViewModel(activeViewModel);
    nextDraftIdRef.current = 1;
    const drafts = activeViewModel.series.map((series) => ({
      color: series.color,
      draftId: `series-${nextDraftIdRef.current++}`,
      name: series.name,
      nameMode: series.nameMode,
      nameOverride: series.nameOverride,
      nameRangeText: series.nameRangeText,
      nameSheetId: series.nameSheetId,
      nameSourceOverridden: series.nameSourceOverridden,
      sourceIndex: series.sourceIndex,
      valuesRangeText: series.valuesRangeText,
      valuesSheetId: series.valuesSheetId,
      valuesSourceOverridden: series.valuesSourceOverridden,
    }));
    setSeriesDraft(drafts);
    setSelectedSeriesDraftId(drafts[0]?.draftId ?? null);
    setCategoryDraft(activeViewModel.categoryRangeText);
    setCategoryInvalid(false);
    setDataRangePicker(null);
    setSeriesInvalid(null);
    setDataEditorOpen(true);
  };
  const finishDataEditor = () => {
    selectionBaselineRef.current = null;
    setDataRangePicker(null);
    setCategoryInvalid(false);
    setSeriesInvalid(null);
    setDataEditorOpen(false);
  };
  const cancelDataEditor = () => {
    actions.selectObject(activeViewModel.objectId);
    finishDataEditor();
  };
  const saveDataEditor = () => {
    const categoryRange = categoryDraft
      ? actions.parseSourceRangeText(categoryDraft)
      : undefined;
    if (
      categoryDraft
      && (!categoryRange || !isOneDimensionalRange(categoryRange, activeViewModel.categoryCount))
    ) {
      setCategoryInvalid(true);
      return;
    }
    const nextSeries: ChartSeriesSpec[] = [];
    for (const series of seriesDraft) {
      const spec: ChartSeriesSpec = { color: series.color };
      if (series.nameMode === "cell") {
        const nameRange = actions.parseSourceRangeText(series.nameRangeText);
        if (!nameRange || !isSingleCellRange(nameRange)) {
          setSelectedSeriesDraftId(series.draftId);
          setSeriesInvalid({ draftId: series.draftId, field: "name" });
          return;
        }
        if (series.nameSourceOverridden) {
          spec.nameSource = {
            cell: { ...nameRange.start },
            sheetId: series.nameSheetId,
          };
        }
      } else if (series.name.trim()) {
        spec.name = series.name.trim();
      }

      if (series.sourceIndex !== null && !series.valuesSourceOverridden) {
        spec.sourceIndex = series.sourceIndex;
      } else {
        const valuesRange = actions.parseSourceRangeText(series.valuesRangeText);
        if (!valuesRange || !isOneDimensionalRange(valuesRange, activeViewModel.categoryCount)) {
          setSelectedSeriesDraftId(series.draftId);
          setSeriesInvalid({ draftId: series.draftId, field: "values" });
          return;
        }
        spec.valuesSource = {
          range: valuesRange,
          sheetId: series.valuesSheetId,
        };
      }
      nextSeries.push(spec);
    }
    const applied = actions.setDataConfiguration(
      activeViewModel.objectId,
      nextSeries,
      categoryRange ?? undefined,
    );
    if (!applied) {
      setSeriesInvalid({ draftId: seriesDraft[0]?.draftId ?? "", field: "values" });
      return;
    }
    actions.selectObject(activeViewModel.objectId);
    finishDataEditor();
  };
  const moveSeries = (index: number, direction: -1 | 1) => {
    const target = index + direction;
    if (target < 0 || target >= seriesDraft.length) return;
    setSeriesDraft((current) => {
      const next = [...current];
      [next[index], next[target]] = [next[target]!, next[index]!];
      return next;
    });
  };
  const removeSeries = (index: number) => {
    if (seriesDraft.length <= 1) return;
    setSeriesDraft((current) => {
      const removed = current[index];
      const next = current.filter((_, candidate) => candidate !== index);
      if (removed?.draftId === selectedSeriesDraftId) {
        setSelectedSeriesDraftId(next[Math.min(index, next.length - 1)]?.draftId ?? null);
      }
      return next;
    });
  };
  const addSeries = () => {
    const draftId = `series-${nextDraftIdRef.current++}`;
    const color = activeViewModel.seriesColorPalette[
      seriesDraft.length % activeViewModel.seriesColorPalette.length
    ] ?? "#4285f4";
    setSeriesDraft((current) => [...current, {
      color,
      draftId,
      name: t("chartEditor.newSeriesName", { index: current.length + 1 }),
      nameMode: "text",
      nameRangeText: "",
      nameSheetId: activeViewModel.sourceSheetId ?? activeViewModel.activeSheetId,
      nameSourceOverridden: false,
      sourceIndex: null,
      valuesRangeText: "",
      valuesSheetId: activeViewModel.sourceSheetId ?? activeViewModel.activeSheetId,
      valuesSourceOverridden: true,
    }]);
    setSelectedSeriesDraftId(draftId);
    setSeriesInvalid(null);
  };
  const startDataRangePicker = (picker: ChartDataRangePicker) => {
    selectionBaselineRef.current = getSelectionSnapshotKey(
      selection.activeSheetId,
      selection.selectionRanges,
    );
    setDataRangePicker(picker);
    setCategoryInvalid(false);
    setSeriesInvalid(null);
  };
  const selectedSeriesDraft = seriesDraft.find((series) => (
    series.draftId === selectedSeriesDraftId
  )) ?? null;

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
            <div className="flex items-center justify-between gap-2">
              <div className="text-[12px] font-medium text-gray-700">
                {t("chartEditor.series")}
              </div>
              <button
                type="button"
                className="h-7 rounded-md border border-gray-300 bg-white px-2 text-[11px] font-medium text-gray-700 hover:bg-gray-50"
                data-testid="chart-editor-edit-data"
                onClick={openDataEditor}
              >
                {t("chartEditor.editData")}
              </button>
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
        <MovableChartDialog
          ariaLabel={t("chartEditor.dataRangeDialogLabel")}
          dragHandleTestId="chart-editor-source-dialog-drag-handle"
          maxWidthClass="max-w-[360px]"
          testId="chart-editor-source-dialog"
          title={t("chartEditor.dataRangeDialogLabel")}
        >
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
        </MovableChartDialog>
      ) : null}
      {dataEditorOpen ? (
        <MovableChartDialog
          ariaLabel={t("chartEditor.selectDataDialogLabel")}
          dragHandleTestId="chart-editor-data-dialog-drag-handle"
          maxWidthClass="max-w-[680px]"
          testId="chart-editor-data-dialog"
          title={t("chartEditor.selectDataDialogLabel")}
        >
          <section className="grid min-h-[250px] grid-cols-1 gap-4 sm:grid-cols-[minmax(220px,0.9fr)_minmax(280px,1.1fr)]">
            <div className="flex min-h-0 flex-col gap-2">
              <div className="flex items-center justify-between gap-2">
                <div className="text-[12px] font-medium text-gray-700">
                  {t("chartEditor.legendEntries")}
                </div>
                <button
                  type="button"
                  className="flex h-7 items-center gap-1 rounded-md border border-gray-300 bg-white px-2 text-[11px] font-medium text-gray-700 hover:bg-gray-50"
                  data-testid="chart-editor-data-series-add"
                  onClick={addSeries}
                >
                  <AddIcon />
                  {t("chartEditor.addSeries")}
                </button>
              </div>
              <div className="flex max-h-[250px] flex-col gap-1.5 overflow-y-auto pr-1">
                {seriesDraft.map((series, index) => {
                  const selected = series.draftId === selectedSeriesDraftId;
                  return (
                    <div
                      key={series.draftId}
                      className={`grid min-h-10 grid-cols-[minmax(0,1fr)_auto] items-center gap-1 rounded-md border px-1.5 py-1 ${
                        selected ? "border-blue-500 bg-blue-50" : "border-gray-200 bg-gray-50"
                      }`}
                      data-testid={`chart-editor-data-series-${index}`}
                    >
                      <button
                        type="button"
                        className="flex min-w-0 items-center gap-2 px-1 text-left"
                        data-testid={`chart-editor-data-series-select-${index}`}
                        onClick={() => {
                          setSelectedSeriesDraftId(series.draftId);
                          setSeriesInvalid(null);
                        }}
                      >
                        <span
                          className="h-3 w-3 shrink-0 rounded-[3px]"
                          style={{ backgroundColor: series.color }}
                        />
                        <span className="truncate text-[12px] font-medium text-gray-800">
                          {series.nameMode === "cell" && series.nameRangeText
                            ? series.nameRangeText
                            : series.name}
                        </span>
                      </button>
                      <div className="flex items-center gap-0.5">
                        <ChartDataIconButton
                          disabled={index === 0}
                          label={t("chartEditor.moveSeriesUp", { series: series.name })}
                          onClick={() => moveSeries(index, -1)}
                          testId={`chart-editor-data-series-up-${index}`}
                        >
                          <MoveUpIcon />
                        </ChartDataIconButton>
                        <ChartDataIconButton
                          disabled={index === seriesDraft.length - 1}
                          label={t("chartEditor.moveSeriesDown", { series: series.name })}
                          onClick={() => moveSeries(index, 1)}
                          testId={`chart-editor-data-series-down-${index}`}
                        >
                          <MoveDownIcon />
                        </ChartDataIconButton>
                        <ChartDataIconButton
                          disabled={seriesDraft.length === 1}
                          label={t("chartEditor.removeSeries", { series: series.name })}
                          onClick={() => removeSeries(index)}
                          testId={`chart-editor-data-series-remove-${index}`}
                        >
                          <DeleteIcon />
                        </ChartDataIconButton>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
            {selectedSeriesDraft ? (
              <div className="flex flex-col gap-3 border-t border-gray-200 pt-3 sm:border-l sm:border-t-0 sm:pl-4 sm:pt-0">
                <div className="text-[12px] font-medium text-gray-700">
                  {t("chartEditor.editSeries")}
                </div>
                <section className="flex flex-col gap-2">
                  <div className="text-[11px] font-medium text-gray-600">
                    {t("chartEditor.seriesNameLabel")}
                  </div>
                  <div className="flex">
                    {(["text", "cell"] as const).map((mode) => (
                      <button
                        key={mode}
                        type="button"
                        aria-pressed={selectedSeriesDraft.nameMode === mode}
                        className={getOrientationButtonClass(selectedSeriesDraft.nameMode === mode)}
                        data-testid={`chart-editor-series-name-mode-${mode}`}
                        onClick={() => {
                          setSeriesDraft((current) => current.map((series) => (
                            series.draftId === selectedSeriesDraft.draftId
                              ? { ...series, nameMode: mode }
                              : series
                          )));
                          setSeriesInvalid(null);
                        }}
                      >
                        {mode === "text"
                          ? t("chartEditor.seriesNameText")
                          : t("chartEditor.seriesNameCell")}
                      </button>
                    ))}
                  </div>
                  {selectedSeriesDraft.nameMode === "text" ? (
                    <input
                      type="text"
                      aria-label={t("chartEditor.seriesName", {
                        index: seriesDraft.indexOf(selectedSeriesDraft) + 1,
                      })}
                      className="h-8 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
                      data-testid={`chart-editor-data-series-name-${seriesDraft.indexOf(selectedSeriesDraft)}`}
                      value={selectedSeriesDraft.name}
                      onChange={(event) => {
                        const name = event.target.value;
                        setSeriesDraft((current) => current.map((series) => (
                          series.draftId === selectedSeriesDraft.draftId
                            ? { ...series, name, nameOverride: name.trim() || undefined }
                            : series
                        )));
                      }}
                    />
                  ) : (
                    <ChartSeriesRangeControl
                      active={dataRangePicker?.kind === "name"
                        && dataRangePicker.draftId === selectedSeriesDraft.draftId}
                      invalid={seriesInvalid?.draftId === selectedSeriesDraft.draftId
                        && seriesInvalid.field === "name"}
                      inputTestId="chart-editor-series-name-range"
                      label={t("chartEditor.changeSeriesNameCell")}
                      onChange={() => startDataRangePicker({
                        draftId: selectedSeriesDraft.draftId,
                        kind: "name",
                      })}
                      value={selectedSeriesDraft.nameRangeText}
                    />
                  )}
                  {seriesInvalid?.draftId === selectedSeriesDraft.draftId
                    && seriesInvalid.field === "name" ? (
                      <span className="text-[11px] font-medium text-red-600">
                        {t("chartEditor.invalidSeriesNameCell")}
                      </span>
                    ) : null}
                </section>
                <section className="flex flex-col gap-2">
                  <div className="text-[11px] font-medium text-gray-600">
                    {t("chartEditor.seriesValues")}
                  </div>
                  <ChartSeriesRangeControl
                    active={dataRangePicker?.kind === "values"
                      && dataRangePicker.draftId === selectedSeriesDraft.draftId}
                    invalid={seriesInvalid?.draftId === selectedSeriesDraft.draftId
                      && seriesInvalid.field === "values"}
                    inputTestId="chart-editor-series-values-range"
                    label={t("chartEditor.changeSeriesValues")}
                    onChange={() => startDataRangePicker({
                      draftId: selectedSeriesDraft.draftId,
                      kind: "values",
                    })}
                    value={selectedSeriesDraft.valuesRangeText}
                  />
                  {seriesInvalid?.draftId === selectedSeriesDraft.draftId
                    && seriesInvalid.field === "values" ? (
                    <span className="text-[11px] font-medium text-red-600">
                      {t("chartEditor.invalidSeriesValues", {
                        count: activeViewModel.categoryCount,
                      })}
                    </span>
                  ) : dataRangePicker?.draftId === selectedSeriesDraft.draftId ? (
                    <span className="text-[11px] text-gray-500">
                      {t("chartEditor.pickSeriesRange")}
                    </span>
                  ) : null}
                </section>
              </div>
            ) : null}
          </section>
          <section className="flex flex-col gap-2 border-t border-gray-200 pt-3">
            <div className="text-[12px] font-medium text-gray-700">
              {t("chartEditor.categoryAxisLabels")}
            </div>
            <div className="flex items-center gap-2">
              <input
                type="text"
                readOnly
                aria-invalid={categoryInvalid}
                aria-readonly="true"
                className={`h-8 min-w-0 flex-1 rounded-md border bg-gray-50 px-2 text-[12px] text-gray-900 outline-none ${
                  categoryInvalid ? "border-red-400" : dataRangePicker?.kind === "category" ? "border-blue-500" : "border-gray-300"
                }`}
                data-testid="chart-editor-category-range-input"
                value={categoryDraft || t("chartEditor.automaticCategories")}
              />
              <button
                type="button"
                className="h-8 rounded-md border border-gray-300 bg-white px-2.5 text-[12px] font-medium text-gray-700 hover:bg-gray-50"
                data-testid="chart-editor-category-change"
                onClick={() => startDataRangePicker({ kind: "category" })}
              >
                {t("chartEditor.changeCategoryRange")}
              </button>
            </div>
            <div className="flex min-h-5 items-start justify-between gap-3">
              {categoryInvalid ? (
                <span className="text-[11px] font-medium text-red-600">
                  {t("chartEditor.invalidCategoryRange", { count: activeViewModel.categoryCount })}
                </span>
              ) : (
                <span className="text-[11px] text-gray-500">
                  {dataRangePicker?.kind === "category" ? t("chartEditor.pickCategoryRange") : ""}
                </span>
              )}
              {categoryDraft ? (
                <button
                  type="button"
                  className="shrink-0 text-[11px] font-medium text-blue-700 hover:underline"
                  data-testid="chart-editor-category-automatic"
                  onClick={() => {
                    setCategoryDraft("");
                    setCategoryInvalid(false);
                    if (dataRangePicker?.kind === "category") setDataRangePicker(null);
                  }}
                >
                  {t("chartEditor.useAutomaticCategories")}
                </button>
              ) : null}
            </div>
          </section>
          <div className="flex items-center justify-end gap-2 border-t border-gray-200 pt-3">
            <button
              type="button"
              className="h-8 rounded-md border border-gray-300 bg-white px-3 text-[12px] font-medium text-gray-700 hover:bg-gray-50"
              data-testid="chart-editor-data-cancel"
              onClick={cancelDataEditor}
            >
              {t("chartEditor.cancelDataRange")}
            </button>
            <button
              type="button"
              className="h-8 rounded-md border border-blue-600 bg-blue-600 px-3 text-[12px] font-medium text-white hover:bg-blue-700"
              data-testid="chart-editor-data-save"
              onClick={saveDataEditor}
            >
              {t("chartEditor.saveDataRange")}
            </button>
          </div>
        </MovableChartDialog>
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

function ChartSeriesRangeControl({
  active,
  inputTestId,
  invalid,
  label,
  onChange,
  value,
}: {
  active: boolean;
  inputTestId: string;
  invalid: boolean;
  label: string;
  onChange: () => void;
  value: string;
}) {
  return (
    <div className="flex items-center gap-2">
      <input
        type="text"
        readOnly
        aria-invalid={invalid}
        aria-readonly="true"
        className={`h-8 min-w-0 flex-1 rounded-md border bg-gray-50 px-2 text-[12px] text-gray-900 outline-none ${
          invalid ? "border-red-400" : active ? "border-blue-500" : "border-gray-300"
        }`}
        data-testid={inputTestId}
        value={value}
      />
      <button
        type="button"
        className="h-8 shrink-0 rounded-md border border-gray-300 bg-white px-2.5 text-[12px] font-medium text-gray-700 hover:bg-gray-50"
        data-testid={`${inputTestId}-change`}
        onClick={onChange}
      >
        {label}
      </button>
    </div>
  );
}

function ChartDataIconButton({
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

function MovableChartDialog({
  ariaLabel,
  children,
  dragHandleTestId,
  maxWidthClass,
  testId,
  title,
}: {
  ariaLabel: string;
  children: ReactNode;
  dragHandleTestId: string;
  maxWidthClass: string;
  testId: string;
  title: string;
}) {
  const [position, setPosition] = useState<SourceDialogPosition | null>(null);
  const dragRef = useRef<SourceDialogDragState | null>(null);
  const dialogRef = useRef<HTMLElement | null>(null);
  const handlePointerDown = (event: PointerEvent<HTMLElement>) => {
    if (event.button !== 0) return;
    const dialog = dialogRef.current;
    if (!dialog) return;

    const rect = dialog.getBoundingClientRect();
    dragRef.current = {
      height: rect.height,
      offsetX: event.clientX - rect.left,
      offsetY: event.clientY - rect.top,
      pointerId: event.pointerId,
      width: rect.width,
    };
    setPosition(clampDialogPosition(rect.left, rect.top, rect.width, rect.height));
    try {
      event.currentTarget.setPointerCapture(event.pointerId);
    } catch {
      // Synthetic test events may not register an active pointer for capture.
    }
    event.preventDefault();
  };
  const handlePointerMove = (event: PointerEvent<HTMLElement>) => {
    const drag = dragRef.current;
    if (!drag || drag.pointerId !== event.pointerId) return;
    setPosition(clampDialogPosition(
      event.clientX - drag.offsetX,
      event.clientY - drag.offsetY,
      drag.width,
      drag.height,
    ));
  };
  const finishDrag = (event: PointerEvent<HTMLElement>) => {
    const drag = dragRef.current;
    if (!drag || drag.pointerId !== event.pointerId) return;
    dragRef.current = null;
    if (event.currentTarget.hasPointerCapture(event.pointerId)) {
      event.currentTarget.releasePointerCapture(event.pointerId);
    }
  };
  const style: CSSProperties = position
    ? { left: position.left, top: position.top }
    : { left: "50%", top: 64, transform: "translateX(-50%)" };

  return (
    <div className="pointer-events-none fixed inset-0 z-50">
      <section
        ref={dialogRef}
        role="dialog"
        aria-label={ariaLabel}
        className={`pointer-events-auto fixed flex max-h-[calc(100vh-32px)] w-[calc(100vw-32px)] ${maxWidthClass} flex-col gap-3 overflow-y-auto rounded-lg border border-gray-200 bg-white p-4 shadow-[0_20px_48px_rgba(15,23,42,0.22)]`}
        data-testid={testId}
        style={style}
      >
        <div
          className="cursor-move select-none rounded-md py-1 text-[14px] font-semibold text-gray-900"
          data-testid={dragHandleTestId}
          onPointerCancel={finishDrag}
          onPointerDown={handlePointerDown}
          onPointerMove={handlePointerMove}
          onPointerUp={finishDrag}
        >
          {title}
        </div>
        {children}
      </section>
    </div>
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

function isSingleCellRange(range: SelectionRange): boolean {
  return range.start.row === range.end.row && range.start.col === range.end.col;
}

function isOneDimensionalRange(range: SelectionRange, count: number): boolean {
  const rowCount = Math.abs(range.end.row - range.start.row) + 1;
  const colCount = Math.abs(range.end.col - range.start.col) + 1;
  return !(rowCount > 1 && colCount > 1) && Math.max(rowCount, colCount) === count;
}

function clampDialogPosition(
  left: number,
  top: number,
  width: number,
  height: number,
): SourceDialogPosition {
  const maxLeft = Math.max(DIALOG_MARGIN, window.innerWidth - width - DIALOG_MARGIN);
  const maxTop = Math.max(DIALOG_MARGIN, window.innerHeight - height - DIALOG_MARGIN);
  return {
    left: Math.min(Math.max(DIALOG_MARGIN, left), maxLeft),
    top: Math.min(Math.max(DIALOG_MARGIN, top), maxTop),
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
