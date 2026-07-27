import {
  useEffect,
  useRef,
  useState,
} from "react";
import type {
  FocusEvent,
  KeyboardEvent as ReactKeyboardEvent,
  MouseEvent,
  ReactNode,
} from "react";
import type {
  ChartAxisGroup,
  ChartAxisSpec,
  ChartBlankCellMode,
  ChartDataLabelsSpec,
  ChartDataOptions,
  ChartDataSource,
  ChartLegendSpec,
  ChartLineDashStyle,
  ChartMarkerShape,
  ChartSeriesStyle,
  ChartType,
  ChartSeriesSpec,
  ChartSourceOrientation,
  SelectionRange,
  SpreadsheetChartEditorReadModel,
  SpreadsheetChartEditorSeriesReadModel,
  SpreadsheetChartSourceHighlightRange,
} from "./spreadsheet-ui-session";
import { ColorPickerButton } from "./ColorPickerButton";
import {
  AddIcon,
  CheckIcon,
  ChevronDownIcon,
  ChevronRightIcon,
  DeleteIcon,
  MoveDownIcon,
  MoveUpIcon,
  RangeSelectIcon,
} from "./icons";
import { useChartEditorModel } from "./use-chart-editor-model";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings } from "./ui-i18n";

const ORIENTATION_OPTIONS: readonly ChartSourceOrientation[] = ["columns", "rows"];
const COMBO_BASE_TYPES: readonly ChartType[] = ["column", "bar", "line", "area", "scatter"];
const VERTICAL_COMBO_SERIES_TYPES: readonly ChartType[] = ["column", "line", "area", "scatter"];
const HORIZONTAL_COMBO_SERIES_TYPES: readonly ChartType[] = ["bar", "line"];
const SCATTER_COMBO_SERIES_TYPES: readonly ChartType[] = ["scatter"];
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
const CHART_PALETTE_PRESETS = [
  { colors: undefined, id: "default" },
  {
    colors: ["#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47"],
    id: "office",
  },
  {
    colors: ["#264653", "#2a9d8f", "#e9c46a", "#f4a261", "#e76f51"],
    id: "earth",
  },
  {
    colors: ["#5e35b1", "#3949ab", "#1e88e5", "#00acc1", "#43a047", "#fdd835"],
    id: "spectrum",
  },
] as const;

type RangeEditTarget =
  | { kind: "source" }
  | { kind: "category" }
  | { kind: "values"; seriesIndex: number | "new" }
  | { kind: "xValues"; seriesIndex: number }
  | { kind: "bubbleSizes"; seriesIndex: number }
  | { kind: "nameCell"; seriesIndex: number };

interface RangeEdit {
  invalid: boolean;
  pickedSheetId: string | null;
  picking: boolean;
  target: RangeEditTarget;
  text: string;
}

interface PendingSeries {
  color: string;
  name: string;
  valuesText: string;
}

function targetsEqual(a: RangeEditTarget, b: RangeEditTarget): boolean {
  if (a.kind !== b.kind) return false;
  if (a.kind === "values" && b.kind === "values") return a.seriesIndex === b.seriesIndex;
  if (a.kind === "xValues" && b.kind === "xValues") return a.seriesIndex === b.seriesIndex;
  if (a.kind === "bubbleSizes" && b.kind === "bubbleSizes") {
    return a.seriesIndex === b.seriesIndex;
  }
  if (a.kind === "nameCell" && b.kind === "nameCell") return a.seriesIndex === b.seriesIndex;
  return true;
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
  const [rangeEdit, setRangeEdit] = useState<RangeEdit | null>(null);
  const [nameDraft, setNameDraft] = useState<{ seriesIndex: number; text: string } | null>(null);
  const [pending, setPending] = useState<PendingSeries | null>(null);
  const [expandedSeries, setExpandedSeries] = useState<number | "new" | null>(null);
  const selectionBaselineRef = useRef<string | null>(null);
  const pickDirtyRef = useRef(false);
  const commitPickedRef = useRef<(() => void) | null>(null);
  const cancelRangeEditRef = useRef<(() => void) | null>(null);
  const lastPickCommitRef = useRef<{ targetKey: string; time: number } | null>(null);
  const startRangeEditRef = useRef<((target: RangeEditTarget, picking: boolean) => void) | null>(null);
  const autoArmedObjectIdRef = useRef<string | null>(null);
  const activeViewModel = viewModel ?? (rangeEdit ? lastViewModel : null);

  useEffect(() => {
    if (!viewModel) return;
    setLastViewModel(viewModel);
    setTitleDraft(viewModel.title);
  }, [viewModel]);

  // A chart without a data source starts with range picking armed so the
  // first thing the user does is select their data.
  useEffect(() => {
    if (!viewModel || viewModel.sourceSheetId) return;
    if (autoArmedObjectIdRef.current === viewModel.objectId) return;
    autoArmedObjectIdRef.current = viewModel.objectId;
    startRangeEditRef.current?.({ kind: "source" }, true);
  }, [viewModel]);

  // Highlight the range being edited (dashed, in the color of what it feeds),
  // or every chart range at once: series values in the series color, labels in
  // grey.
  useEffect(() => {
    if (!activeViewModel) {
      actions.clearSourceHighlight();
      return undefined;
    }

    if (rangeEdit) {
      const range = actions.parseSourceRangeText(rangeEdit.text);
      const sheetId = rangeEdit.pickedSheetId
        ?? getRangeEditTargetSheetId(rangeEdit.target, activeViewModel)
        ?? activeViewModel.activeSheetId;
      actions.setSourceHighlight(
        range
          ? [{
              color: getRangeEditTargetColor(rangeEdit.target, activeViewModel, pending),
              range,
              sheetId,
            }]
          : [],
        "dashed",
        true,
      );
      return () => {
        actions.clearSourceHighlight();
      };
    }

    const ranges = buildChartHighlightRanges(activeViewModel, actions.parseSourceRangeText);
    if (ranges.length === 0) {
      actions.clearSourceHighlight();
      return undefined;
    }

    actions.setSourceHighlight(ranges, "solid", false);
    return () => {
      actions.clearSourceHighlight();
    };
  }, [actions, activeViewModel, pending, rangeEdit]);

  // While picking, mirror the live grid selection into the edited field.
  useEffect(() => {
    if (!rangeEdit?.picking || !activeViewModel) return;
    if (selection.activeSheetId !== activeViewModel.activeSheetId) return;
    if (selection.selectionRanges.length !== 1) return;

    const selectionKey = getSelectionSnapshotKey(selection.activeSheetId, selection.selectionRanges);
    if (selectionBaselineRef.current === selectionKey) return;
    selectionBaselineRef.current = selectionKey;
    pickDirtyRef.current = true;

    const range = selection.selectionRanges[0];
    if (!range) return;

    const text = actions.formatSourceRange(range);
    setRangeEdit((current) => (
      current?.picking && (current.text !== text || current.pickedSheetId !== selection.activeSheetId)
        ? { ...current, invalid: false, pickedSheetId: selection.activeSheetId, text }
        : current
    ));
  }, [
    actions,
    activeViewModel,
    rangeEdit?.picking,
    selection,
  ]);

  // A pointer release after the grid selection changed applies the picked range.
  useEffect(() => {
    if (!rangeEdit?.picking) return undefined;

    const handlePointerUp = () => commitPickedRef.current?.();
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") cancelRangeEditRef.current?.();
    };
    document.addEventListener("pointerup", handlePointerUp);
    document.addEventListener("mouseup", handlePointerUp);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("pointerup", handlePointerUp);
      document.removeEventListener("mouseup", handlePointerUp);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [rangeEdit?.picking]);

  if (!activeViewModel) return null;

  const buildSeriesSpecs = (model: SpreadsheetChartEditorReadModel): ChartSeriesSpec[] =>
    model.series.map((series) => {
      const spec: ChartSeriesSpec = { color: series.color };
      if (series.axisGroup === "secondary") spec.axisGroup = "secondary";
      if (series.chartTypeOverride) spec.chartType = series.chartTypeOverride;
      if (series.style) spec.style = series.style;
      if (series.nameSourceOverridden) {
        const nameRange = actions.parseSourceRangeText(series.nameRangeText);
        if (nameRange) {
          spec.nameSource = { cell: { ...nameRange.start }, sheetId: series.nameSheetId };
        }
      } else if (series.nameOverride) {
        spec.name = series.nameOverride;
      }
      if (series.sourceIndex !== null && !series.valuesSourceOverridden) {
        spec.sourceIndex = series.sourceIndex;
      } else {
        const valuesRange = actions.parseSourceRangeText(series.valuesRangeText);
        if (valuesRange) {
          spec.valuesSource = { range: valuesRange, sheetId: series.valuesSheetId };
        }
      }
      const xValuesRange = actions.parseSourceRangeText(series.xValuesRangeText);
      if (xValuesRange) {
        spec.xValuesSource = {
          range: xValuesRange,
          sheetId: series.xValuesSheetId,
        };
      }
      const bubbleSizeRange = actions.parseSourceRangeText(series.bubbleSizeRangeText);
      if (bubbleSizeRange) {
        spec.bubbleSizeSource = {
          range: bubbleSizeRange,
          sheetId: series.bubbleSizeSheetId,
        };
      }
      return spec;
    });

  const dispatchSeriesSpecs = (
    specs: ChartSeriesSpec[],
    categoryRange: SelectionRange | undefined,
  ): boolean => actions.setDataConfiguration(activeViewModel.objectId, specs, categoryRange);
  const currentCategoryRange = (): SelectionRange | undefined =>
    activeViewModel.categoryRange ?? undefined;

  const modelRangeText = (target: RangeEditTarget): string => {
    switch (target.kind) {
      case "source":
        return activeViewModel.sourceRangeText;
      case "category":
        return activeViewModel.categoryRangeText;
      case "values":
        return target.seriesIndex === "new"
          ? pending?.valuesText ?? ""
          : activeViewModel.series[target.seriesIndex]?.valuesRangeText ?? "";
      case "xValues":
        return activeViewModel.series[target.seriesIndex]?.xValuesRangeText ?? "";
      case "bubbleSizes":
        return activeViewModel.series[target.seriesIndex]?.bubbleSizeRangeText ?? "";
      case "nameCell":
        return activeViewModel.series[target.seriesIndex]?.nameRangeText ?? "";
    }
  };

  const commitRangeEdit = (edit: RangeEdit): boolean => {
    const fail = () => {
      setRangeEdit({ ...edit, invalid: true });
      return false;
    };
    const succeed = () => {
      selectionBaselineRef.current = null;
      pickDirtyRef.current = false;
      setRangeEdit(null);
      return true;
    };

    const raw = edit.text.trim();
    switch (edit.target.kind) {
      case "source": {
        const range = actions.parseSourceRangeText(raw);
        if (!range) return fail();
        return actions.setSourceRange(activeViewModel.objectId, range) ? succeed() : fail();
      }
      case "category": {
        if (!raw) {
          return dispatchSeriesSpecs(buildSeriesSpecs(activeViewModel), undefined)
            ? succeed()
            : fail();
        }
        const range = actions.parseSourceRangeText(raw);
        if (!range || !isOneDimensionalRange(range)) return fail();
        return dispatchSeriesSpecs(buildSeriesSpecs(activeViewModel), range) ? succeed() : fail();
      }
      case "values": {
        const range = actions.parseSourceRangeText(raw);
        if (!range || !isOneDimensionalRange(range)) return fail();
        const specs = buildSeriesSpecs(activeViewModel);
        if (edit.target.seriesIndex === "new") {
          const spec: ChartSeriesSpec = {
            color: pending?.color ?? activeViewModel.seriesColorPalette[0] ?? "#4285f4",
            valuesSource: {
              range,
              sheetId: edit.pickedSheetId
                ?? activeViewModel.sourceSheetId
                ?? activeViewModel.activeSheetId,
            },
          };
          const name = pending?.name.trim();
          if (name) spec.name = name;
          specs.push(spec);
          if (!dispatchSeriesSpecs(specs, currentCategoryRange())) return fail();
          setPending(null);
          setExpandedSeries(activeViewModel.series.length);
          return succeed();
        }
        const existing = activeViewModel.series[edit.target.seriesIndex];
        if (!existing) return fail();
        const spec = { ...specs[edit.target.seriesIndex] };
        delete spec.sourceIndex;
        spec.valuesSource = {
          range,
          sheetId: edit.pickedSheetId ?? existing.valuesSheetId,
        };
        specs[edit.target.seriesIndex] = spec;
        return dispatchSeriesSpecs(specs, currentCategoryRange()) ? succeed() : fail();
      }
      case "xValues":
      case "bubbleSizes": {
        const range = raw ? actions.parseSourceRangeText(raw) : null;
        if (raw && (!range || !isOneDimensionalRange(range))) return fail();
        const existing = activeViewModel.series[edit.target.seriesIndex];
        if (!existing) return fail();
        const specs = buildSeriesSpecs(activeViewModel);
        const spec = { ...specs[edit.target.seriesIndex] };
        if (edit.target.kind === "xValues") {
          spec.xValuesSource = range
            ? {
                range,
                sheetId: edit.pickedSheetId ?? existing.xValuesSheetId,
              }
            : undefined;
        } else {
          spec.bubbleSizeSource = range
            ? {
                range,
                sheetId: edit.pickedSheetId ?? existing.bubbleSizeSheetId,
              }
            : undefined;
        }
        specs[edit.target.seriesIndex] = spec;
        return dispatchSeriesSpecs(specs, currentCategoryRange()) ? succeed() : fail();
      }
      case "nameCell": {
        const range = actions.parseSourceRangeText(raw);
        if (!range) return fail();
        const existing = activeViewModel.series[edit.target.seriesIndex];
        if (!existing) return fail();
        const specs = buildSeriesSpecs(activeViewModel);
        const spec = { ...specs[edit.target.seriesIndex] };
        delete spec.name;
        spec.nameSource = {
          cell: { ...range.start },
          sheetId: edit.pickedSheetId ?? existing.nameSheetId,
        };
        specs[edit.target.seriesIndex] = spec;
        return dispatchSeriesSpecs(specs, currentCategoryRange()) ? succeed() : fail();
      }
    }
  };

  const cancelRangeEdit = () => {
    selectionBaselineRef.current = null;
    pickDirtyRef.current = false;
    setRangeEdit(null);
    if (!viewModel && lastViewModel) {
      actions.selectObject(lastViewModel.objectId);
    }
  };

  const startRangeEdit = (target: RangeEditTarget, picking: boolean) => {
    if (rangeEdit && !targetsEqual(rangeEdit.target, target)
      && rangeEdit.text !== modelRangeText(rangeEdit.target)) {
      commitRangeEdit(rangeEdit);
    }
    setLastViewModel(activeViewModel);
    selectionBaselineRef.current = getSelectionSnapshotKey(
      selection.activeSheetId,
      selection.selectionRanges,
    );
    pickDirtyRef.current = false;
    setRangeEdit({
      invalid: false,
      pickedSheetId: null,
      picking,
      target,
      text: modelRangeText(target),
    });
  };

  const togglePicking = (target: RangeEditTarget) => {
    if (rangeEdit && targetsEqual(rangeEdit.target, target)) {
      if (rangeEdit.picking) {
        if (rangeEdit.text !== modelRangeText(target)) {
          commitRangeEdit(rangeEdit);
        } else {
          cancelRangeEdit();
        }
        return;
      }
      selectionBaselineRef.current = getSelectionSnapshotKey(
        selection.activeSheetId,
        selection.selectionRanges,
      );
      pickDirtyRef.current = false;
      setRangeEdit({ ...rangeEdit, picking: true });
      return;
    }
    const lastCommit = lastPickCommitRef.current;
    if (
      lastCommit
      && lastCommit.targetKey === JSON.stringify(target)
      && Date.now() - lastCommit.time < 500
    ) {
      lastPickCommitRef.current = null;
      return;
    }
    startRangeEdit(target, true);
  };

  const changeRangeText = (target: RangeEditTarget, text: string) => {
    setRangeEdit((current) => (
      current && targetsEqual(current.target, target)
        ? { ...current, invalid: false, text }
        : { invalid: false, pickedSheetId: null, picking: false, target, text }
    ));
    if (target.kind === "values" && target.seriesIndex === "new") {
      setPending((current) => (current ? { ...current, valuesText: text } : current));
    }
  };

  const getRangeEditFor = (target: RangeEditTarget): RangeEdit | null =>
    rangeEdit && targetsEqual(rangeEdit.target, target) ? rangeEdit : null;

  const handleRangeBlur = (target: RangeEditTarget) => {
    const edit = getRangeEditFor(target);
    if (!edit || edit.picking) return;
    if (edit.text !== modelRangeText(target)) {
      commitRangeEdit(edit);
    } else {
      cancelRangeEdit();
    }
  };

  commitPickedRef.current = () => {
    if (!rangeEdit?.picking) return;
    const snapshot = actions.getCurrentSelection();
    if (snapshot.activeSheetId !== activeViewModel.activeSheetId) return;
    if (snapshot.selectionRanges.length !== 1) return;
    const selectionKey = getSelectionSnapshotKey(snapshot.activeSheetId, snapshot.selectionRanges);
    if (!pickDirtyRef.current && selectionBaselineRef.current === selectionKey) return;
    const range = snapshot.selectionRanges[0];
    if (!range) return;
    selectionBaselineRef.current = selectionKey;
    pickDirtyRef.current = false;
    if (commitRangeEdit({
      ...rangeEdit,
      pickedSheetId: snapshot.activeSheetId,
      text: actions.formatSourceRange(range),
    })) {
      // The release may also be a click on this field's pick button; remember
      // the commit so that click doesn't immediately re-arm picking.
      lastPickCommitRef.current = {
        targetKey: JSON.stringify(rangeEdit.target),
        time: Date.now(),
      };
    }
  };
  cancelRangeEditRef.current = cancelRangeEdit;
  startRangeEditRef.current = startRangeEdit;

  const commitTitle = () => {
    if (titleDraft !== activeViewModel.title) {
      actions.setTitle(activeViewModel.objectId, titleDraft);
    }
  };
  const handleTitleKeyDown = (event: ReactKeyboardEvent<HTMLInputElement>) => {
    if (event.key !== "Enter") return;
    event.preventDefault();
    commitTitle();
  };
  const closePanel = (event: MouseEvent<HTMLButtonElement>) => {
    actions.clearSourceHighlight();
    actions.close();
    returnFocusToGrid(event.currentTarget);
  };

  const moveSeries = (index: number, direction: -1 | 1) => {
    const target = index + direction;
    if (target < 0 || target >= activeViewModel.series.length) return;
    const specs = buildSeriesSpecs(activeViewModel);
    [specs[index], specs[target]] = [specs[target]!, specs[index]!];
    if (dispatchSeriesSpecs(specs, currentCategoryRange()) && expandedSeries === index) {
      setExpandedSeries(target);
    }
  };
  const removeSeries = (index: number) => {
    if (activeViewModel.series.length <= 1) return;
    const specs = buildSeriesSpecs(activeViewModel).filter((_, candidate) => candidate !== index);
    if (dispatchSeriesSpecs(specs, currentCategoryRange()) && expandedSeries === index) {
      setExpandedSeries(null);
    }
  };
  const commitSeriesName = (index: number, text: string) => {
    const series = activeViewModel.series[index];
    setNameDraft(null);
    if (!series) return;
    const trimmed = text.trim();
    if (trimmed === series.name) return;
    const specs = buildSeriesSpecs(activeViewModel);
    const spec = { ...specs[index] };
    delete spec.nameSource;
    if (trimmed) {
      spec.name = trimmed;
    } else {
      delete spec.name;
    }
    specs[index] = spec;
    dispatchSeriesSpecs(specs, currentCategoryRange());
  };
  const resetSeriesName = (index: number) => {
    const specs = buildSeriesSpecs(activeViewModel);
    const spec = { ...specs[index] };
    delete spec.name;
    delete spec.nameSource;
    specs[index] = spec;
    setNameDraft(null);
    dispatchSeriesSpecs(specs, currentCategoryRange());
  };
  const addSeries = () => {
    const color = activeViewModel.seriesColorPalette[
      activeViewModel.series.length % activeViewModel.seriesColorPalette.length
    ] ?? "#4285f4";
    setPending({
      color,
      name: t("chartEditor.newSeriesName", { index: activeViewModel.series.length + 1 }),
      valuesText: "",
    });
    setExpandedSeries("new");
    startRangeEdit({ kind: "values", seriesIndex: "new" }, true);
  };
  const removePendingSeries = () => {
    setPending(null);
    if (expandedSeries === "new") setExpandedSeries(null);
    if (rangeEdit?.target.kind === "values" && rangeEdit.target.seriesIndex === "new") {
      cancelRangeEdit();
    }
  };

  const rangeFieldHandlers = (target: RangeEditTarget) => ({
    onBlur: () => handleRangeBlur(target),
    onChangeText: (text: string) => changeRangeText(target, text),
    onEnter: () => {
      const edit = getRangeEditFor(target);
      if (edit) commitRangeEdit(edit);
    },
    onEscape: cancelRangeEdit,
    onFocus: () => {
      if (!getRangeEditFor(target)) startRangeEdit(target, false);
    },
    onPickToggle: () => togglePicking(target),
  });

  const sourceEdit = getRangeEditFor({ kind: "source" });
  const categoryEdit = getRangeEditFor({ kind: "category" });
  const invalidRangeMessage = t("chartEditor.invalidSeriesValues");
  const rangeTextLength = (text: string): number | null => {
    const range = actions.parseSourceRangeText(text);
    if (!range) return null;
    const rowCount = Math.abs(range.end.row - range.start.row) + 1;
    const colCount = Math.abs(range.end.col - range.start.col) + 1;
    return Math.max(rowCount, colCount);
  };
  const countMismatchHint = (text: string): string | null => {
    const length = rangeTextLength(text);
    return length !== null && length !== activeViewModel.categoryCount
      ? t("chartEditor.rangeCountMismatch", {
          count: length,
          expected: activeViewModel.categoryCount,
        })
      : null;
  };
  const setChartOption = (spec: {
    dataLabels?: boolean;
    showCategoryAxis?: boolean;
    showGridlines?: boolean;
    showTitle?: boolean;
    showValueAxis?: boolean;
  }) => actions.updateSpec(activeViewModel.objectId, spec);

  const updateSource = (source: ChartDataSource) =>
    actions.updateSource(activeViewModel.objectId, source);
  const sourceOrientation = activeViewModel.sourceOrientation ?? "columns";
  const activeTableSource = activeViewModel.tableSourceOptions.find(
    (option) => option.id === activeViewModel.sourceTableId,
  );
  const changeSourceKind = (kind: ChartDataSource["kind"]) => {
    if (kind === "range") {
      const selectedRange = actions.getCurrentSelection().selectionRanges[0];
      if (selectedRange) {
        actions.setSourceRange(activeViewModel.objectId, selectedRange);
      }
      return;
    }
    if (kind === "table") {
      const table = activeViewModel.tableSourceOptions[0];
      if (!table) return;
      updateSource({
        kind: "table",
        orientation: sourceOrientation,
        tableId: table.id,
      });
      return;
    }
    const namedRange = activeViewModel.namedRangeSourceOptions[0];
    if (!namedRange) return;
    updateSource({
      kind: "namedRange",
      name: namedRange.name,
      orientation: sourceOrientation,
    });
  };
  const updateTableSource = (
    tableId: string,
    columnIds?: string[],
    includeTotals: boolean = activeViewModel.sourceIncludeTotals,
  ) => {
    updateSource({
      kind: "table",
      tableId,
      ...(columnIds ? { columnIds } : {}),
      ...(includeTotals ? { includeTotals: true } : {}),
      orientation: sourceOrientation,
    });
  };
  const toggleTableColumn = (columnId: string, checked: boolean) => {
    if (!activeTableSource) return;
    const selected = new Set(activeViewModel.sourceTableColumnIds);
    if (checked) {
      selected.add(columnId);
    } else {
      selected.delete(columnId);
    }
    if (selected.size === 0) return;
    const allColumnIds = activeTableSource.columns.map((column) => column.id);
    const ordered = allColumnIds.filter((id) => selected.has(id));
    updateTableSource(
      activeTableSource.id,
      ordered.length === allColumnIds.length ? undefined : ordered,
    );
  };
  const updateSeriesOption = (
    index: number,
    option: "axisGroup" | "chartType",
    value: ChartAxisGroup | ChartType | undefined,
  ) => {
    const specs = buildSeriesSpecs(activeViewModel);
    const spec = { ...specs[index] };
    if (!spec) return;
    if (option === "axisGroup") {
      spec.axisGroup = value === "secondary" ? "secondary" : undefined;
    } else {
      spec.chartType = value as ChartType | undefined;
      if (value === "scatter") spec.axisGroup = "secondary";
    }
    specs[index] = spec;
    dispatchSeriesSpecs(specs, currentCategoryRange());
  };
  const updateLegend = (patch: Partial<ChartLegendSpec>) => actions.updateSpec(
    activeViewModel.objectId,
    { legend: { ...activeViewModel.legend, ...patch } },
  );
  const updateDataLabelOptions = (patch: Partial<ChartDataLabelsSpec>) => actions.updateSpec(
    activeViewModel.objectId,
    { dataLabelOptions: { ...activeViewModel.dataLabelOptions, ...patch } },
  );
  const updateDataOptions = (patch: Partial<ChartDataOptions>) => actions.updateSpec(
    activeViewModel.objectId,
    { dataOptions: { ...activeViewModel.dataOptions, ...patch } },
  );
  const updatePrimaryValueAxis = (patch: Partial<ChartAxisSpec>) => actions.updateSpec(
    activeViewModel.objectId,
    {
      axes: {
        ...activeViewModel.axes,
        primaryValue: {
          ...activeViewModel.axes.primaryValue,
          ...patch,
        },
      },
    },
  );
  const updateSecondaryValueAxis = (patch: Partial<ChartAxisSpec>) => actions.updateSpec(
    activeViewModel.objectId,
    {
      axes: {
        ...activeViewModel.axes,
        secondaryValue: {
          ...activeViewModel.axes.secondaryValue,
          ...patch,
        },
      },
    },
  );
  const updatePrimaryCategoryAxis = (patch: Partial<ChartAxisSpec>) => actions.updateSpec(
    activeViewModel.objectId,
    {
      axes: {
        ...activeViewModel.axes,
        primaryCategory: {
          ...activeViewModel.axes.primaryCategory,
          ...patch,
        },
      },
    },
  );
  const updateSecondaryCategoryAxis = (patch: Partial<ChartAxisSpec>) => actions.updateSpec(
    activeViewModel.objectId,
    {
      axes: {
        ...activeViewModel.axes,
        secondaryCategory: {
          ...activeViewModel.axes.secondaryCategory,
          position: activeViewModel.chartType === "bar" ? "right" : "top",
          ...patch,
        },
      },
    },
  );
  const setSecondaryCategoryAxisVisible = (visible: boolean) => actions.updateSpec(
    activeViewModel.objectId,
    {
      axes: {
        ...activeViewModel.axes,
        secondaryCategory: visible
          ? {
              ...activeViewModel.axes.secondaryCategory,
              position: activeViewModel.chartType === "bar" ? "right" : "top",
            }
          : undefined,
      },
    },
  );
  const activePalettePreset = getChartPalettePresetId(activeViewModel.style.palette);
  const hasSecondarySeries = activeViewModel.series.some(
    (series) => series.axisGroup === "secondary",
  );
  const hasSecondaryCategoryAxis = activeViewModel.axes.secondaryCategory !== undefined;
  const hasScatterSeries = activeViewModel.series.some(
    (series) => series.chartTypeOverride === "scatter",
  );
  const hasNumericPrimaryXAxis = activeViewModel.chartType === "scatter";

  return (
    <aside
      role="complementary"
      aria-label={t("chartEditor.title")}
      data-testid="chart-editor-panel"
      className="flex w-[300px] shrink-0 flex-col border-l border-gray-300 bg-white"
    >
      <div className="flex h-[45px] shrink-0 items-center justify-between border-b border-gray-200 px-4">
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

        <div className="flex flex-col gap-2">
          <span className="text-[12px] font-medium text-gray-700">
            {t("chartEditor.dataSource")}
          </span>
          <select
            className="h-8 rounded-md border border-gray-300 bg-white px-2 text-[13px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
            data-testid="chart-editor-source-kind-select"
            value={activeViewModel.sourceKind ?? "range"}
            onChange={(event) =>
              changeSourceKind(event.target.value as ChartDataSource["kind"])}
          >
            <option value="range">{t("chartEditor.source.range")}</option>
            <option
              value="table"
              disabled={activeViewModel.tableSourceOptions.length === 0}
            >
              {t("chartEditor.source.table")}
            </option>
            <option
              value="namedRange"
              disabled={activeViewModel.namedRangeSourceOptions.length === 0}
            >
              {t("chartEditor.source.namedRange")}
            </option>
          </select>
          {activeViewModel.sourceKind === "table" ? (
            <div className="flex flex-col gap-2 rounded-md border border-gray-200 bg-gray-50 p-2">
              <label className="flex flex-col gap-1">
                <span className="text-[11px] font-medium text-gray-600">
                  {t("chartEditor.table")}
                </span>
                <select
                  className="h-8 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
                  data-testid="chart-editor-source-table-select"
                  value={activeViewModel.sourceTableId ?? ""}
                  onChange={(event) => updateTableSource(event.target.value, undefined, false)}
                >
                  {activeViewModel.tableSourceOptions.map((option) => (
                    <option key={option.id} value={option.id}>
                      {option.name} · {option.sheetName}
                    </option>
                  ))}
                </select>
              </label>
              {activeTableSource ? (
                <fieldset className="flex flex-col gap-1">
                  <legend className="mb-0.5 text-[11px] font-medium text-gray-600">
                    {t("chartEditor.tableColumns")}
                  </legend>
                  {activeTableSource.columns.map((column) => (
                    <label
                      key={column.id}
                      className="flex items-center justify-between gap-2 text-[12px] text-gray-700"
                    >
                      <span className="truncate">{column.name}</span>
                      <input
                        type="checkbox"
                        className="h-4 w-4 rounded border-gray-300 text-blue-600 focus:ring-blue-600"
                        data-testid={`chart-editor-source-table-column-${column.id}`}
                        checked={activeViewModel.sourceTableColumnIds.includes(column.id)}
                        onChange={(event) => toggleTableColumn(column.id, event.target.checked)}
                      />
                    </label>
                  ))}
                </fieldset>
              ) : null}
              {activeTableSource?.showTotals ? (
                <ChartOptionToggle
                  checked={activeViewModel.sourceIncludeTotals}
                  label={t("chartEditor.includeTotals")}
                  testId="chart-editor-source-table-totals"
                  onChange={(checked) => updateTableSource(
                    activeTableSource.id,
                    activeViewModel.sourceTableColumnIds.length
                      === activeTableSource.columns.length
                      ? undefined
                      : [...activeViewModel.sourceTableColumnIds],
                    checked,
                  )}
                />
              ) : null}
            </div>
          ) : activeViewModel.sourceKind === "namedRange" ? (
            <label className="flex flex-col gap-1">
              <span className="text-[11px] font-medium text-gray-600">
                {t("chartEditor.namedRange")}
              </span>
              <select
                className="h-8 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
                data-testid="chart-editor-source-named-range-select"
                value={activeViewModel.sourceNamedRangeName ?? ""}
                onChange={(event) => updateSource({
                  kind: "namedRange",
                  name: event.target.value,
                  orientation: sourceOrientation,
                })}
              >
                {activeViewModel.namedRangeSourceOptions.map((option) => (
                  <option key={option.name} value={option.name}>
                    {option.name} · {option.sheetName}
                  </option>
                ))}
              </select>
            </label>
          ) : (
            <ChartRangeField
              ariaLabel={t("chartEditor.dataRange")}
              errorMessage={sourceEdit?.invalid ? t("chartEditor.invalidDataRange") : null}
              hint={sourceEdit?.picking ? t("chartEditor.pickingHint") : null}
              inputTestId="chart-editor-source-range-input"
              invalid={Boolean(sourceEdit?.invalid)}
              pickLabel={t("chartEditor.pickSourceRange")}
              pickTestId="chart-editor-source-pick"
              picking={Boolean(sourceEdit?.picking)}
              value={sourceEdit?.text ?? activeViewModel.sourceRangeText}
              doneLabel={t("chartEditor.donePicking")}
              {...rangeFieldHandlers({ kind: "source" })}
            />
          )}
        </div>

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

        {activeViewModel.series.length > 0 ? (
          <div className="flex flex-col gap-1.5">
            <div className="flex items-center justify-between gap-2">
              <span className="text-[12px] font-medium text-gray-700">
                {t("chartEditor.xAxisLabels")}
              </span>
              {activeViewModel.categoryRangeText ? (
                <button
                  type="button"
                  className="shrink-0 text-[11px] font-medium text-blue-700 hover:underline"
                  data-testid="chart-editor-category-automatic"
                  onClick={() => dispatchSeriesSpecs(buildSeriesSpecs(activeViewModel), undefined)}
                >
                  {t("chartEditor.useAutomaticCategories")}
                </button>
              ) : null}
            </div>
            <ChartRangeField
              ariaLabel={t("chartEditor.xAxisLabels")}
              errorMessage={categoryEdit?.invalid
                ? t("chartEditor.invalidCategoryRange")
                : null}
              hint={categoryEdit?.picking
                ? t("chartEditor.pickingHint")
                : countMismatchHint(activeViewModel.categoryRangeText)}
              inputTestId="chart-editor-category-range-input"
              invalid={Boolean(categoryEdit?.invalid)}
              pickLabel={t("chartEditor.pickCategoryRange")}
              pickTestId="chart-editor-category-pick"
              picking={Boolean(categoryEdit?.picking)}
              placeholder={t("chartEditor.automaticCategories")}
              value={categoryEdit?.text ?? activeViewModel.categoryRangeText}
              doneLabel={t("chartEditor.donePicking")}
              {...rangeFieldHandlers({ kind: "category" })}
            />
          </div>
        ) : null}

        {activeViewModel.series.length > 0 || pending ? (
          <section className="flex flex-col gap-2" aria-label={t("chartEditor.series")}>
            <div className="flex items-center justify-between gap-2">
              <div className="text-[12px] font-medium text-gray-700">
                {t("chartEditor.series")}
              </div>
              <button
                type="button"
                className="flex h-7 items-center gap-1 rounded-md border border-gray-300 bg-white px-2 text-[11px] font-medium text-gray-700 hover:bg-gray-50 disabled:cursor-not-allowed disabled:text-gray-400"
                data-testid="chart-editor-series-add"
                disabled={pending !== null}
                onClick={addSeries}
              >
                <AddIcon />
                {t("chartEditor.addSeries")}
              </button>
            </div>
            <div className="flex flex-col gap-1.5">
              {activeViewModel.series.map((series, index) => (
                <ChartSeriesRow
                  key={`${series.index}:${series.name}`}
                  countMismatchHint={countMismatchHint(series.valuesRangeText)}
                  expanded={expandedSeries === index}
                  index={index}
                  invalidRangeMessage={invalidRangeMessage}
                  isFirst={index === 0}
                  isLast={index === activeViewModel.series.length - 1}
                  nameText={nameDraft?.seriesIndex === index ? nameDraft.text : series.name}
                  rangeEdit={rangeEdit}
                  removable={activeViewModel.series.length > 1}
                  series={series}
                  viewModel={activeViewModel}
                  onAxisGroupChange={(axisGroup) =>
                    updateSeriesOption(index, "axisGroup", axisGroup)}
                  onChartTypeChange={(chartType) =>
                    updateSeriesOption(index, "chartType", chartType)}
                  onColorChange={actions.setSeriesColor}
                  onCommitName={(text) => commitSeriesName(index, text)}
                  onEscapeName={() => setNameDraft(null)}
                  onMove={(direction) => moveSeries(index, direction)}
                  onNameChange={(text) => setNameDraft({ seriesIndex: index, text })}
                  onRememberCustomColor={actions.rememberCustomColor}
                  onRemove={() => removeSeries(index)}
                  onResetName={() => resetSeriesName(index)}
                  onStyleChange={actions.setSeriesStyle}
                  onToggleExpanded={() => setExpandedSeries(
                    expandedSeries === index ? null : index,
                  )}
                  rangeFieldHandlers={rangeFieldHandlers}
                  doneLabel={t("chartEditor.donePicking")}
                  pickingHint={t("chartEditor.pickingHint")}
                />
              ))}
              {pending ? (
                <div
                  className="rounded-md border border-blue-300 bg-blue-50/40"
                  data-testid="chart-editor-series-row-new"
                >
                  <div className="flex items-center gap-1.5 px-2 py-1.5">
                    <span
                      className="h-3 w-3 shrink-0 rounded-[3px]"
                      style={{ backgroundColor: pending.color }}
                    />
                    <span className="min-w-0 flex-1 truncate text-[12px] font-medium text-gray-800">
                      {pending.name}
                    </span>
                    <ChartDataIconButton
                      disabled={false}
                      label={t("chartEditor.removeSeries", { series: pending.name })}
                      onClick={removePendingSeries}
                      testId="chart-editor-series-remove-new"
                    >
                      <DeleteIcon />
                    </ChartDataIconButton>
                  </div>
                  <div className="flex flex-col gap-2 border-t border-blue-200 px-2 py-2">
                    <label className="flex flex-col gap-1">
                      <span className="text-[11px] font-medium text-gray-600">
                        {t("chartEditor.seriesNameLabel")}
                      </span>
                      <input
                        type="text"
                        className="h-8 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
                        data-testid="chart-editor-series-name-new"
                        value={pending.name}
                        onChange={(event) => {
                          const name = event.target.value;
                          setPending((current) => (current ? { ...current, name } : current));
                        }}
                      />
                    </label>
                    <div className="flex flex-col gap-1">
                      <span className="text-[11px] font-medium text-gray-600">
                        {t("chartEditor.seriesValues")}
                      </span>
                      <ChartRangeField
                        ariaLabel={t("chartEditor.seriesValues")}
                        errorMessage={rangeEdit?.invalid
                          && rangeEdit.target.kind === "values"
                          && rangeEdit.target.seriesIndex === "new"
                          ? invalidRangeMessage
                          : null}
                        hint={rangeEdit?.picking
                          && rangeEdit.target.kind === "values"
                          && rangeEdit.target.seriesIndex === "new"
                          ? t("chartEditor.pickingHint")
                          : t("chartEditor.pendingSeriesHint")}
                        inputTestId="chart-editor-series-values-new"
                        invalid={Boolean(rangeEdit?.invalid
                          && rangeEdit.target.kind === "values"
                          && rangeEdit.target.seriesIndex === "new")}
                        pickLabel={t("chartEditor.pickSeriesValues", { series: pending.name })}
                        pickTestId="chart-editor-series-values-pick-new"
                        picking={Boolean(rangeEdit?.picking
                          && rangeEdit.target.kind === "values"
                          && rangeEdit.target.seriesIndex === "new")}
                        value={rangeEdit?.target.kind === "values"
                          && rangeEdit.target.seriesIndex === "new"
                          ? rangeEdit.text
                          : pending.valuesText}
                        doneLabel={t("chartEditor.donePicking")}
                        {...rangeFieldHandlers({ kind: "values", seriesIndex: "new" })}
                      />
                    </div>
                  </div>
                </div>
              ) : null}
            </div>
          </section>
        ) : null}

        {activeViewModel.categoryItems.length > 0 ? (
          <section className="flex flex-col gap-2" aria-label={t("chartEditor.sliceColors")}>
            <div className="text-[12px] font-medium text-gray-700">
              {t("chartEditor.sliceColors")}
            </div>
            <div className="flex flex-col gap-1.5">
              {activeViewModel.categoryItems.map((category) => (
                <div
                  key={`${category.index}:${category.name}`}
                  className="flex items-center gap-1.5 rounded-md border border-gray-200 bg-gray-50 px-2 py-1"
                  data-testid={`chart-editor-category-color-row-${category.index}`}
                >
                  <span
                    className="h-3 w-3 shrink-0 rounded-[3px]"
                    style={{ backgroundColor: category.color }}
                  />
                  <span
                    className="min-w-0 flex-1 truncate text-[12px] font-medium text-gray-800"
                    title={category.name}
                  >
                    {category.name}
                  </span>
                  <ColorPickerButton
                    title={t("chartEditor.sliceColor", { category: category.name })}
                    menuLabel={t("chartEditor.sliceColorOptions", { category: category.name })}
                    getSwatchAriaLabel={(color) =>
                      t("chartEditor.useSliceColor", { category: category.name, color })}
                    moreColorsInputLabel={t("chartEditor.sliceColorMoreColors", {
                      category: category.name,
                    })}
                    moreColorsLabel={t("toolbar.moreColors")}
                    customColorsLabel={t("toolbar.customColors")}
                    resetLabel={t("toolbar.reset")}
                    moreColorsInputTestId={`chart-category-color-more-input-${category.index}`}
                    color={category.color}
                    defaultColor={category.color}
                    customColors={activeViewModel.customColors}
                    placement="top"
                    icon={<ChartSeriesColorIcon color={category.color} />}
                    onChange={(color) =>
                      actions.setCategoryColor(activeViewModel.objectId, category.index, color)}
                    onRememberCustomColor={(color) => {
                      actions.rememberCustomColor(color);
                    }}
                  />
                </div>
              ))}
            </div>
          </section>
        ) : null}

        <section className="flex flex-col gap-2" aria-label={t("chartEditor.options")}>
          <div className="text-[12px] font-medium text-gray-700">
            {t("chartEditor.options")}
          </div>
          <ChartOptionToggle
            checked={activeViewModel.showTitle}
            label={t("chartEditor.showTitle")}
            testId="chart-editor-title-toggle"
            onChange={(checked) => setChartOption({ showTitle: checked })}
          />
          <ChartOptionToggle
            checked={activeViewModel.showLegend}
            label={t("chartEditor.legend")}
            testId="chart-editor-legend-toggle"
            onChange={(checked) => actions.setLegendVisible(activeViewModel.objectId, checked)}
          />
          <ChartOptionToggle
            checked={activeViewModel.dataLabels}
            label={t("chartEditor.dataLabels")}
            testId="chart-editor-data-labels-toggle"
            onChange={(checked) => setChartOption({ dataLabels: checked })}
          />
          <ChartOptionToggle
            checked={activeViewModel.showGridlines}
            label={t("chartEditor.gridlines")}
            testId="chart-editor-gridlines-toggle"
            onChange={(checked) => setChartOption({ showGridlines: checked })}
          />
          <ChartOptionToggle
            checked={activeViewModel.showCategoryAxis}
            label={t("chartEditor.categoryAxis")}
            testId="chart-editor-category-axis-toggle"
            onChange={(checked) => setChartOption({ showCategoryAxis: checked })}
          />
          <ChartOptionToggle
            checked={activeViewModel.showValueAxis}
            label={t("chartEditor.valueAxis")}
            testId="chart-editor-value-axis-toggle"
            onChange={(checked) => setChartOption({ showValueAxis: checked })}
          />
        </section>

        <ChartEditorDetails
          label={t("chartEditor.legendAndLabels")}
          testId="chart-editor-legend-label-options"
        >
          <label className="flex flex-col gap-1">
            <span className="text-[11px] font-medium text-gray-600">
              {t("chartEditor.legendPosition")}
            </span>
            <select
              className="h-8 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
              data-testid="chart-editor-legend-position"
              value={activeViewModel.legend.position ?? "right"}
              onChange={(event) => updateLegend({
                position: event.target.value as ChartLegendSpec["position"],
              })}
            >
              <option value="right">{t("chartEditor.position.right")}</option>
              <option value="left">{t("chartEditor.position.left")}</option>
              <option value="top">{t("chartEditor.position.top")}</option>
              <option value="bottom">{t("chartEditor.position.bottom")}</option>
              <option value="topRight">{t("chartEditor.position.topRight")}</option>
            </select>
          </label>
          <ChartOptionToggle
            checked={activeViewModel.legend.overlay ?? false}
            label={t("chartEditor.overlay")}
            testId="chart-editor-legend-overlay"
            onChange={(checked) => updateLegend({ overlay: checked })}
          />
          <div className="border-t border-gray-200 pt-2">
            <div className="mb-2 text-[11px] font-semibold text-gray-600">
              {t("chartEditor.labelContents")}
            </div>
            <div className="flex flex-col gap-2">
              <ChartOptionToggle
                checked={activeViewModel.dataLabelOptions.showValue ?? true}
                label={t("chartEditor.labelValue")}
                testId="chart-editor-label-value"
                onChange={(checked) => updateDataLabelOptions({ showValue: checked })}
              />
              <ChartOptionToggle
                checked={activeViewModel.dataLabelOptions.showCategoryName ?? false}
                label={t("chartEditor.labelCategory")}
                testId="chart-editor-label-category"
                onChange={(checked) => updateDataLabelOptions({ showCategoryName: checked })}
              />
              <ChartOptionToggle
                checked={activeViewModel.dataLabelOptions.showSeriesName ?? false}
                label={t("chartEditor.labelSeries")}
                testId="chart-editor-label-series"
                onChange={(checked) => updateDataLabelOptions({ showSeriesName: checked })}
              />
              <ChartOptionToggle
                checked={activeViewModel.dataLabelOptions.showPercentage ?? false}
                label={t("chartEditor.labelPercentage")}
                testId="chart-editor-label-percentage"
                onChange={(checked) => updateDataLabelOptions({ showPercentage: checked })}
              />
              <ChartOptionToggle
                checked={activeViewModel.dataLabelOptions.showLegendKey ?? false}
                label={t("chartEditor.labelLegendKey")}
                testId="chart-editor-label-legend-key"
                onChange={(checked) => updateDataLabelOptions({ showLegendKey: checked })}
              />
            </div>
          </div>
          <label className="flex flex-col gap-1">
            <span className="text-[11px] font-medium text-gray-600">
              {t("chartEditor.labelPosition")}
            </span>
            <select
              className="h-8 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
              data-testid="chart-editor-label-position"
              value={activeViewModel.dataLabelOptions.position ?? "auto"}
              onChange={(event) => updateDataLabelOptions({
                position: event.target.value as ChartDataLabelsSpec["position"],
              })}
            >
              <option value="auto">{t("chartEditor.labelPosition.auto")}</option>
              <option value="bestFit">{t("chartEditor.labelPosition.bestFit")}</option>
              <option value="callout">{t("chartEditor.labelPosition.callout")}</option>
              <option value="center">{t("chartEditor.labelPosition.center")}</option>
              <option value="insideBase">{t("chartEditor.labelPosition.insideBase")}</option>
              <option value="insideEnd">{t("chartEditor.labelPosition.insideEnd")}</option>
              <option value="outsideEnd">{t("chartEditor.labelPosition.outsideEnd")}</option>
            </select>
          </label>
          <label className="flex flex-col gap-1">
            <span className="text-[11px] font-medium text-gray-600">
              {t("chartEditor.labelSeparator")}
            </span>
            <input
              type="text"
              className="h-8 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
              data-testid="chart-editor-label-separator"
              defaultValue={(activeViewModel.dataLabelOptions.separator ?? ", ").replace(/\n/g, "\\n")}
              key={activeViewModel.dataLabelOptions.separator ?? "default-separator"}
              onBlur={(event) => updateDataLabelOptions({
                separator: event.target.value.replace(/\\n/g, "\n"),
              })}
              onKeyDown={(event: ReactKeyboardEvent<HTMLInputElement>) => {
                if (event.key === "Enter") event.currentTarget.blur();
              }}
            />
          </label>
          <label className="flex flex-col gap-1">
            <span className="text-[11px] font-medium text-gray-600">
              {t("chartEditor.labelNumberFormat")}
            </span>
            <input
              type="text"
              className="h-8 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
              data-testid="chart-editor-label-number-format"
              defaultValue={activeViewModel.dataLabelOptions.numberFormat ?? ""}
              key={activeViewModel.dataLabelOptions.numberFormat ?? "automatic"}
              placeholder={t("chartEditor.automatic")}
              onBlur={(event) => updateDataLabelOptions({
                numberFormat: event.target.value.trim() || undefined,
              })}
              onKeyDown={(event: ReactKeyboardEvent<HTMLInputElement>) => {
                if (event.key === "Enter") event.currentTarget.blur();
              }}
            />
          </label>
        </ChartEditorDetails>

        <ChartEditorDetails
          label={t("chartEditor.axisOptions")}
          testId="chart-editor-axis-options"
        >
          <div className="grid grid-cols-2 gap-2">
            <ChartOptionalNumberField
              label={t("chartEditor.axisMinimum")}
              testId="chart-editor-axis-minimum"
              value={activeViewModel.axes.primaryValue?.minimum}
              onCommit={(minimum) => updatePrimaryValueAxis({ minimum })}
            />
            <ChartOptionalNumberField
              label={t("chartEditor.axisMaximum")}
              testId="chart-editor-axis-maximum"
              value={activeViewModel.axes.primaryValue?.maximum}
              onCommit={(maximum) => updatePrimaryValueAxis({ maximum })}
            />
            <ChartOptionalNumberField
              label={t("chartEditor.axisMajorUnit")}
              min={0}
              testId="chart-editor-axis-major-unit"
              value={activeViewModel.axes.primaryValue?.majorUnit}
              onCommit={(majorUnit) => updatePrimaryValueAxis({ majorUnit })}
            />
            <ChartOptionalNumberField
              label={t("chartEditor.labelRotation")}
              max={90}
              min={-90}
              testId="chart-editor-axis-label-rotation"
              value={activeViewModel.axes.primaryCategory?.labelRotation}
              onCommit={(labelRotation) => updatePrimaryCategoryAxis({ labelRotation })}
            />
          </div>
          <ChartValueAxisAdvancedOptions
            axis={activeViewModel.axes.primaryValue}
            testIdPrefix="chart-editor-axis"
            onUpdate={updatePrimaryValueAxis}
          />
          <ChartOptionToggle
            checked={activeViewModel.axes.primaryCategory?.reverse ?? false}
            label={t("chartEditor.categoriesReverseOrder")}
            testId="chart-editor-category-axis-reverse"
            onChange={(checked) => updatePrimaryCategoryAxis({ reverse: checked })}
          />
          {hasNumericPrimaryXAxis ? (
            <div className="flex flex-col gap-2 border-t border-gray-200 pt-2">
              <div className="text-[11px] font-semibold text-gray-700">
                {t("chartEditor.xAxisLabels")}
              </div>
              <div className="grid grid-cols-2 gap-2">
                <ChartOptionalNumberField
                  label={t("chartEditor.axisMinimum")}
                  testId="chart-editor-primary-x-axis-minimum"
                  value={activeViewModel.axes.primaryCategory?.minimum}
                  onCommit={(minimum) => updatePrimaryCategoryAxis({ minimum })}
                />
                <ChartOptionalNumberField
                  label={t("chartEditor.axisMaximum")}
                  testId="chart-editor-primary-x-axis-maximum"
                  value={activeViewModel.axes.primaryCategory?.maximum}
                  onCommit={(maximum) => updatePrimaryCategoryAxis({ maximum })}
                />
                <ChartOptionalNumberField
                  label={t("chartEditor.axisMajorUnit")}
                  min={0}
                  testId="chart-editor-primary-x-axis-major-unit"
                  value={activeViewModel.axes.primaryCategory?.majorUnit}
                  onCommit={(majorUnit) => updatePrimaryCategoryAxis({ majorUnit })}
                />
              </div>
              <ChartValueAxisAdvancedOptions
                axis={activeViewModel.axes.primaryCategory}
                testIdPrefix="chart-editor-primary-x-axis"
                onUpdate={updatePrimaryCategoryAxis}
              />
            </div>
          ) : null}
          {hasSecondarySeries ? (
            <div className="flex flex-col gap-2 border-t border-gray-200 pt-2">
              <div className="text-[11px] font-semibold text-gray-700">
                {t("chartEditor.secondaryAxis")} · {t("chartEditor.valueAxis")}
              </div>
              <div className="grid grid-cols-2 gap-2">
                <ChartOptionalNumberField
                  label={t("chartEditor.axisMinimum")}
                  testId="chart-editor-secondary-axis-minimum"
                  value={activeViewModel.axes.secondaryValue?.minimum}
                  onCommit={(minimum) => updateSecondaryValueAxis({ minimum })}
                />
                <ChartOptionalNumberField
                  label={t("chartEditor.axisMaximum")}
                  testId="chart-editor-secondary-axis-maximum"
                  value={activeViewModel.axes.secondaryValue?.maximum}
                  onCommit={(maximum) => updateSecondaryValueAxis({ maximum })}
                />
                <ChartOptionalNumberField
                  label={t("chartEditor.axisMajorUnit")}
                  min={0}
                  testId="chart-editor-secondary-axis-major-unit"
                  value={activeViewModel.axes.secondaryValue?.majorUnit}
                  onCommit={(majorUnit) => updateSecondaryValueAxis({ majorUnit })}
                />
              </div>
              <ChartValueAxisAdvancedOptions
                axis={activeViewModel.axes.secondaryValue}
                testIdPrefix="chart-editor-secondary-axis"
                onUpdate={updateSecondaryValueAxis}
              />
              {hasScatterSeries ? (
                <div className="flex flex-col gap-2 border-l-2 border-gray-200 pl-2">
                  <div className="text-[11px] font-semibold text-gray-700">
                    {t("chartEditor.secondaryAxis")} · {t("chartEditor.xAxisLabels")}
                  </div>
                  <div className="grid grid-cols-2 gap-2">
                    <ChartOptionalNumberField
                      label={t("chartEditor.axisMinimum")}
                      testId="chart-editor-secondary-x-axis-minimum"
                      value={activeViewModel.axes.secondaryCategory?.minimum}
                      onCommit={(minimum) => updateSecondaryCategoryAxis({ minimum })}
                    />
                    <ChartOptionalNumberField
                      label={t("chartEditor.axisMaximum")}
                      testId="chart-editor-secondary-x-axis-maximum"
                      value={activeViewModel.axes.secondaryCategory?.maximum}
                      onCommit={(maximum) => updateSecondaryCategoryAxis({ maximum })}
                    />
                    <ChartOptionalNumberField
                      label={t("chartEditor.axisMajorUnit")}
                      min={0}
                      testId="chart-editor-secondary-x-axis-major-unit"
                      value={activeViewModel.axes.secondaryCategory?.majorUnit}
                      onCommit={(majorUnit) => updateSecondaryCategoryAxis({ majorUnit })}
                    />
                  </div>
                  <ChartValueAxisAdvancedOptions
                    axis={activeViewModel.axes.secondaryCategory}
                    testIdPrefix="chart-editor-secondary-x-axis"
                    onUpdate={updateSecondaryCategoryAxis}
                  />
                </div>
              ) : (
                <>
                  <ChartOptionToggle
                    checked={hasSecondaryCategoryAxis}
                    label={t("chartEditor.secondaryCategoryAxis")}
                    testId="chart-editor-secondary-category-axis-toggle"
                    onChange={setSecondaryCategoryAxisVisible}
                  />
                  {hasSecondaryCategoryAxis ? (
                    <div className="flex flex-col gap-2 border-l-2 border-gray-200 pl-2">
                      <ChartOptionalNumberField
                        label={t("chartEditor.labelRotation")}
                        max={90}
                        min={-90}
                        testId="chart-editor-secondary-category-label-rotation"
                        value={activeViewModel.axes.secondaryCategory?.labelRotation}
                        onCommit={(labelRotation) => updateSecondaryCategoryAxis({ labelRotation })}
                      />
                      <ChartOptionToggle
                        checked={activeViewModel.axes.secondaryCategory?.reverse ?? false}
                        label={t("chartEditor.categoriesReverseOrder")}
                        testId="chart-editor-secondary-category-axis-reverse"
                        onChange={(checked) => updateSecondaryCategoryAxis({ reverse: checked })}
                      />
                    </div>
                  ) : null}
                </>
              )}
            </div>
          ) : null}
        </ChartEditorDetails>

        <ChartEditorDetails
          label={t("chartEditor.dataAndStyle")}
          testId="chart-editor-data-style-options"
        >
          <label className="flex flex-col gap-1">
            <span className="text-[11px] font-medium text-gray-600">
              {t("chartEditor.blankCells")}
            </span>
            <select
              className="h-8 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
              data-testid="chart-editor-blank-cell-mode"
              value={activeViewModel.dataOptions.blankCellMode ?? "gap"}
              onChange={(event) => updateDataOptions({
                blankCellMode: event.target.value as ChartBlankCellMode,
              })}
            >
              <option value="gap">{t("chartEditor.blankCells.gap")}</option>
              <option value="zero">{t("chartEditor.blankCells.zero")}</option>
              <option value="connect">{t("chartEditor.blankCells.connect")}</option>
            </select>
          </label>
          <ChartOptionToggle
            checked={activeViewModel.dataOptions.includeHiddenRows ?? true}
            label={t("chartEditor.includeHiddenRows")}
            testId="chart-editor-include-hidden-rows"
            onChange={(checked) => updateDataOptions({ includeHiddenRows: checked })}
          />
          <ChartOptionToggle
            checked={activeViewModel.dataOptions.includeHiddenColumns ?? true}
            label={t("chartEditor.includeHiddenColumns")}
            testId="chart-editor-include-hidden-columns"
            onChange={(checked) => updateDataOptions({ includeHiddenColumns: checked })}
          />
          <ChartOptionToggle
            checked={activeViewModel.dataOptions.includeFilteredRows ?? true}
            label={t("chartEditor.includeFilteredRows")}
            testId="chart-editor-include-filtered-rows"
            onChange={(checked) => updateDataOptions({ includeFilteredRows: checked })}
          />
          <label className="flex flex-col gap-1 border-t border-gray-200 pt-2">
            <span className="text-[11px] font-medium text-gray-600">
              {t("chartEditor.palette")}
            </span>
            <select
              className="h-8 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
              data-testid="chart-editor-palette"
              value={activePalettePreset}
              onChange={(event) => {
                const preset = CHART_PALETTE_PRESETS.find(
                  (candidate) => candidate.id === event.target.value,
                );
                actions.updateSpec(activeViewModel.objectId, {
                  style: {
                    ...activeViewModel.style,
                    palette: preset?.colors ? [...preset.colors] : undefined,
                  },
                });
              }}
            >
              <option value="default">{t("chartEditor.palette.default")}</option>
              <option value="office">{t("chartEditor.palette.office")}</option>
              <option value="earth">{t("chartEditor.palette.earth")}</option>
              <option value="spectrum">{t("chartEditor.palette.spectrum")}</option>
              {activePalettePreset === "custom" ? (
                <option value="custom">{t("chartEditor.palette.custom")}</option>
              ) : null}
            </select>
          </label>
        </ChartEditorDetails>
      </div>
    </aside>
  );
}

function ChartOptionToggle({
  checked,
  label,
  testId,
  onChange,
}: {
  checked: boolean;
  label: string;
  testId: string;
  onChange: (checked: boolean) => void;
}) {
  return (
    <label className="flex items-center justify-between gap-3 text-[13px] text-gray-800">
      <span>{label}</span>
      <input
        type="checkbox"
        className="h-4 w-4 rounded border-gray-300 text-blue-600 focus:ring-blue-600"
        data-testid={testId}
        checked={checked}
        onChange={(event) => onChange(event.target.checked)}
      />
    </label>
  );
}

function ChartValueAxisAdvancedOptions({
  axis,
  testIdPrefix,
  onUpdate,
}: {
  axis: ChartAxisSpec | undefined;
  testIdPrefix: string;
  onUpdate: (patch: Partial<ChartAxisSpec>) => void;
}) {
  const { t } = useUiStrings();
  const crossingMode = typeof axis?.crossesAt === "number"
    ? "custom"
    : axis?.crossesAt ?? "auto";
  return (
    <div className="flex flex-col gap-2">
      <label className="flex flex-col gap-1">
        <span className="text-[11px] font-medium text-gray-600">
          {t("chartEditor.numberFormat")}
        </span>
        <input
          type="text"
          className="h-8 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
          data-testid={`${testIdPrefix}-number-format`}
          defaultValue={axis?.numberFormat ?? ""}
          key={axis?.numberFormat ?? "automatic"}
          placeholder={t("chartEditor.automatic")}
          onBlur={(event) => onUpdate({
            numberFormat: event.target.value.trim() || undefined,
          })}
          onKeyDown={(event: ReactKeyboardEvent<HTMLInputElement>) => {
            if (event.key === "Enter") event.currentTarget.blur();
          }}
        />
      </label>
      <ChartOptionToggle
        checked={axis?.logarithmic ?? false}
        label={t("chartEditor.logarithmicScale")}
        testId={`${testIdPrefix}-logarithmic`}
        onChange={(checked) => onUpdate({ logarithmic: checked })}
      />
      {axis?.logarithmic ? (
        <ChartOptionalNumberField
          label={t("chartEditor.logarithmBase")}
          min={1}
          testId={`${testIdPrefix}-log-base`}
          value={axis.logBase}
          onCommit={(logBase) => onUpdate({ logBase })}
        />
      ) : null}
      <label className="flex min-w-0 flex-col gap-1">
        <span className="truncate text-[11px] font-medium text-gray-600">
          {t("chartEditor.axisCrossing")}
        </span>
        <select
          className="h-8 min-w-0 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
          data-testid={`${testIdPrefix}-crossing-mode`}
          value={crossingMode}
          onChange={(event) => {
            const mode = event.target.value;
            onUpdate({
              crossesAt: mode === "custom"
                ? typeof axis?.crossesAt === "number"
                  ? axis.crossesAt
                  : axis?.logarithmic
                    ? axis.minimum && axis.minimum > 0 ? axis.minimum : 1
                    : 0
                : mode as "auto" | "maximum" | "minimum" | "zero",
            });
          }}
        >
          <option value="auto">{t("chartEditor.axisCrossing.auto")}</option>
          <option value="zero">{t("chartEditor.axisCrossing.zero")}</option>
          <option value="minimum">{t("chartEditor.axisCrossing.minimum")}</option>
          <option value="maximum">{t("chartEditor.axisCrossing.maximum")}</option>
          <option value="custom">{t("chartEditor.axisCrossing.custom")}</option>
        </select>
      </label>
      {crossingMode === "custom" ? (
        <ChartOptionalNumberField
          label={t("chartEditor.axisCrossingValue")}
          min={axis?.logarithmic ? Number.MIN_VALUE : undefined}
          testId={`${testIdPrefix}-crossing-value`}
          value={typeof axis?.crossesAt === "number" ? axis.crossesAt : undefined}
          onCommit={(crossesAt) => onUpdate({ crossesAt: crossesAt ?? "auto" })}
        />
      ) : null}
    </div>
  );
}

function ChartEditorDetails({
  children,
  label,
  testId,
}: {
  children: ReactNode;
  label: string;
  testId: string;
}) {
  return (
    <details
      className="group rounded-md border border-gray-200 bg-gray-50"
      data-testid={testId}
    >
      <summary className="flex cursor-pointer list-none items-center justify-between px-2.5 py-2 text-[12px] font-medium text-gray-700">
        <span>{label}</span>
        <span className="text-gray-500 transition-transform group-open:rotate-90">
          <ChevronRightIcon />
        </span>
      </summary>
      <div className="flex flex-col gap-2.5 border-t border-gray-200 px-2.5 py-2.5">
        {children}
      </div>
    </details>
  );
}

function ChartOptionalNumberField({
  label,
  max,
  min,
  testId,
  value,
  onCommit,
}: {
  label: string;
  max?: number;
  min?: number;
  testId: string;
  value: number | undefined;
  onCommit: (value: number | undefined) => void;
}) {
  const commit = (input: HTMLInputElement) => {
    const text = input.value.trim();
    if (!text) {
      onCommit(undefined);
      return;
    }
    const next = Number(text);
    if (!Number.isFinite(next)) {
      input.value = value === undefined ? "" : String(value);
      return;
    }
    onCommit(next);
  };

  return (
    <label className="flex min-w-0 flex-col gap-1">
      <span className="truncate text-[11px] font-medium text-gray-600">{label}</span>
      <input
        key={value ?? "automatic"}
        type="number"
        className="h-8 min-w-0 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
        data-testid={testId}
        defaultValue={value}
        max={max}
        min={min}
        step="any"
        onBlur={(event) => commit(event.currentTarget)}
        onKeyDown={(event: ReactKeyboardEvent<HTMLInputElement>) => {
          if (event.key === "Enter") event.currentTarget.blur();
        }}
      />
    </label>
  );
}

function ChartSeriesRow({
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
  onToggleExpanded,
}: {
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
  series: SpreadsheetChartEditorSeriesReadModel;
  viewModel: SpreadsheetChartEditorReadModel;
  onAxisGroupChange: (axisGroup: ChartAxisGroup) => void;
  onChartTypeChange: (chartType: ChartType | undefined) => void;
  onColorChange: (objectId: string, seriesIndex: number, color: string | undefined) => boolean;
  onCommitName: (text: string) => void;
  onEscapeName: () => void;
  onMove: (direction: -1 | 1) => void;
  onNameChange: (text: string) => void;
  onRememberCustomColor: (color: string) => boolean;
  onRemove: () => void;
  onResetName: () => void;
  onStyleChange: (
    objectId: string,
    seriesIndex: number,
    style: ChartSeriesStyle | undefined,
  ) => boolean;
  onToggleExpanded: () => void;
}) {
  const { t } = useUiStrings();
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
  const comboCapable = COMBO_BASE_TYPES.includes(viewModel.chartType);
  const comboSeriesTypes = viewModel.chartType === "bar"
    ? HORIZONTAL_COMBO_SERIES_TYPES
    : viewModel.chartType === "scatter"
      ? SCATTER_COMBO_SERIES_TYPES
      : VERTICAL_COMBO_SERIES_TYPES;
  const compatibleSeriesTypes = viewModel.chartTypes.filter(
    (chartType) => comboSeriesTypes.includes(chartType),
  );
  const seriesTypeEditable = comboCapable && compatibleSeriesTypes.some(
    (chartType) => chartType !== viewModel.chartType,
  );
  const scatterOverrideActive = viewModel.chartType !== "scatter"
    && comboSeriesTypes.includes("scatter")
    && series.chartTypeOverride === "scatter";
  const updateStyle = (style: ChartSeriesStyle | undefined) => {
    onStyleChange(viewModel.objectId, series.index, style);
  };
  const updateFill = (fill: NonNullable<ChartSeriesStyle["fill"]>) => {
    updateStyle({ ...series.style, fill });
  };
  const updateLine = (line: NonNullable<ChartSeriesStyle["line"]>) => {
    updateStyle({ ...series.style, line });
  };
  const updateMarker = (marker: NonNullable<ChartSeriesStyle["marker"]>) => {
    updateStyle({ ...series.style, marker });
  };
  const fillColor = series.style?.fill?.color ?? series.color;
  const lineColor = series.style?.line?.color ?? series.color;
  const markerFillColor = series.style?.marker?.fill?.color ?? series.color;
  const markerLineColor = series.style?.marker?.line?.color ?? "#ffffff";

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
          customColors={viewModel.customColors}
          placement="top"
          icon={<ChartSeriesColorIcon color={series.color} />}
          onChange={(color) => onColorChange(viewModel.objectId, series.index, color)}
          onRememberCustomColor={(color) => {
            onRememberCustomColor(color);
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
            <div className="flex items-center gap-2">
              <input
                type="text"
                aria-label={t("chartEditor.seriesNameLabel")}
                className="h-8 min-w-0 flex-1 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
                data-testid={`chart-editor-series-name-${index}`}
                value={nameText}
                onBlur={(event: FocusEvent<HTMLInputElement>) => onCommitName(event.target.value)}
                onChange={(event) => onNameChange(event.target.value)}
                onKeyDown={(event: ReactKeyboardEvent<HTMLInputElement>) => {
                  if (event.key === "Enter") {
                    event.preventDefault();
                    onCommitName(event.currentTarget.value);
                  } else if (event.key === "Escape") {
                    event.preventDefault();
                    onEscapeName();
                  }
                }}
              />
              <ChartPickButton
                doneLabel={doneLabel}
                label={t("chartEditor.pickSeriesNameCell", { series: series.name })}
                picking={Boolean(nameCellEdit?.picking)}
                testId={`chart-editor-series-name-pick-${index}`}
                onClick={rangeFieldHandlers(nameTarget).onPickToggle}
              />
            </div>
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
                  && comboSeriesTypes.includes(series.chartTypeOverride)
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
                disabled={!comboCapable}
                value={comboCapable ? series.axisGroup : "primary"}
                onChange={(event) => onAxisGroupChange(event.target.value as ChartAxisGroup)}
              >
                <option
                  value="primary"
                  disabled={scatterOverrideActive}
                >
                  {t("chartEditor.primaryAxis")}
                </option>
                <option value="secondary">{t("chartEditor.secondaryAxis")}</option>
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
                customColors={viewModel.customColors}
                defaultColor={series.color}
                effectiveColor={fillColor}
                label={t("chartEditor.fillColor")}
                moreColorsInputTestId={`chart-series-fill-color-more-input-${series.index}`}
                title={t("chartEditor.seriesFillColor", { series: series.name })}
                onChange={(color) => updateFill({ ...series.style?.fill, color })}
                onRememberCustomColor={onRememberCustomColor}
              />
              <ChartSeriesStyleSliderField
                label={t("chartEditor.fillTransparency")}
                max={100}
                min={0}
                testId={`chart-editor-series-fill-transparency-${index}`}
                value={Math.round((series.style?.fill?.transparency ?? 0) * 100)}
                onChange={(value) => updateFill({
                  ...series.style?.fill,
                  transparency: value / 100,
                })}
              />
              <ChartSeriesStyleColorField
                color={series.style?.line?.color}
                customColors={viewModel.customColors}
                defaultColor={series.color}
                effectiveColor={lineColor}
                label={t("chartEditor.lineColor")}
                moreColorsInputTestId={`chart-series-line-color-more-input-${series.index}`}
                title={t("chartEditor.seriesLineColor", { series: series.name })}
                onChange={(color) => updateLine({ ...series.style?.line, color })}
                onRememberCustomColor={onRememberCustomColor}
              />
              <ChartSeriesStyleNumberField
                label={t("chartEditor.lineWidth")}
                max={12}
                min={0.5}
                step={0.5}
                testId={`chart-editor-series-line-width-${index}`}
                value={series.style?.line?.width ?? 1.5}
                onChange={(width) => updateLine({ ...series.style?.line, width })}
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
                    ...series.style?.line,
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
                  ...series.style?.line,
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
                    ...series.style?.marker,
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
                onChange={(size) => updateMarker({ ...series.style?.marker, size })}
              />
              <ChartSeriesStyleColorField
                color={series.style?.marker?.fill?.color}
                customColors={viewModel.customColors}
                defaultColor={series.color}
                effectiveColor={markerFillColor}
                label={t("chartEditor.markerFillColor")}
                moreColorsInputTestId={`chart-series-marker-fill-color-more-input-${series.index}`}
                title={t("chartEditor.seriesMarkerFillColor", { series: series.name })}
                onChange={(color) => updateMarker({
                  ...series.style?.marker,
                  fill: { ...series.style?.marker?.fill, color },
                })}
                onRememberCustomColor={onRememberCustomColor}
              />
              <ChartSeriesStyleColorField
                color={series.style?.marker?.line?.color}
                customColors={viewModel.customColors}
                defaultColor="#ffffff"
                effectiveColor={markerLineColor}
                label={t("chartEditor.markerLineColor")}
                moreColorsInputTestId={`chart-series-marker-line-color-more-input-${series.index}`}
                title={t("chartEditor.seriesMarkerLineColor", { series: series.name })}
                onChange={(color) => updateMarker({
                  ...series.style?.marker,
                  line: { ...series.style?.marker?.line, color },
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
          <div className="flex flex-col gap-1">
            <span className="text-[11px] font-medium text-gray-600">
              {t("chartEditor.bubbleSizes")}
            </span>
            <ChartRangeField
              ariaLabel={t("chartEditor.bubbleSizes")}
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
  onRememberCustomColor: (color: string) => boolean;
}) {
  const { t } = useUiStrings();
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
          onRememberCustomColor(nextColor);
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

function ChartRangeField({
  ariaLabel,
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
  const inputClass = `h-8 min-w-0 flex-1 rounded-md border bg-white px-2 text-[12px] text-gray-900 outline-none focus:ring-2 ${
    invalid
      ? "border-red-400 focus:border-red-500 focus:ring-red-100"
      : picking
        ? "border-blue-500 focus:border-blue-600 focus:ring-blue-600/20"
        : "border-gray-300 focus:border-blue-600 focus:ring-blue-600/20"
  }`;

  return (
    <div className="flex flex-col gap-1">
      <div className="flex items-center gap-2">
        <input
          type="text"
          aria-invalid={invalid}
          aria-label={ariaLabel}
          className={inputClass}
          data-picking={picking ? "true" : "false"}
          data-testid={inputTestId}
          placeholder={placeholder}
          value={value}
          onBlur={onBlur}
          onChange={(event) => onChangeText(event.target.value)}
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
        />
        <ChartPickButton
          doneLabel={doneLabel}
          label={pickLabel}
          picking={picking}
          testId={pickTestId}
          onClick={onPickToggle}
        />
      </div>
      {errorMessage ? (
        <span className="text-[11px] font-medium text-red-600" data-testid={`${inputTestId}-error`}>
          {errorMessage}
        </span>
      ) : hint ? (
        <span className="text-[11px] text-gray-500">{hint}</span>
      ) : null}
    </div>
  );
}

function ChartPickButton({
  doneLabel,
  label,
  picking,
  testId,
  onClick,
}: {
  doneLabel: string;
  label: string;
  picking: boolean;
  testId: string;
  onClick: () => void;
}) {
  return (
    <button
      type="button"
      aria-label={picking ? doneLabel : label}
      aria-pressed={picking}
      title={picking ? doneLabel : label}
      className={`flex h-8 w-8 shrink-0 items-center justify-center rounded-md border ${
        picking
          ? "border-blue-600 bg-blue-600 text-white hover:bg-blue-700"
          : "border-gray-300 bg-white text-gray-600 hover:bg-gray-50"
      }`}
      data-testid={testId}
      onClick={onClick}
    >
      {picking ? <CheckIcon /> : <RangeSelectIcon />}
    </button>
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

function getSelectionSnapshotKey(
  activeSheetId: string,
  ranges: readonly Pick<SelectionRange, "start" | "end">[],
): string {
  return JSON.stringify({
    activeSheetId,
    ranges,
  });
}

function isOneDimensionalRange(range: SelectionRange): boolean {
  const rowCount = Math.abs(range.end.row - range.start.row) + 1;
  const colCount = Math.abs(range.end.col - range.start.col) + 1;
  return !(rowCount > 1 && colCount > 1);
}

const CHART_PRIMARY_HIGHLIGHT_COLOR = "#1a73e8";
const CHART_LABEL_HIGHLIGHT_COLOR = "#6b7280";

function getRangeEditTargetSheetId(
  target: RangeEditTarget,
  model: SpreadsheetChartEditorReadModel,
): string | null {
  switch (target.kind) {
    case "source":
    case "category":
      return model.sourceSheetId;
    case "values":
      return target.seriesIndex === "new"
        ? model.sourceSheetId
        : model.series[target.seriesIndex]?.valuesSheetId ?? null;
    case "xValues":
      return model.series[target.seriesIndex]?.xValuesSheetId ?? null;
    case "bubbleSizes":
      return model.series[target.seriesIndex]?.bubbleSizeSheetId ?? null;
    case "nameCell":
      return model.series[target.seriesIndex]?.nameSheetId ?? null;
  }
}

function getRangeEditTargetColor(
  target: RangeEditTarget,
  model: SpreadsheetChartEditorReadModel,
  pending: PendingSeries | null,
): string {
  switch (target.kind) {
    case "source":
      return CHART_PRIMARY_HIGHLIGHT_COLOR;
    case "category":
      return CHART_LABEL_HIGHLIGHT_COLOR;
    case "values":
      return target.seriesIndex === "new"
        ? pending?.color ?? CHART_PRIMARY_HIGHLIGHT_COLOR
        : model.series[target.seriesIndex]?.color ?? CHART_PRIMARY_HIGHLIGHT_COLOR;
    case "xValues":
    case "bubbleSizes":
    case "nameCell":
      return model.series[target.seriesIndex]?.color ?? CHART_PRIMARY_HIGHLIGHT_COLOR;
  }
}

function buildChartHighlightRanges(
  model: SpreadsheetChartEditorReadModel,
  parseRange: (text: string) => SelectionRange | null,
): SpreadsheetChartSourceHighlightRange[] {
  const ranges: SpreadsheetChartSourceHighlightRange[] = [];
  if (model.categoryRange) {
    ranges.push({
      color: CHART_LABEL_HIGHLIGHT_COLOR,
      range: model.categoryRange,
      sheetId: model.sourceSheetId ?? model.activeSheetId,
    });
  } else if (model.dataMapping?.hasCategoryLabels && model.sourceSheetId) {
    const cells = model.dataMapping.categoryLabels.flatMap((label) => (
      label.cell ? [label.cell] : []
    ));
    const first = cells[0];
    const last = cells[cells.length - 1];
    if (first && last) {
      ranges.push({
        color: CHART_LABEL_HIGHLIGHT_COLOR,
        range: { start: { ...first }, end: { ...last } },
        sheetId: model.sourceSheetId,
      });
    }
  }
  for (const series of model.series) {
    if (series.nameRangeText) {
      const nameRange = parseRange(series.nameRangeText);
      if (nameRange) {
        ranges.push({ color: series.color, range: nameRange, sheetId: series.nameSheetId });
      }
    }
    const valuesRange = parseRange(series.valuesRangeText);
    if (valuesRange) {
      ranges.push({ color: series.color, range: valuesRange, sheetId: series.valuesSheetId });
    }
    const xValuesRange = parseRange(series.xValuesRangeText);
    if (xValuesRange) {
      ranges.push({ color: series.color, range: xValuesRange, sheetId: series.xValuesSheetId });
    }
    const bubbleSizeRange = parseRange(series.bubbleSizeRangeText);
    if (bubbleSizeRange) {
      ranges.push({
        color: series.color,
        range: bubbleSizeRange,
        sheetId: series.bubbleSizeSheetId,
      });
    }
  }
  if (ranges.length === 0 && model.sourceRange && model.sourceSheetId) {
    ranges.push({
      color: CHART_PRIMARY_HIGHLIGHT_COLOR,
      range: model.sourceRange,
      sheetId: model.sourceSheetId,
    });
  }
  return ranges;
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
      return t("chartEditor.chartType.area");
    case "doughnut":
      return t("chartEditor.chartType.doughnut");
    case "pie":
      return t("chartEditor.chartType.pie");
    case "scatter":
      return t("chartEditor.chartType.scatter");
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

function getChartPalettePresetId(palette: readonly string[] | undefined): string {
  if (!palette || palette.length === 0) return "default";
  return CHART_PALETTE_PRESETS.find((preset) => (
    preset.colors
    && preset.colors.length === palette.length
    && preset.colors.every((color, index) => color === palette[index])
  ))?.id ?? "custom";
}
