import type {ChartEditorPanelModel} from "./chart-editor-panel-model";
export type {ChartEditorPanelModel} from "./chart-editor-panel-model";
import {useChartEditorCommands} from "./use-chart-editor-commands";
import {UiLanguageProvider} from "./kit/ui-language";
import {
  useEffect,
  useRef,
  useState,
  useSyncExternalStore,
} from "react";
import type {
  ChartAxisGroup,
  ChartAxisSpec,
  ChartBlankCellMode,
  ChartDataLabelsSpec,
  ChartDataOptions,
  ChartDataSource,
  ChartLegendSpec,
  ChartEditorAxisKey,
  ChartType,
  ChartSourceOrientation,
  WorkbookChartPanelReadModel,
} from "./spreadsheet-ui-session";
import {getWorkbookReferencePickReadModel} from "./spreadsheet-ui-session";
import type {ReferencePickCommit, ReferencePickFieldOptions, ReferencePicker} from "./controls/use-reference-pick-field";
import { ColorPicker } from "./controls/ColorPicker";
import {
  ChartEditorDetails,
  ChartOptionalNumberField,
  ChartOptionToggle,
  ChartNumberFormatField,
  ChartTextCommitField,
  ChartValueAxisAdvancedOptions,
} from "./chart-editor-fields";
import {PanelSection, PanelShell, PanelTabs} from "./kit/PanelShell";
import {Button} from "./kit/Button";
import {Field} from "./kit/Field";
import {InlineError} from "./kit/InlineError";
import {Select, TextInput} from "./kit/inputs";
import {cx} from "./kit/class-names";
import {BLOCKING_DIALOG_SELECTOR} from "./kit/ModalDialog";
import {useCommitFieldRegistration, useCommitFieldScope} from "./kit/use-commit-field";
import {
  ChartDataIconButton,
  ChartRangeField,
  ChartSeriesColorIcon,
  ChartSeriesRow,
  chartPickRequest,
  getChartTypeLabel,
  parseChartPickTargetId,
  targetsEqual,
} from "./chart-series-editor";
import type {
  ChartRangeFieldHandlers,
  RangeEdit,
  RangeEditTarget,
} from "./chart-series-editor";
import {
  AddIcon,
  DeleteIcon,
} from "./icons";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {CHART_COLOR_PALETTE_PRESETS, DEFAULT_CHART_SERIES_COLORS} from "./spreadsheet-ui-session";

const ORIENTATION_OPTIONS: readonly ChartSourceOrientation[] = ["columns", "rows"];
const CHART_PALETTE_PRESETS = CHART_COLOR_PALETTE_PRESETS;

interface PendingSeries {
  color: string;
  name: string;
  valuesText: string;
}

function getOrientationButtonClass(active: boolean): string {
  return cx("h-control flex-1 border px-2 text-control font-medium outline-none transition-colors first:rounded-l-control last:rounded-r-control",
    "focus-visible:ring-2 focus-visible:ring-focus/30 disabled:cursor-not-allowed disabled:bg-surface-muted disabled:text-fg-muted",
    active ? "border-accent bg-accent-subtle text-accent" : "border-border-strong bg-surface text-fg-secondary hover:bg-surface-hover");
}

export function ChartEditorPanelView({
  model,
  onCollapse,
  picker,
  returnFocusToGrid,
  displayLanguage,
}: {
  model: ChartEditorPanelModel;
  onCollapse: () => void;
  /** The session's reference-pick API: range fields pick from the grid through it. */
  picker: ReferencePicker;
  returnFocusToGrid: () => void;
  displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage);
  const { viewModel } = model;
  const [lastViewModel, setLastViewModel] =
    useState<WorkbookChartPanelReadModel | null>(null);
  // One draft per range field, most recently edited last: a field's pending command or failure never touches another's.
  const [rangeEdits, setRangeEdits] = useState<readonly RangeEdit[]>([]);
  const rangeEdit = rangeEdits.at(-1) ?? null;
  const [pending, setPending] = useState<PendingSeries | null>(null);
  const [expandedSeries, setExpandedSeries] = useState<number | "new" | null>(null);
  const [activeEditorTab, setActiveEditorTab] = useState<"customize" | "setup">("setup");
  const autoArmedObjectIdRef = useRef<string | null>(null);
  const pickSnapshot = useSyncExternalStore(picker.subscribe, picker.snapshot);
  const pick = getWorkbookReferencePickReadModel(pickSnapshot);
  const objectId = (viewModel ?? lastViewModel)?.objectId;
  const pickingTarget = pick && objectId ? parseChartPickTargetId(objectId, pick.targetId) : null;
  const activeViewModel = viewModel ?? (rangeEdits.length || pickingTarget ? lastViewModel : null);
  const commandState = useChartEditorCommands(model.actions, activeViewModel?.objectId);
  const actions = commandState.commands, fieldActions = commandState.fieldCommands;
  // The running command of each field, by target key; a settlement whose token was replaced is ignored.
  const rangeCommitsRef = useRef(new Map<string, object>());
  const [rangeCommitPending, setRangeCommitPending] = useState(0);
  const releaseRangeCommit = (key: string) => {
    if (rangeCommitsRef.current.delete(key)) setRangeCommitPending(rangeCommitsRef.current.size);
  };
  const releaseRangeCommits = () => {rangeCommitsRef.current.clear(); setRangeCommitPending(0);};
  useEffect(() => {
    releaseRangeCommits();
    return () => { rangeCommitsRef.current.clear(); };
  }, [actions, model.referenceCommands, activeViewModel?.objectId]);


  useEffect(() => {
    if (!viewModel) return;
    setLastViewModel(viewModel);
  }, [viewModel]);

  // A chart without a data source starts with range picking armed so the
  // first thing the user does is select their data.
  useEffect(() => {
    if (!viewModel || viewModel.enabled === false || viewModel.sourceSheetId) return;
    if (autoArmedObjectIdRef.current === viewModel.objectId) return;
    autoArmedObjectIdRef.current = viewModel.objectId;
    picker.beginReferencePick(chartPickRequest(viewModel.objectId, viewModel.activeSheetId, { kind: "source" }));
  }, [picker, viewModel]);

  // Highlight the range being edited or picked (dashed, in the color of what it feeds), or every chart range at
  // once: series values in the series color, labels in grey.
  const highlightTarget = pickingTarget ?? rangeEdit?.target;
  const highlightDraft = !activeViewModel || !highlightTarget ? null : pickingTarget
    ? {text: pick?.projection?.value ?? modelRangeTextFor(pickingTarget, activeViewModel, pending),
      sheetId: pick?.projection ? activeViewModel.activeSheetId : getRangeEditTargetSheetId(pickingTarget, activeViewModel) ?? activeViewModel.activeSheetId}
    : rangeEdit ? {text: rangeEdit.text,
      sheetId: rangeEdit.pickedSheetId ?? getRangeEditTargetSheetId(rangeEdit.target, activeViewModel) ?? activeViewModel.activeSheetId} : null;
  const highlight = activeViewModel ? {objectId: activeViewModel.objectId, ...(highlightDraft && highlightTarget ? {draft: {...highlightDraft,
    target: highlightTarget.kind === "values" ? {kind: highlightTarget.kind, seriesPosition: highlightTarget.seriesIndex}
      : "seriesIndex" in highlightTarget ? {kind: highlightTarget.kind, seriesPosition: highlightTarget.seriesIndex} : highlightTarget}} : {})} : null;
  const highlightKey = JSON.stringify(highlight);
  useEffect(() => () => {model.referenceCommands.highlight(null);}, [model.referenceCommands]);
  useEffect(() => {model.referenceCommands.highlight(highlight);}, [model.referenceCommands, highlightKey]);

  // A typed range that differs from the chart is a draft of the panel: a switch or close commits it first.
  // A tab change is like a switch: drafts commit first; one that cannot keeps its tab open with the Fix-or-revert line.
  const draftScope = useCommitFieldScope();
  const changeTab = (tab: "customize" | "setup") => {
    if (!draftScope?.isDirty()) {setActiveEditorTab(tab); return;}
    void draftScope.flush().then(clean => {if (clean) setActiveEditorTab(tab); else draftScope.setBlocked(true);});
  };
  const rangeDraftRef = useRef<{isDirty(): boolean; commit(): Promise<boolean>; revert(): void}>({isDirty: () => false, commit: async () => true, revert: () => {}});
  useCommitFieldRegistration({element: () => null, isDirty: () => rangeDraftRef.current.isDirty(),
    commit: () => rangeDraftRef.current.commit(), revert: () => rangeDraftRef.current.revert()}, rangeEdits);

  if (!activeViewModel) return null;

  const modelRangeText = (target: RangeEditTarget): string => modelRangeTextFor(target, activeViewModel, pending);

  // Re-putting the current draft is a no-op: a render here would let a waiting panel switch see the draft as settled.
  const putRangeEdit = (edit: RangeEdit) => setRangeEdits(current => current.includes(edit) ? current
    : [...current.filter(other => !targetsEqual(other.target, edit.target)), edit]);
  const dropRangeEdit = (target: RangeEditTarget) => setRangeEdits(current => current.filter(other => !targetsEqual(other.target, target)));
  const getRangeEditFor = (target: RangeEditTarget): RangeEdit | null =>
    rangeEdits.find(edit => targetsEqual(edit.target, target)) ?? null;

  const commitRangeEdit = (edit: RangeEdit): boolean | Promise<boolean> => {
    const key = rangeEditKey(edit.target), commits = rangeCommitsRef.current;
    if (commits.has(key)) return false;
    const token = {};
    const settle = (command: () => boolean | Promise<boolean>, onSuccess = succeed): boolean | Promise<boolean> => {
      let result: boolean | Promise<boolean>;
      try { result = command(); } catch (error) { return fail(error); }
      // Only a throw or rejection is invalid; a resolved false is an unchanged (equivalent) reference: settled.
      if (typeof result === "boolean") return onSuccess();
      commits.set(key, token);
      setRangeCommitPending(commits.size);
      return Promise.resolve(result).then(() => {
        if (commits.get(key) !== token) return false;
        return onSuccess();
      }, error => commits.get(key) === token ? fail(error) : false).finally(() => {
        if (commits.get(key) === token) releaseRangeCommit(key);
      });
    };
    const fail = (error: unknown) => {
      const errorCode = error && typeof error === "object" && "code" in error && typeof error.code === "string" ? error.code : undefined;
      putRangeEdit({ ...edit, invalid: true, errorCode });
      return false;
    };
    const succeed = () => {
      dropRangeEdit(edit.target);
      return true;
    };

    const raw = edit.text.trim();
    const target = edit.target;
    const adding = target.kind === "values" && target.seriesIndex === "new";
    putRangeEdit(edit);
    return settle(() => model.referenceCommands.submit({objectId: activeViewModel.objectId,
      sheetId: edit.pickedSheetId ?? getRangeEditTargetSheetId(target, activeViewModel) ?? activeViewModel.activeSheetId,
      text: raw, target: target.kind === "values" ? {kind: target.kind, seriesPosition: target.seriesIndex}
        : "seriesIndex" in target ? {kind: target.kind, seriesPosition: target.seriesIndex} : target,
      ...(adding ? {newSeries: {name: pending?.name.trim() || undefined,
        color: pending?.color ?? activeViewModel.seriesColorPalette[0] ?? DEFAULT_CHART_SERIES_COLORS[0]}} : {})}), () => {
        if (adding) {setPending(null); setExpandedSeries(activeViewModel.series.length);}
        return succeed();
      });
  };

  /** Revert one field's draft (Escape), dropping its running command's settlement. */
  const cancelRangeEdit = (target: RangeEditTarget) => {
    releaseRangeCommit(rangeEditKey(target));
    dropRangeEdit(target);
    if (!viewModel && lastViewModel) actions.selectObject(lastViewModel.objectId);
  };

  const startRangeEdit = (target: RangeEditTarget) => {
    if (rangeCommitsRef.current.has(rangeEditKey(target)) || getRangeEditFor(target)) return;
    setLastViewModel(activeViewModel);
    putRangeEdit({invalid: false, pickedSheetId: null, target, text: modelRangeText(target)});
  };

  /** A grid pick replaces the field's text with the picked reference and commits it like a typed draft. */
  const commitPickedReference = (target: RangeEditTarget, result: ReferencePickCommit) => {
    releaseRangeCommit(rangeEditKey(target));
    void commitRangeEdit({invalid: false, pickedSheetId: result.sheetId, target, text: result.value});
  };
  const pickFor = (target: RangeEditTarget): ReferencePickFieldOptions => ({picker,
    ...chartPickRequest(activeViewModel.objectId, activeViewModel.activeSheetId, target), isTopmost,
    onCommit: (result) => {setLastViewModel(activeViewModel); commitPickedReference(target, result);}});

  const changeRangeText = (target: RangeEditTarget, text: string) => {
    releaseRangeCommit(rangeEditKey(target));
    const current = getRangeEditFor(target);
    putRangeEdit(current ? { ...current, invalid: false, text } : { invalid: false, pickedSheetId: null, target, text });
    if (target.kind === "values" && target.seriesIndex === "new") {
      setPending((current) => (current ? { ...current, valuesText: text } : current));
    }
  };

  const handleRangeBlur = (target: RangeEditTarget) => {
    const edit = getRangeEditFor(target);
    if (!edit || rangeCommitsRef.current.has(rangeEditKey(target))) return;
    if (edit.text !== modelRangeText(target)) {
      commitRangeEdit(edit);
    } else {
      dropRangeEdit(target);
    }
  };

  const dirtyRangeEdits = () => rangeEdits.filter(edit => !rangeCommitsRef.current.has(rangeEditKey(edit.target))
    && edit.text !== modelRangeText(edit.target));
  rangeDraftRef.current = {
    isDirty: () => dirtyRangeEdits().length > 0,
    commit: async () => (await Promise.all(dirtyRangeEdits().map(commitRangeEdit))).every(result => result === true),
    revert: () => {releaseRangeCommits(); setRangeEdits([]);},
  };
  const closePanel = () => {
    releaseRangeCommits();
    model.referenceCommands.highlight(null);
    actions.close();
    returnFocusToGrid();
  };

  const moveSeries = (index: number, direction: -1 | 1) => {
    const target = index + direction;
    if (target < 0 || target >= activeViewModel.series.length) return;
    const result = actions.moveSeries(activeViewModel.objectId, index, target);
    const finish = (updated: boolean) => {
      if (updated) setExpandedSeries((current) => current === index ? target : current);
    };
    if (typeof result === "boolean") finish(result); else void result.then(finish);
  };
  const removeSeries = (index: number) => {
    if (activeViewModel.series.length <= 1) return;
    const result = actions.removeSeries(activeViewModel.objectId, index);
    const finish = (updated: boolean) => {
      if (updated) setExpandedSeries((current) => current === index ? null : current);
    };
    if (typeof result === "boolean") finish(result); else void result.then(finish);
  };
  const commitSeriesName = (index: number, text: string) => {
    const trimmed = text.trim();
    return fieldActions.setSeriesName(activeViewModel.objectId, index, trimmed ? { kind: "text", text: trimmed } : { kind: "automatic" });
  };
  const resetSeriesName = (index: number) => {
    actions.setSeriesName(activeViewModel.objectId, index, { kind: "automatic" });
  };
  const addSeries = () => {
    const color = activeViewModel.seriesColorPalette[
      activeViewModel.series.length % activeViewModel.seriesColorPalette.length
    ] ?? DEFAULT_CHART_SERIES_COLORS[0];
    setPending({
      color,
      name: t("chartEditor.newSeriesName", { index: activeViewModel.series.length + 1 }),
      valuesText: "",
    });
    setExpandedSeries("new");
    setLastViewModel(activeViewModel);
    picker.beginReferencePick(chartPickRequest(activeViewModel.objectId, activeViewModel.activeSheetId, { kind: "values", seriesIndex: "new" }));
  };
  const removePendingSeries = () => {
    setPending(null);
    if (expandedSeries === "new") setExpandedSeries(null);
    if (getRangeEditFor({ kind: "values", seriesIndex: "new" })) cancelRangeEdit({ kind: "values", seriesIndex: "new" });
  };

  const rangeFieldHandlers = (target: RangeEditTarget): ChartRangeFieldHandlers => ({
    onBlur: () => handleRangeBlur(target),
    onChangeText: (text: string) => changeRangeText(target, text),
    onEnter: () => {
      const edit = getRangeEditFor(target);
      if (edit) commitRangeEdit(edit);
    },
    onEscape: () => cancelRangeEdit(target),
    onFocus: () => {
      if (!getRangeEditFor(target)) startRangeEdit(target);
    },
    pick: pickFor(target),
  });

  const sourceEdit = getRangeEditFor({ kind: "source" });
  const pendingValuesEdit = getRangeEditFor({ kind: "values", seriesIndex: "new" });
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
    return length !== null && activeViewModel.categoryCount !== null && length !== activeViewModel.categoryCount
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
  }) => actions.updateDisplayOptions(activeViewModel.objectId, spec);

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
    if (kind === "pivotTableResult") {
      const pivotTable = activeViewModel.pivotTableSourceOptions[0];
      if (!pivotTable) return;
      updateSource({
        kind: "pivotTableResult",
        orientation: sourceOrientation,
        pivotTableId: pivotTable.id,
      });
      return;
    }
    const namedRange = activeViewModel.namedRangeSourceOptions.find(option => !option.unavailableReason);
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
    if (option === "axisGroup") {
      actions.setSeriesAxisGroup(
        activeViewModel.objectId,
        index,
        value === "secondary" ? "secondary" : "primary",
      );
    } else {
      actions.setSeriesType(activeViewModel.objectId, index, value as ChartType | undefined);
    }
  };
  const updateLegend = (patch: Partial<ChartLegendSpec>) => actions.updateLegend(
    activeViewModel.objectId,
    patch,
  );
  const updateDataLabelOptions = (patch: Partial<ChartDataLabelsSpec>) => actions.updateDataLabels(
    activeViewModel.objectId,
    patch,
  );
  const updateDataOptions = (patch: Partial<ChartDataOptions>) => actions.updateDataOptions(
    activeViewModel.objectId,
    patch,
  );
  // Toggles and selects report failures in the panel alert; commit fields (`commit*`) show them inline.
  const axisPatch = (via: typeof actions, axis: ChartEditorAxisKey) => (patch: Partial<ChartAxisSpec>) => via.updateAxis(
    activeViewModel.objectId, axis,
    axis === "secondaryCategory" ? {position: activeViewModel.chartType === "bar" ? "right" : "top", ...patch} : patch);
  const updatePrimaryValueAxis = axisPatch(actions, "primaryValue"), commitPrimaryValueAxis = axisPatch(fieldActions, "primaryValue");
  const updateSecondaryValueAxis = axisPatch(actions, "secondaryValue"), commitSecondaryValueAxis = axisPatch(fieldActions, "secondaryValue");
  const updatePrimaryCategoryAxis = axisPatch(actions, "primaryCategory"), commitPrimaryCategoryAxis = axisPatch(fieldActions, "primaryCategory");
  const updateSecondaryCategoryAxis = axisPatch(actions, "secondaryCategory"), commitSecondaryCategoryAxis = axisPatch(fieldActions, "secondaryCategory");
  const setSecondaryCategoryAxisVisible = (visible: boolean) => actions.updateAxis(
    activeViewModel.objectId,
    "secondaryCategory",
    visible
      ? {
          position: activeViewModel.chartType === "bar" ? "right" : "top",
        }
      : null,
  );
  const activePalettePreset = getChartPalettePresetId(activeViewModel.style.palette);
  const hasSecondarySeries = activeViewModel.series.some(
    (series) => series.axisGroup === "secondary",
  );
  const hasSecondaryCategoryAxis = activeViewModel.axes.secondaryCategory !== undefined;
  const hasScatterSeries = activeViewModel.series.some(
    (series) => series.chartTypeOverride === "scatter",
  );
  const hasNumericPrimaryXAxis = activeViewModel.chartType === "scatter"
    || activeViewModel.chartType === "bubble";
  const editorTitle = activeViewModel.isPivotChart
    ? t("pivotChart.editorTitle")
    : t("chartEditor.title");

  return (
    <UiLanguageProvider displayLanguage={displayLanguage}><PanelShell
      label={editorTitle}
      testId="chart-editor-panel"
      busy={rangeCommitPending > 0 || commandState.pending > 0}
      title={editorTitle}
      subtitle={activeViewModel.isPivotChart ? t("chartEditor.pivotDataManaged") : undefined}
      target={activeViewModel.objectName ? t("chartEditor.target", {name: activeViewModel.objectName, sheet: activeViewModel.sheetName}) : undefined}
      onCollapse={onCollapse}
      onClose={closePanel}
      alerts={<>
        {commandState.failed && <InlineError className="px-3 py-2">{t("chartEditor.commandFailed")}</InlineError>}
        {Boolean(activeViewModel.readErrors?.length) && <InlineError className="px-3 py-2">{t("chartEditor.dataUnavailable")}</InlineError>}
      </>}
      tabs={<PanelTabs<"setup" | "customize">
        active={activeEditorTab}
        onChange={changeTab}
        tabs={[
          { id: "setup", label: t("chartEditor.setup") },
          { id: "customize", label: t("chartEditor.customize") },
        ]}
      />}
    >
      <fieldset disabled={activeViewModel.enabled === false} className="flex min-w-0 flex-1 flex-col gap-4 overflow-y-auto border-0 bg-surface-muted px-3 py-3">
        <div
          data-chart-editor-tab-panel="setup"
          className={activeEditorTab === "setup" ? "flex flex-col gap-4" : "hidden"}
        >
        <ChartTextCommitField label={t("chartEditor.chartTitle")} testId="chart-editor-title-input" value={activeViewModel.title}
          format={(title: string) => title} parse={(text: string) => ({ok: true as const, value: text})}
          onCommit={(title) => fieldActions.setTitle(activeViewModel.objectId, title)} />

        <Field label={t("chartEditor.chartType")}>
          <Select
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
          </Select>
        </Field>

        {activeViewModel.isPivotChart ? (
          <div
            className="flex flex-col gap-2 rounded-control border border-border bg-accent-subtle px-3 py-2 text-control text-accent"
            data-testid="pivot-chart-managed-data"
          >
            <span>{t("chartEditor.pivotDataManaged")}</span>
            <Button
              size="sm"
              className="self-start"
              data-testid="pivot-chart-convert"
              disabled={activeViewModel.canConvertPivotChart === false}
              onClick={() => actions.convertPivotChart(activeViewModel.objectId)}
            >
              {t("chartEditor.convertPivotChart")}
            </Button>
          </div>
        ) : (
          <>
        <div className="flex flex-col gap-2">
          <Field label={t("chartEditor.dataSource")}>
          <Select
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
              disabled={!activeViewModel.namedRangeSourceOptions.some(option => !option.unavailableReason)}
            >
              {t("chartEditor.source.namedRange")}
            </option>
            <option
              value="pivotTableResult"
              disabled={activeViewModel.pivotTableSourceOptions.length === 0}
            >
              {t("chartEditor.source.pivotTable")}
            </option>
          </Select>
          </Field>
          {activeViewModel.sourceKind === "table" ? (
            <div className="flex flex-col gap-2 rounded-control border border-border bg-surface p-2">
              <Field label={t("chartEditor.table")}>
                <Select
                  data-testid="chart-editor-source-table-select"
                  value={activeViewModel.sourceTableId ?? ""}
                  onChange={(event) => updateTableSource(event.target.value, undefined, false)}
                >
                  {activeViewModel.tableSourceOptions.map((option) => (
                    <option key={option.id} value={option.id}>
                      {option.name} · {option.sheetName}
                    </option>
                  ))}
                </Select>
              </Field>
              {activeTableSource ? (
                <fieldset className="flex flex-col gap-1">
                  <legend className="mb-0.5 text-caption font-medium text-fg-secondary">
                    {t("chartEditor.tableColumns")}
                  </legend>
                  {activeTableSource.columns.map((column) => (
                    <ChartOptionToggle
                      key={column.id}
                      label={column.name}
                      testId={`chart-editor-source-table-column-${column.id}`}
                      checked={activeViewModel.sourceTableColumnIds.includes(column.id)}
                      onChange={(checked) => toggleTableColumn(column.id, checked)}
                    />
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
            <Field label={t("chartEditor.namedRange")}>
              <Select
                data-testid="chart-editor-source-named-range-select"
                value={activeViewModel.sourceNamedRangeName ?? ""}
                onChange={(event) => updateSource({
                  kind: "namedRange",
                  name: event.target.value,
                  orientation: sourceOrientation,
                })}
              >
                {activeViewModel.namedRangeSourceOptions.map((option) => (
                  <option key={option.name} value={option.name} disabled={Boolean(option.unavailableReason)}>
                    {option.name} · {option.sheetNames?.join(", ") ?? option.sheetName}{option.unavailableReason ? ` · ${t("referenceField.wholeAxisUnsupported")}` : ""}
                  </option>
                ))}
              </Select>
            </Field>
          ) : activeViewModel.sourceKind === "pivotTableResult" ? (
            <Field label={t("chartEditor.pivotTable")}>
              <Select
                data-testid="chart-editor-source-pivot-table-select"
                value={activeViewModel.sourcePivotTableId ?? ""}
                onChange={(event) => updateSource({
                  kind: "pivotTableResult",
                  orientation: sourceOrientation,
                  pivotTableId: event.target.value,
                })}
              >
                {activeViewModel.pivotTableSourceOptions.map((option) => (
                  <option key={option.id} value={option.id}>
                    {option.name} · {option.sheetName}
                  </option>
                ))}
              </Select>
            </Field>
          ) : (
            <ChartRangeField
              ariaLabel={t("chartEditor.dataRange")}
              cancelLabel={t("chartEditor.cancelPicking")}
              errorMessage={sourceEdit?.invalid ? sourceEdit.errorCode === "wholeAxisUnsupported" ? t("referenceField.wholeAxisUnsupported") : t("chartEditor.invalidDataRange") : null}
              pickingHint={t("chartEditor.pickingHint")}
              inputTestId="chart-editor-source-range-input"
              invalid={Boolean(sourceEdit?.invalid)}
              pickLabel={t("chartEditor.pickSourceRange")}
              pickTestId="chart-editor-source-pick"
              value={sourceEdit?.text ?? activeViewModel.sourceRangeText}
              doneLabel={t("chartEditor.donePicking")}
              {...rangeFieldHandlers({ kind: "source" })}
            />
          )}
        </div>

        <PanelSection title={t("chartEditor.sourceOrientation")}>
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
        </PanelSection>

        {activeViewModel.series.length > 0 ? (
          <div className="flex flex-col gap-1.5">
            <div className="flex items-center justify-between gap-2">
              <span className="text-control font-medium text-fg-secondary">
                {t("chartEditor.xAxisLabels")}
              </span>
              {activeViewModel.categoryRangeText ? (
                <Button
                  variant="ghost"
                  size="sm"
                  data-testid="chart-editor-category-automatic"
                  onClick={() => actions.setCategorySource(activeViewModel.objectId, undefined)}
                >
                  {t("chartEditor.useAutomaticCategories")}
                </Button>
              ) : null}
            </div>
            <ChartRangeField
              ariaLabel={t("chartEditor.xAxisLabels")}
              cancelLabel={t("chartEditor.cancelPicking")}
              errorMessage={categoryEdit?.invalid
                ? categoryEdit.errorCode === "wholeAxisUnsupported" ? t("referenceField.wholeAxisUnsupported") : t("chartEditor.invalidCategoryRange")
                : null}
              hint={countMismatchHint(activeViewModel.categoryRangeText)}
              pickingHint={t("chartEditor.pickingHint")}
              inputTestId="chart-editor-category-range-input"
              invalid={Boolean(categoryEdit?.invalid)}
              pickLabel={t("chartEditor.pickCategoryRange")}
              pickTestId="chart-editor-category-pick"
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
              <div className="text-control font-medium text-fg-secondary">
                {t("chartEditor.series")}
              </div>
              <Button
                size="sm"
                data-testid="chart-editor-series-add"
                disabled={pending !== null}
                onClick={addSeries}
              >
                <AddIcon />
                {t("chartEditor.addSeries")}
              </Button>
            </div>
            <div className="flex flex-col gap-1.5">
              {activeViewModel.series.map((series, index) => (
                <ChartSeriesRow
                  key={series.index}
                  cancelLabel={t("chartEditor.cancelPicking")}
                  countMismatchHint={countMismatchHint(series.valuesRangeText)}
                  expanded={expandedSeries === index}
                  index={index}
                  invalidRangeMessage={invalidRangeMessage}
                  isFirst={index === 0}
                  isLast={index === activeViewModel.series.length - 1}
                  rangeEditFor={getRangeEditFor}
                  removable={activeViewModel.series.length > 1}
                  series={series}
                  viewModel={activeViewModel}
                  onAxisGroupChange={(axisGroup) =>
                    updateSeriesOption(index, "axisGroup", axisGroup)}
                  onChartTypeChange={(chartType) =>
                    updateSeriesOption(index, "chartType", chartType)}
                  onColorChange={actions.setSeriesColor}
                  onCommitName={(text) => commitSeriesName(index, text)}
                  onMove={(direction) => moveSeries(index, direction)}
                  onRememberCustomColor={actions.rememberCustomColor}
                  onRemove={() => removeSeries(index)}
                  onResetName={() => resetSeriesName(index)}
                  onStyleChange={actions.setSeriesStyle}
                  onStylePatch={actions.patchSeriesStyle}
                  onFieldStylePatch={fieldActions.patchSeriesStyle}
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
                  className="rounded-control border border-accent bg-accent-subtle"
                  data-testid="chart-editor-series-row-new"
                >
                  <div className="flex items-center gap-1.5 px-2 py-1.5">
                    <span
                      className="h-3 w-3 shrink-0 rounded-sm"
                      style={{ backgroundColor: pending.color }}
                    />
                    <span className="min-w-0 flex-1 truncate text-control font-medium text-fg">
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
                  <div className="flex flex-col gap-2 border-t border-border px-2 py-2">
                    <Field label={t("chartEditor.seriesNameLabel")}>
                      <TextInput
                        data-testid="chart-editor-series-name-new"
                        value={pending.name}
                        onChange={(event) => {
                          const name = event.target.value;
                          setPending((current) => (current ? { ...current, name } : current));
                        }}
                      />
                    </Field>
                    <div className="flex flex-col gap-1">
                      <span className="text-caption font-medium text-fg-secondary">
                        {t("chartEditor.seriesValues")}
                      </span>
                      <ChartRangeField
                        ariaLabel={t("chartEditor.seriesValues")}
                        cancelLabel={t("chartEditor.cancelPicking")}
                        errorMessage={pendingValuesEdit?.invalid ? pendingValuesEdit.errorCode === "wholeAxisUnsupported" ? t("referenceField.wholeAxisUnsupported") : invalidRangeMessage : null}
                        hint={t("chartEditor.pendingSeriesHint")}
                        pickingHint={t("chartEditor.pickingHint")}
                        inputTestId="chart-editor-series-values-new"
                        invalid={Boolean(pendingValuesEdit?.invalid)}
                        pickLabel={t("chartEditor.pickSeriesValues", { series: pending.name })}
                        pickTestId="chart-editor-series-values-pick-new"
                        value={pendingValuesEdit?.text ?? pending.valuesText}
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
          </>
        )}
        </div>
        <div
          data-chart-editor-tab-panel="customize"
          className={activeEditorTab === "customize" ? "flex flex-col gap-4" : "hidden"}
        >
        {activeViewModel.categoryItems.length > 0 ? (
          <PanelSection title={t("chartEditor.sliceColors")}>
            <div className="flex flex-col gap-1.5">
              {activeViewModel.categoryItems.map((category) => (
                <div
                  key={`${category.index}:${category.name}`}
                  className="flex items-center gap-1.5 rounded-control border border-border bg-surface-muted px-2 py-1"
                  data-testid={`chart-editor-category-color-row-${category.index}`}
                >
                  <span
                    className="h-3 w-3 shrink-0 rounded-sm"
                    style={{ backgroundColor: category.color }}
                  />
                  <span
                    className="min-w-0 flex-1 truncate text-control font-medium text-fg"
                    title={category.name}
                  >
                    {category.name}
                  </span>
                  <ColorPicker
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
                    customColors={[...activeViewModel.customColors]}
                    placement="top"
                    icon={<ChartSeriesColorIcon color={category.color} />}
                    onChange={(color) =>
                      actions.setCategoryColor(activeViewModel.objectId, category.index, color)}
                    onRememberCustomColor={(color) => {
                      return actions.rememberCustomColor(color);
                    }}
                  />
                </div>
              ))}
            </div>
          </PanelSection>
        ) : null}

        <PanelSection title={t("chartEditor.options")}>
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
        </PanelSection>

        <ChartEditorDetails
          label={t("chartEditor.legendAndLabels")}
          testId="chart-editor-legend-label-options"
        >
          <Field label={t("chartEditor.legendPosition")}>
            <Select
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
            </Select>
          </Field>
          <ChartOptionToggle
            checked={activeViewModel.legend.overlay ?? false}
            label={t("chartEditor.overlay")}
            testId="chart-editor-legend-overlay"
            onChange={(checked) => updateLegend({ overlay: checked })}
          />
          <PanelSection title={t("chartEditor.labelContents")} className="border-t border-border pt-2">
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
          </PanelSection>
          <Field label={t("chartEditor.labelPosition")}>
            <Select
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
            </Select>
          </Field>
          <ChartTextCommitField label={t("chartEditor.labelSeparator")} testId="chart-editor-label-separator"
            value={activeViewModel.dataLabelOptions.separator ?? ", "}
            format={(separator: string) => separator.replace(/\n/g, "\\n")}
            parse={(text: string) => ({ok: true as const, value: text.replace(/\\n/g, "\n")})}
            onCommit={(separator) => fieldActions.updateDataLabels(activeViewModel.objectId, { separator })} />
          <ChartNumberFormatField label={t("chartEditor.labelNumberFormat")} testId="chart-editor-label-number-format"
            value={activeViewModel.dataLabelOptions.numberFormat} settings={activeViewModel.numberFormatSettings}
            onCommit={(numberFormat) => fieldActions.updateDataLabels(activeViewModel.objectId, { numberFormat })} />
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
              onCommit={(minimum) => commitPrimaryValueAxis({ minimum })}
            />
            <ChartOptionalNumberField
              label={t("chartEditor.axisMaximum")}
              testId="chart-editor-axis-maximum"
              value={activeViewModel.axes.primaryValue?.maximum}
              onCommit={(maximum) => commitPrimaryValueAxis({ maximum })}
            />
            <ChartOptionalNumberField
              label={t("chartEditor.axisMajorUnit")}
              min={0}
              testId="chart-editor-axis-major-unit"
              value={activeViewModel.axes.primaryValue?.majorUnit}
              onCommit={(majorUnit) => commitPrimaryValueAxis({ majorUnit })}
            />
            <ChartOptionalNumberField
              label={t("chartEditor.labelRotation")}
              max={90}
              min={-90}
              testId="chart-editor-axis-label-rotation"
              value={activeViewModel.axes.primaryCategory?.labelRotation}
              onCommit={(labelRotation) => commitPrimaryCategoryAxis({ labelRotation })}
            />
          </div>
          <ChartValueAxisAdvancedOptions
            axis={activeViewModel.axes.primaryValue}
            testIdPrefix="chart-editor-axis"
            onUpdate={updatePrimaryValueAxis}
            onCommit={commitPrimaryValueAxis}
          />
          <ChartOptionToggle
            checked={activeViewModel.axes.primaryCategory?.reverse ?? false}
            label={t("chartEditor.categoriesReverseOrder")}
            testId="chart-editor-category-axis-reverse"
            onChange={(checked) => updatePrimaryCategoryAxis({ reverse: checked })}
          />
          {hasNumericPrimaryXAxis ? (
            <PanelSection title={t("chartEditor.xAxisLabels")} className="border-t border-border pt-2">
              <div className="grid grid-cols-2 gap-2">
                <ChartOptionalNumberField
                  label={t("chartEditor.axisMinimum")}
                  testId="chart-editor-primary-x-axis-minimum"
                  value={activeViewModel.axes.primaryCategory?.minimum}
                  onCommit={(minimum) => commitPrimaryCategoryAxis({ minimum })}
                />
                <ChartOptionalNumberField
                  label={t("chartEditor.axisMaximum")}
                  testId="chart-editor-primary-x-axis-maximum"
                  value={activeViewModel.axes.primaryCategory?.maximum}
                  onCommit={(maximum) => commitPrimaryCategoryAxis({ maximum })}
                />
                <ChartOptionalNumberField
                  label={t("chartEditor.axisMajorUnit")}
                  min={0}
                  testId="chart-editor-primary-x-axis-major-unit"
                  value={activeViewModel.axes.primaryCategory?.majorUnit}
                  onCommit={(majorUnit) => commitPrimaryCategoryAxis({ majorUnit })}
                />
              </div>
              <ChartValueAxisAdvancedOptions
                axis={activeViewModel.axes.primaryCategory}
                testIdPrefix="chart-editor-primary-x-axis"
                onUpdate={updatePrimaryCategoryAxis}
            onCommit={commitPrimaryCategoryAxis}
              />
            </PanelSection>
          ) : null}
          {hasSecondarySeries ? (
            <PanelSection title={`${t("chartEditor.secondaryAxis")} · ${t("chartEditor.valueAxis")}`} className="border-t border-border pt-2">
              <div className="grid grid-cols-2 gap-2">
                <ChartOptionalNumberField
                  label={t("chartEditor.axisMinimum")}
                  testId="chart-editor-secondary-axis-minimum"
                  value={activeViewModel.axes.secondaryValue?.minimum}
                  onCommit={(minimum) => commitSecondaryValueAxis({ minimum })}
                />
                <ChartOptionalNumberField
                  label={t("chartEditor.axisMaximum")}
                  testId="chart-editor-secondary-axis-maximum"
                  value={activeViewModel.axes.secondaryValue?.maximum}
                  onCommit={(maximum) => commitSecondaryValueAxis({ maximum })}
                />
                <ChartOptionalNumberField
                  label={t("chartEditor.axisMajorUnit")}
                  min={0}
                  testId="chart-editor-secondary-axis-major-unit"
                  value={activeViewModel.axes.secondaryValue?.majorUnit}
                  onCommit={(majorUnit) => commitSecondaryValueAxis({ majorUnit })}
                />
              </div>
              <ChartValueAxisAdvancedOptions
                axis={activeViewModel.axes.secondaryValue}
                testIdPrefix="chart-editor-secondary-axis"
                onUpdate={updateSecondaryValueAxis}
            onCommit={commitSecondaryValueAxis}
              />
              {hasScatterSeries ? (
                <PanelSection title={`${t("chartEditor.secondaryAxis")} · ${t("chartEditor.xAxisLabels")}`} className="border-l-2 border-border pl-2">
                  <div className="grid grid-cols-2 gap-2">
                    <ChartOptionalNumberField
                      label={t("chartEditor.axisMinimum")}
                      testId="chart-editor-secondary-x-axis-minimum"
                      value={activeViewModel.axes.secondaryCategory?.minimum}
                      onCommit={(minimum) => commitSecondaryCategoryAxis({ minimum })}
                    />
                    <ChartOptionalNumberField
                      label={t("chartEditor.axisMaximum")}
                      testId="chart-editor-secondary-x-axis-maximum"
                      value={activeViewModel.axes.secondaryCategory?.maximum}
                      onCommit={(maximum) => commitSecondaryCategoryAxis({ maximum })}
                    />
                    <ChartOptionalNumberField
                      label={t("chartEditor.axisMajorUnit")}
                      min={0}
                      testId="chart-editor-secondary-x-axis-major-unit"
                      value={activeViewModel.axes.secondaryCategory?.majorUnit}
                      onCommit={(majorUnit) => commitSecondaryCategoryAxis({ majorUnit })}
                    />
                  </div>
                  <ChartValueAxisAdvancedOptions
                    axis={activeViewModel.axes.secondaryCategory}
                    testIdPrefix="chart-editor-secondary-x-axis"
                    onUpdate={updateSecondaryCategoryAxis}
            onCommit={commitSecondaryCategoryAxis}
                  />
                </PanelSection>
              ) : (
                <>
                  <ChartOptionToggle
                    checked={hasSecondaryCategoryAxis}
                    label={t("chartEditor.secondaryCategoryAxis")}
                    testId="chart-editor-secondary-category-axis-toggle"
                    onChange={setSecondaryCategoryAxisVisible}
                  />
                  {hasSecondaryCategoryAxis ? (
                    <div className="flex flex-col gap-2 border-l-2 border-border pl-2">
                      <ChartOptionalNumberField
                        label={t("chartEditor.labelRotation")}
                        max={90}
                        min={-90}
                        testId="chart-editor-secondary-category-label-rotation"
                        value={activeViewModel.axes.secondaryCategory?.labelRotation}
                        onCommit={(labelRotation) => commitSecondaryCategoryAxis({ labelRotation })}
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
            </PanelSection>
          ) : null}
        </ChartEditorDetails>

        <ChartEditorDetails
          label={t("chartEditor.dataAndStyle")}
          testId="chart-editor-data-style-options"
        >
          <Field label={t("chartEditor.blankCells")}>
            <Select
              data-testid="chart-editor-blank-cell-mode"
              value={activeViewModel.dataOptions.blankCellMode ?? "gap"}
              onChange={(event) => updateDataOptions({
                blankCellMode: event.target.value as ChartBlankCellMode,
              })}
            >
              <option value="gap">{t("chartEditor.blankCells.gap")}</option>
              <option value="zero">{t("chartEditor.blankCells.zero")}</option>
              <option value="connect">{t("chartEditor.blankCells.connect")}</option>
            </Select>
          </Field>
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
          <Field label={t("chartEditor.palette")} className="border-t border-border pt-2">
            <Select
              data-testid="chart-editor-palette"
              value={activePalettePreset}
              onChange={(event) => {
                const preset = CHART_PALETTE_PRESETS.find(
                  (candidate) => candidate.id === event.target.value,
                );
                actions.updateStyle(activeViewModel.objectId, {
                  palette: preset?.colors ? [...preset.colors] : undefined,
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
            </Select>
          </Field>
        </ChartEditorDetails>
        </div>
      </fieldset>
    </PanelShell></UiLanguageProvider>
  );
}

function rangeEditKey(target: RangeEditTarget): string {
  return "seriesIndex" in target ? `${target.kind}:${target.seriesIndex}` : target.kind;
}

/** A pick's keys belong to the topmost surface: a finder or modal opened over the panel takes them. */
function isTopmost(): boolean {
  return !document.querySelector(BLOCKING_DIALOG_SELECTOR);
}

function modelRangeTextFor(target: RangeEditTarget, model: WorkbookChartPanelReadModel, pending: PendingSeries | null): string {
  switch (target.kind) {
    case "source":
      return model.sourceRangeText;
    case "category":
      return model.categoryRangeText;
    case "values":
      return target.seriesIndex === "new"
        ? pending?.valuesText ?? ""
        : model.series[target.seriesIndex]?.valuesRangeText ?? "";
    case "xValues":
      return model.series[target.seriesIndex]?.xValuesRangeText ?? "";
    case "bubbleSizes":
      return model.series[target.seriesIndex]?.bubbleSizeRangeText ?? "";
    case "nameCell":
      return model.series[target.seriesIndex]?.nameRangeText ?? "";
  }
}

function getRangeEditTargetSheetId(
  target: RangeEditTarget,
  model: WorkbookChartPanelReadModel,
): string | null {
  switch (target.kind) {
    case "source":
      return model.sourceSheetId;
    case "category":
      return model.categorySheetId ?? model.sourceSheetId;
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

function getChartPalettePresetId(palette: readonly string[] | undefined): string {
  if (!palette || palette.length === 0) return "default";
  return CHART_PALETTE_PRESETS.find((preset) => (
    preset.colors
    && preset.colors.length === palette.length
    && preset.colors.every((color, index) => color === palette[index])
  ))?.id ?? "custom";
}
