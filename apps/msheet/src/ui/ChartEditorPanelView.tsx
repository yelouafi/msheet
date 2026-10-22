import type {ChartEditorPanelModel} from "./chart-editor-panel-model";
export type {ChartEditorPanelModel} from "./chart-editor-panel-model";
import {useChartEditorCommands} from "./use-chart-editor-commands";
import {UiLanguageProvider} from "./kit/ui-language";
import {
  useEffect,
  useRef,
  useState,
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
  SelectionRange,
  WorkbookChartPanelReadModel,
} from "./spreadsheet-ui-session";
import { ColorPickerButton } from "./ColorPickerButton";
import {
  ChartEditorDetails,
  ChartOptionalNumberField,
  ChartOptionToggle,
  ChartTextCommitField,
  ChartValueAxisAdvancedOptions,
  chartOptionalText,
} from "./chart-editor-fields";
import {PanelSection, PanelShell, PanelTabs} from "./kit/PanelShell";
import {Button} from "./kit/Button";
import {Field} from "./kit/Field";
import {InlineError} from "./kit/InlineError";
import {Select, TextInput} from "./kit/inputs";
import {cx} from "./kit/class-names";
import {useCommitFieldRegistration, useCommitFieldScope} from "./kit/use-commit-field";
import {
  ChartDataIconButton,
  ChartRangeField,
  ChartSeriesColorIcon,
  ChartSeriesRow,
  getChartTypeLabel,
  targetsEqual,
} from "./chart-series-editor";
import type {
  RangeEdit,
  RangeEditTarget,
} from "./chart-series-editor";
import {
  AddIcon,
  DeleteIcon,
} from "./icons";
import type {ChartEditorSelectionSnapshot} from "./chart-editor-contract";
import { useReferencePickerInteractions } from "./use-reference-picker-interactions";
import type {SpreadsheetSelectionSnapshot} from "./chart-editor-contract";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

const ORIENTATION_OPTIONS: readonly ChartSourceOrientation[] = ["columns", "rows"];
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
  selection,
  selectionService,
  returnFocusToGrid,
  displayLanguage,
}: {
  model: ChartEditorPanelModel;
  onCollapse: () => void;
  selection: ChartEditorSelectionSnapshot;
  selectionService: {capture(): SpreadsheetSelectionSnapshot; restore(snapshot: SpreadsheetSelectionSnapshot): void};
  returnFocusToGrid: () => void;
  displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage);
  const { viewModel } = model;
  const [lastViewModel, setLastViewModel] =
    useState<WorkbookChartPanelReadModel | null>(null);
  const [rangeEdit, setRangeEdit] = useState<RangeEdit | null>(null);
  const [pending, setPending] = useState<PendingSeries | null>(null);
  const [expandedSeries, setExpandedSeries] = useState<number | "new" | null>(null);
  const [activeEditorTab, setActiveEditorTab] = useState<"customize" | "setup">("setup");
  const selectionBaselineRef = useRef<string | null>(null);
  const draftSelectionRef = useRef<typeof selection | null>(null);
  const selectionBeforePickRef = useRef<SpreadsheetSelectionSnapshot | null>(null);
  const cancelRangeEditRef = useRef<(() => void) | null>(null);
  const startRangeEditRef = useRef<((target: RangeEditTarget, picking: boolean) => void) | null>(null);
  const autoArmedObjectIdRef = useRef<string | null>(null);
  const activeViewModel = viewModel ?? (rangeEdit ? lastViewModel : null);
  const commandState = useChartEditorCommands(model.actions, activeViewModel?.objectId);
  const actions = commandState.commands, fieldActions = commandState.fieldCommands;
  const rangeCommitRef = useRef<object | null>(null);
  const [rangeCommitPending, setRangeCommitPending] = useState(false);
  useEffect(() => {
    rangeCommitRef.current = null;
    setRangeCommitPending(false);
    return () => { rangeCommitRef.current = null; };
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
    startRangeEditRef.current?.({ kind: "source" }, true);
  }, [viewModel]);

  // Highlight the range being edited (dashed, in the color of what it feeds),
  // or every chart range at once: series values in the series color, labels in
  // grey.
  useEffect(() => () => {model.referenceCommands.highlight(null);}, [model.referenceCommands]);
  useEffect(() => {
    const target = rangeEdit?.target;
    model.referenceCommands.highlight(activeViewModel ? {objectId: activeViewModel.objectId,
      ...(rangeEdit && target ? {draft: {text: rangeEdit.text,
        sheetId: rangeEdit.pickedSheetId ?? getRangeEditTargetSheetId(target, activeViewModel) ?? activeViewModel.activeSheetId,
        target: target.kind === "values" ? {kind: target.kind, seriesPosition: target.seriesIndex}
          : "seriesIndex" in target ? {kind: target.kind, seriesPosition: target.seriesIndex} : target}} : {})} : null);
  }, [activeViewModel, model.referenceCommands, rangeEdit]);

  // While picking, mirror the live grid selection into the edited field.
  useEffect(() => {
    if (!rangeEdit?.picking) return;
    if (selection.selectionRanges.length !== 1) return;

    const selectionKey = getSelectionSnapshotKey(selection.activeSheetId, selection.selectionRanges);
    if (!draftSelectionRef.current && selectionBaselineRef.current === selectionKey) return;

    const range = selection.selectionRanges[0];
    if (!range) return;
    draftSelectionRef.current = {
      activeSheetId: selection.activeSheetId,
      selectionRanges: selection.selectionRanges.map((selectedRange) => ({
        start: { ...selectedRange.start },
        end: { ...selectedRange.end },
      })),
    };

    const text = actions.formatSourceRange(range);
    setRangeEdit((current) => (
      current?.picking && (current.text !== text || current.pickedSheetId !== selection.activeSheetId)
        ? { ...current, invalid: false, pickedSheetId: selection.activeSheetId, text }
        : current
    ));
  }, [
    actions,
    rangeEdit?.picking,
    selection,
  ]);

  useReferencePickerInteractions({
    active: Boolean(rangeEdit?.picking),
    onCancel: () => cancelRangeEditRef.current?.(),
  });

  // A typed range that differs from the chart is a draft of the panel: a switch or close commits it first (picking
  // stays with the picker until slice 9's pick API).
  // A tab change is like a switch: drafts commit first; one that cannot keeps its tab open with the Fix-or-revert line.
  const draftScope = useCommitFieldScope();
  const changeTab = (tab: "customize" | "setup") => {
    if (!draftScope?.isDirty()) {setActiveEditorTab(tab); return;}
    void draftScope.flush().then(clean => {if (clean) setActiveEditorTab(tab); else draftScope.setBlocked(true);});
  };
  const rangeDraftRef = useRef<{isDirty(): boolean; commit(): Promise<boolean>; revert(): void}>({isDirty: () => false, commit: async () => true, revert: () => {}});
  useCommitFieldRegistration({element: () => null, isDirty: () => rangeDraftRef.current.isDirty(),
    commit: () => rangeDraftRef.current.commit(), revert: () => rangeDraftRef.current.revert()}, rangeEdit);

  if (!activeViewModel) return null;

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

  const commitRangeEdit = (edit: RangeEdit): boolean | Promise<boolean> => {
    if (rangeCommitRef.current) return false;
    const token = {};
    const settle = (command: () => boolean | Promise<boolean>, onSuccess = succeed): boolean | Promise<boolean> => {
      let result: boolean | Promise<boolean>;
      try { result = command(); } catch { return fail(); }
      // Only a throw or rejection is invalid; a resolved false is an unchanged (equivalent) reference: settled.
      if (typeof result === "boolean") return onSuccess();
      rangeCommitRef.current = token;
      setRangeCommitPending(true);
      return Promise.resolve(result).then(() => {
        if (rangeCommitRef.current !== token) return false;
        return onSuccess();
      }, () => rangeCommitRef.current === token ? fail() : false).finally(() => {
        if (rangeCommitRef.current === token) {
          rangeCommitRef.current = null;
          setRangeCommitPending(false);
        }
      });
    };
    const fail = () => {
      setRangeEdit({ ...edit, invalid: true });
      return false;
    };
    const succeed = () => {
      selectionBaselineRef.current = null;
      draftSelectionRef.current = null;
      const selectionBeforePick = selectionBeforePickRef.current;
      selectionBeforePickRef.current = null;
      setRangeEdit(null);
      if (selectionBeforePick) {
        selectionService.restore(selectionBeforePick);
        actions.selectObject(activeViewModel.objectId);
      }
      return true;
    };

    const raw = edit.text.trim();
    const target = edit.target;
    const adding = target.kind === "values" && target.seriesIndex === "new";
    return settle(() => model.referenceCommands.submit({objectId: activeViewModel.objectId,
      sheetId: edit.pickedSheetId ?? getRangeEditTargetSheetId(target, activeViewModel) ?? activeViewModel.activeSheetId,
      text: raw, target: target.kind === "values" ? {kind: target.kind, seriesPosition: target.seriesIndex}
        : "seriesIndex" in target ? {kind: target.kind, seriesPosition: target.seriesIndex} : target,
      ...(adding ? {newSeries: {name: pending?.name.trim() || undefined,
        color: pending?.color ?? activeViewModel.seriesColorPalette[0] ?? "#4285f4"}} : {})}), () => {
        if (adding) {setPending(null); setExpandedSeries(activeViewModel.series.length);}
        return succeed();
      });
  };

  const cancelRangeEdit = () => {
    rangeCommitRef.current = null;
    setRangeCommitPending(false);
    selectionBaselineRef.current = null;
    draftSelectionRef.current = null;
    const selectionBeforePick = selectionBeforePickRef.current;
    selectionBeforePickRef.current = null;
    setRangeEdit(null);
    if (selectionBeforePick) {
      selectionService.restore(selectionBeforePick);
      actions.selectObject(activeViewModel.objectId);
    } else if (!viewModel && lastViewModel) {
      actions.selectObject(lastViewModel.objectId);
    }
  };

  const startRangeEdit = (target: RangeEditTarget, picking: boolean) => {
    if (rangeCommitRef.current) return;
    if (rangeEdit && !targetsEqual(rangeEdit.target, target)
      && rangeEdit.text !== modelRangeText(rangeEdit.target)) {
      if (commitRangeEdit(rangeEdit) !== true) return;
    }
    setLastViewModel(activeViewModel);
    selectionBeforePickRef.current = picking ? selectionService.capture() : null;
    selectionBaselineRef.current = getSelectionSnapshotKey(
      selection.activeSheetId,
      selection.selectionRanges,
    );
    draftSelectionRef.current = null;
    setRangeEdit({
      invalid: false,
      pickedSheetId: null,
      picking,
      target,
      text: modelRangeText(target),
    });
  };

  const commitPickedSelection = () => {
    if (!rangeEdit?.picking) return;
    const draftSelection = draftSelectionRef.current;
    const range = draftSelection?.selectionRanges[0];
    if (!draftSelection || !range) {
      cancelRangeEdit();
      return;
    }
    commitRangeEdit({
      ...rangeEdit,
      pickedSheetId: draftSelection.activeSheetId,
      text: actions.formatSourceRange(range),
    });
  };

  const togglePicking = (target: RangeEditTarget) => {
    if (rangeEdit && targetsEqual(rangeEdit.target, target)) {
      if (rangeEdit.picking) {
        commitPickedSelection();
        return;
      }
      selectionBeforePickRef.current = selectionService.capture();
      selectionBaselineRef.current = getSelectionSnapshotKey(
        selection.activeSheetId,
        selection.selectionRanges,
      );
      draftSelectionRef.current = null;
      setRangeEdit({ ...rangeEdit, picking: true });
      return;
    }
    startRangeEdit(target, true);
  };

  const changeRangeText = (target: RangeEditTarget, text: string) => {
    rangeCommitRef.current = null;
    setRangeCommitPending(false);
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

  cancelRangeEditRef.current = cancelRangeEdit;
  startRangeEditRef.current = startRangeEdit;
  rangeDraftRef.current = {
    isDirty: () => !!rangeEdit && !rangeEdit.picking && rangeEdit.text !== modelRangeText(rangeEdit.target),
    commit: async () => !rangeEdit || await commitRangeEdit(rangeEdit) === true,
    revert: cancelRangeEdit,
  };
  const closePanel = () => {
    rangeCommitRef.current = null;
    setRangeCommitPending(false);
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
      busy={rangeCommitPending || commandState.pending > 0}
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
              disabled={activeViewModel.namedRangeSourceOptions.length === 0}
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
                  <option key={option.name} value={option.name}>
                    {option.name} · {option.sheetNames?.join(", ") ?? option.sheetName}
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
          <ChartTextCommitField label={t("chartEditor.labelNumberFormat")} testId="chart-editor-label-number-format"
            value={activeViewModel.dataLabelOptions.numberFormat} {...chartOptionalText} placeholder={t("chartEditor.automatic")}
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

function getSelectionSnapshotKey(
  activeSheetId: string,
  ranges: readonly Pick<SelectionRange, "start" | "end">[],
): string {
  return JSON.stringify({
    activeSheetId,
    ranges,
  });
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
