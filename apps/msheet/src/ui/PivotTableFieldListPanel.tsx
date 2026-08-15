import {
  useEffect,
  useRef,
  useState,
  type PointerEvent as ReactPointerEvent,
} from "react";
import { createPortal } from "react-dom";
import type {
  SpreadsheetPivotTableCommand,
  SpreadsheetPivotTableCommandErrorCode,
  SpreadsheetPivotTableFieldCommand,
  SpreadsheetPivotTableFieldCommandErrorCode,
} from "./spreadsheet-ui-session";
import { ChangePivotTableSourceDialog } from "./ChangePivotTableSourceDialog";
import {
  ChartIcon,
  DragHandleIcon,
  FilterIcon,
  MoreIcon,
  SearchIcon,
  TimelineIcon,
} from "./icons";
import { DuplicatePivotTableDialog } from "./DuplicatePivotTableDialog";
import { MovePivotTableDialog } from "./MovePivotTableDialog";
import {
  PIVOT_FIELD_AREAS,
  PivotTableFieldArea,
  resolvePivotFieldDropTarget,
  type PivotFieldDragSource,
  type PivotFieldDragState,
} from "./PivotTableFieldAreas";
import { PivotTableCommandMenu } from "./PivotTableCommandMenu";
import { PivotTableFilterMenu } from "./PivotTableFilterMenu";
import {
  PivotTableGrandTotalsControl,
} from "./PivotTableGrandTotalsControl";
import {
  PivotTableReportLayoutControl,
} from "./PivotTableReportLayoutControl";
import { PivotTableStyleControl } from "./PivotTableStyleControl";
import { PivotTableLabelFilterDialog } from "./PivotTableLabelFilterDialog";
import {
  PivotTableManualGroupingDialog,
} from "./PivotTableManualGroupingDialog";
import {
  PivotTableNumericGroupingDialog,
} from "./PivotTableNumericGroupingDialog";
import { getPivotTableCommandErrorMessage } from "./pivot-table-error-message";
import {
  PivotTableValueFieldSettingsDialog,
} from "./PivotTableValueFieldSettingsDialog";
import {
  usePivotChartInsertModel,
  usePivotSlicerInsertModel,
  usePivotTimelineInsertModel,
} from "./use-pivot-table-model";
import type { PivotTableFieldListModel } from "./use-pivot-table-model";
import { useUiStrings } from "./ui-i18n";
import { InspectorPanelHeader } from "./inspector-primitives";
import { publishUiFeedback } from "../ui-feedback";

export function PivotTableFieldListPanel({
  model,
  onCollapse,
}: {
  model: PivotTableFieldListModel;
  onCollapse: () => void;
}) {
  const { t } = useUiStrings();
  const { actions, viewModel } = model;
  const pivotChartInsert = usePivotChartInsertModel();
  const slicerInsert = usePivotSlicerInsertModel();
  const timelineInsert = usePivotTimelineInsertModel();
  const [errorCode, setErrorCode] =
    useState<
      | SpreadsheetPivotTableCommandErrorCode
      | SpreadsheetPivotTableFieldCommandErrorCode
      | null
    >(null);
  const [fieldDragState, setFieldDragState] =
    useState<PivotFieldDragState | null>(null);
  const fieldDragRef = useRef<PivotFieldDragState | null>(null);
  const fieldDropHandlerRef = useRef<(state: PivotFieldDragState) => void>(
    () => undefined,
  );
  const previousBodyInteractionRef = useRef<{
    cursor: string;
    userSelect: string;
  } | null>(null);
  const [commandMenuAnchor, setCommandMenuAnchor] = useState<DOMRect | null>(null);
  const [slicerMenuOpen, setSlicerMenuOpen] = useState(false);
  const [timelineMenuOpen, setTimelineMenuOpen] = useState(false);
  const [changeSourceDialogOpen, setChangeSourceDialogOpen] = useState(false);
  const [duplicateDialogOpen, setDuplicateDialogOpen] = useState(false);
  const [moveDialogOpen, setMoveDialogOpen] = useState(false);
  const [openValueFieldSettingsId, setOpenValueFieldSettingsId] =
    useState<string | null>(null);
  const [openLabelFilterFieldId, setOpenLabelFilterFieldId] =
    useState<string | null>(null);
  const [openManualGroupingFieldId, setOpenManualGroupingFieldId] =
    useState<string | null>(null);
  const [openNumericGroupingFieldId, setOpenNumericGroupingFieldId] =
    useState<string | null>(null);
  const [openFilter, setOpenFilter] = useState<{
    itemId: string;
    anchorRect: DOMRect;
  } | null>(null);
  const [fieldSearch, setFieldSearch] = useState("");
  const announcedErrorRef = useRef<string | null>(null);

  useEffect(() => {
    const restoreBodyInteraction = () => {
      const previousBodyInteraction = previousBodyInteractionRef.current;
      if (previousBodyInteraction) {
        document.body.style.cursor = previousBodyInteraction.cursor;
        document.body.style.userSelect = previousBodyInteraction.userSelect;
        previousBodyInteractionRef.current = null;
      }
    };
    const clearFieldDrag = () => {
      fieldDragRef.current = null;
      setFieldDragState(null);
      restoreBodyInteraction();
    };
    const handlePointerMove = (event: PointerEvent) => {
      const current = fieldDragRef.current;
      if (!current || event.pointerId !== current.pointerId) return;
      event.preventDefault();
      const next: PivotFieldDragState = {
        ...current,
        x: event.clientX,
        y: event.clientY,
        target: resolvePivotFieldDropTarget(
          event.target,
          event.clientX,
          event.clientY,
          current.source,
        ),
      };
      fieldDragRef.current = next;
      setFieldDragState(next);
    };
    const handlePointerUp = (event: PointerEvent) => {
      const current = fieldDragRef.current;
      if (!current || event.pointerId !== current.pointerId) return;
      event.preventDefault();
      const completed: PivotFieldDragState = {
        ...current,
        x: event.clientX,
        y: event.clientY,
        target: resolvePivotFieldDropTarget(
          event.target,
          event.clientX,
          event.clientY,
          current.source,
        ),
      };
      clearFieldDrag();
      if (completed.target?.valid) {
        fieldDropHandlerRef.current(completed);
      }
    };
    const handlePointerCancel = (event: PointerEvent) => {
      const current = fieldDragRef.current;
      if (!current || event.pointerId !== current.pointerId) return;
      clearFieldDrag();
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape" || !fieldDragRef.current) return;
      event.preventDefault();
      clearFieldDrag();
    };
    const handleBlur = () => {
      if (fieldDragRef.current) clearFieldDrag();
    };

    window.addEventListener("pointermove", handlePointerMove, true);
    window.addEventListener("pointerup", handlePointerUp, true);
    window.addEventListener("pointercancel", handlePointerCancel, true);
    window.addEventListener("keydown", handleKeyDown, true);
    window.addEventListener("blur", handleBlur);
    return () => {
      window.removeEventListener("pointermove", handlePointerMove, true);
      window.removeEventListener("pointerup", handlePointerUp, true);
      window.removeEventListener("pointercancel", handlePointerCancel, true);
      window.removeEventListener("keydown", handleKeyDown, true);
      window.removeEventListener("blur", handleBlur);
      fieldDragRef.current = null;
      restoreBodyInteraction();
    };
  }, []);

  const displayedErrorCode = errorCode
    ?? (viewModel?.lastRefreshError ? "refreshFailed" : null);

  useEffect(() => {
    if (!displayedErrorCode || announcedErrorRef.current === displayedErrorCode) return;
    announcedErrorRef.current = displayedErrorCode;
    publishUiFeedback({ code: "calculationFailed" });
  }, [displayedErrorCode]);

  if (!viewModel) return null;

  const dispatchCommand = async (
    command: SpreadsheetPivotTableFieldCommand,
  ) => {
    const result = await actions.dispatchFieldCommand(command);
    setErrorCode(result.ok ? null : result.code);
    return result;
  };
  const dispatchPivotTableCommand = async (
    command: SpreadsheetPivotTableCommand,
  ) => {
    const result = await actions.dispatchCommand(command);
    setErrorCode(result.ok ? null : result.code);
    return result;
  };
  const toggleField = async (fieldId: string) => {
    const field = viewModel.fields.find((candidate) => candidate.id === fieldId);
    if (!field) return;
    const activeItems = PIVOT_FIELD_AREAS.flatMap((area) => viewModel.areas[area])
      .filter((item) => item.fieldId === fieldId && item.removeCommand);
    if (activeItems.length > 0) {
      for (const item of activeItems) {
        if (!item.removeCommand) continue;
        const result = await dispatchCommand(item.removeCommand);
        if (!result.ok) break;
      }
      return;
    }

    const preferredArea = field.isNumeric ? "values" : "rows";
    const option = field.addCommands.find((candidate) => candidate.area === preferredArea)
      ?? field.addCommands[0];
    if (option) await dispatchCommand(option.command);
  };
  fieldDropHandlerRef.current = (completed) => {
    const target = completed.target;
    if (!target?.valid) return;
    const source = completed.source;
    if (source.kind === "available") {
      const field = viewModel.fields.find(
        (candidate) => candidate.id === source.fieldId,
      );
      const option = field?.addCommands.find(
        (candidate) => candidate.area === target.area,
      );
      if (option?.command.kind === "addPivotTableField") {
        dispatchCommand({
          ...option.command,
          toIndex: target.index,
        });
      }
      return;
    }

    if (source.fromArea === target.area) {
      const itemCount = viewModel.areas[source.fromArea].length;
      let toIndex = target.index;
      if (toIndex > source.fromIndex) toIndex -= 1;
      toIndex = Math.max(0, Math.min(toIndex, itemCount - 1));
      dispatchCommand({
        kind: "reorderPivotTableField",
        pivotTableId: viewModel.pivotTableId,
        itemId: source.itemId,
        area: source.fromArea,
        toIndex,
      });
      return;
    }

    const item = viewModel.areas[source.fromArea].find(
      (candidate) => candidate.id === source.itemId,
    );
    const option = item?.moveCommands.find(
      (candidate) => candidate.area === target.area,
    );
    if (option?.command.kind === "movePivotTableField") {
      dispatchCommand({
        ...option.command,
        toIndex: target.index,
      });
    }
  };
  const startFieldDrag = (
    source: PivotFieldDragSource,
    event: ReactPointerEvent<HTMLButtonElement>,
  ) => {
    if (event.button !== 0 || fieldDragRef.current) return;
    event.preventDefault();
    previousBodyInteractionRef.current = {
      cursor: document.body.style.cursor,
      userSelect: document.body.style.userSelect,
    };
    document.body.style.cursor = "grabbing";
    document.body.style.userSelect = "none";
    const next: PivotFieldDragState = {
      pointerId: event.pointerId,
      x: event.clientX,
      y: event.clientY,
      source,
      target: null,
    };
    fieldDragRef.current = next;
    setFieldDragState(next);
  };
  const openFilterItem = openFilter
    ? viewModel.areas.filters.find((item) => item.id === openFilter.itemId)
    : null;
  const openValueFieldSettingsItem = openValueFieldSettingsId
    ? viewModel.areas.values.find(
        (item) => item.id === openValueFieldSettingsId,
      )
    : null;
  const openLabelFilterItem = openLabelFilterFieldId
    ? [
        ...viewModel.areas.rows,
        ...viewModel.areas.columns,
      ].find((item) => item.fieldId === openLabelFilterFieldId)
    : null;
  const openNumericGroupingItem = openNumericGroupingFieldId
    ? [
        ...viewModel.areas.rows,
        ...viewModel.areas.columns,
      ].find((item) => item.fieldId === openNumericGroupingFieldId)
    : null;
  const openManualGroupingItem = openManualGroupingFieldId
    ? [
        ...viewModel.areas.rows,
        ...viewModel.areas.columns,
      ].find((item) => item.fieldId === openManualGroupingFieldId)
    : null;
  const normalizedFieldSearch = fieldSearch.trim().toLocaleLowerCase();
  const visibleFields = normalizedFieldSearch
    ? viewModel.fields.filter((field) => (
        field.name.toLocaleLowerCase().includes(normalizedFieldSearch)
      ))
    : viewModel.fields;

  return (
    <aside
      role="complementary"
      aria-label={t("pivotTable.fieldListTitle")}
      aria-busy={viewModel.isComputing}
      data-testid="pivot-table-field-list"
      className="absolute inset-0 z-10 flex h-full w-full min-w-0 flex-col border-l border-gray-300 bg-white"
    >
      <InspectorPanelHeader
        title={viewModel.name}
        subtitle={viewModel.sourceLabel}
        status={<span aria-live="polite">{viewModel.isComputing ? t("pivotTable.refreshing") : ""}</span>}
        onCollapse={onCollapse}
        actions={(
          <>
          <button
            type="button"
            aria-label={t("pivotChart.insert")}
            data-testid="pivot-chart-insert-trigger"
            disabled={!pivotChartInsert.viewModel}
            className="flex h-7 w-7 shrink-0 items-center justify-center rounded-md text-gray-500 hover:bg-gray-100 hover:text-gray-800 disabled:opacity-35"
            onClick={() => {
              setSlicerMenuOpen(false);
              setTimelineMenuOpen(false);
              if (pivotChartInsert.viewModel) {
                pivotChartInsert.dispatchCommand(
                  pivotChartInsert.viewModel.command,
                );
              }
            }}
            title={t("pivotChart.insert")}
          >
            <ChartIcon />
          </button>
          <button
            type="button"
            aria-label={t("slicer.insert")}
            aria-haspopup="menu"
            aria-expanded={slicerMenuOpen}
            data-testid="pivot-slicer-insert-trigger"
            disabled={!slicerInsert.viewModel?.fields.length}
            className="flex h-7 w-7 shrink-0 items-center justify-center rounded-md text-gray-500 hover:bg-gray-100 hover:text-gray-800 disabled:opacity-35"
            onClick={() => {
              setTimelineMenuOpen(false);
              setSlicerMenuOpen((open) => !open);
            }}
            title={t("slicer.insert")}
          >
            <FilterIcon />
          </button>
          {slicerMenuOpen && slicerInsert.viewModel ? (
            <div
              role="menu"
              aria-label={t("slicer.insertFor", {
                name: slicerInsert.viewModel.pivotTableName,
              })}
              data-testid="pivot-slicer-insert-menu"
              className="absolute right-0 top-8 z-[80] w-[210px] overflow-hidden rounded-md border border-gray-200 bg-white py-1 shadow-xl"
            >
              <div className="border-b border-gray-100 px-2.5 py-1.5 text-[10px] font-semibold uppercase tracking-wide text-gray-500">
                {t("slicer.chooseField")}
              </div>
              {slicerInsert.viewModel.fields.map((field) => (
                <button
                  key={field.id}
                  type="button"
                  role="menuitem"
                  data-testid={`pivot-slicer-insert-${field.id}`}
                  className="flex w-full items-center gap-2 px-2.5 py-2 text-left text-[11px] text-gray-700 hover:bg-blue-50 hover:text-blue-900"
                  onClick={() => {
                    if (slicerInsert.dispatchCommand(field.command)) {
                      setSlicerMenuOpen(false);
                    }
                  }}
                >
                  <FilterIcon />
                  <span className="min-w-0 flex-1 truncate">{field.name}</span>
                </button>
              ))}
            </div>
          ) : null}
          <button
            type="button"
            aria-label={t("timeline.insert")}
            aria-haspopup="menu"
            aria-expanded={timelineMenuOpen}
            data-testid="pivot-timeline-insert-trigger"
            disabled={!timelineInsert.viewModel?.fields.length}
            className="flex h-7 w-7 shrink-0 items-center justify-center rounded-md text-gray-500 hover:bg-gray-100 hover:text-gray-800 disabled:opacity-35"
            onClick={() => {
              setSlicerMenuOpen(false);
              setTimelineMenuOpen((open) => !open);
            }}
            title={t("timeline.insert")}
          >
            <TimelineIcon />
          </button>
          {timelineMenuOpen && timelineInsert.viewModel ? (
            <div
              role="menu"
              aria-label={t("timeline.insertFor", {
                name: timelineInsert.viewModel.pivotTableName,
              })}
              data-testid="pivot-timeline-insert-menu"
              className="absolute right-0 top-8 z-[80] w-[210px] overflow-hidden rounded-md border border-gray-200 bg-white py-1 shadow-xl"
            >
              <div className="border-b border-gray-100 px-2.5 py-1.5 text-[10px] font-semibold uppercase tracking-wide text-gray-500">
                {t("timeline.chooseField")}
              </div>
              {timelineInsert.viewModel.fields.map((field) => (
                <button
                  key={field.id}
                  type="button"
                  role="menuitem"
                  data-testid={`pivot-timeline-insert-${field.id}`}
                  className="flex w-full items-center gap-2 px-2.5 py-2 text-left text-[11px] text-gray-700 hover:bg-blue-50 hover:text-blue-900"
                  onClick={() => {
                    if (timelineInsert.dispatchCommand(field.command)) {
                      setTimelineMenuOpen(false);
                    }
                  }}
                >
                  <TimelineIcon />
                  <span className="min-w-0 flex-1 truncate">{field.name}</span>
                </button>
              ))}
            </div>
          ) : null}
          <button
            type="button"
            aria-label={t("pivotTable.commands")}
            aria-haspopup="menu"
            aria-expanded={commandMenuAnchor !== null}
            data-testid="pivot-table-command-trigger"
            className="flex h-7 w-7 shrink-0 items-center justify-center rounded-md text-gray-500 hover:bg-gray-100 hover:text-gray-800"
            onClick={(event) => {
              const anchorRect = event.currentTarget.getBoundingClientRect();
              setCommandMenuAnchor((current) => (
                current ? null : anchorRect
              ));
            }}
          >
            <MoreIcon />
          </button>
          </>
        )}
      />

      <div className="flex min-h-0 flex-1 flex-col gap-3 overflow-hidden p-3">
        {displayedErrorCode ? (
          <p
            role="alert"
            className="rounded-md border border-red-200 bg-red-50 px-2.5 py-2 text-[11px] text-red-700"
          >
            {getPivotTableCommandErrorMessage(displayedErrorCode, t)}
          </p>
        ) : null}

        <div className="grid min-h-0 flex-1 grid-rows-[minmax(150px,1fr)_minmax(240px,1.25fr)] gap-3">
          <section className="flex min-h-0 flex-col">
            <h3 className="mb-1 shrink-0 text-[10px] font-semibold uppercase tracking-wide text-gray-500">
              {t("pivotTable.availableFields")}
            </h3>
            <label className="relative mb-1.5 block shrink-0">
              <span className="pointer-events-none absolute left-2 top-1/2 -translate-y-1/2 text-gray-400">
                <SearchIcon />
              </span>
              <input
                type="search"
                value={fieldSearch}
                data-testid="pivot-field-search"
                aria-label={t("pivotTable.searchFields")}
                placeholder={t("pivotTable.searchFields")}
                className="h-7 w-full rounded-md border border-gray-200 bg-white pl-7 pr-2 text-[11px] text-gray-800 outline-none focus:border-blue-400 focus:ring-2 focus:ring-blue-400/15"
                onChange={(event) => setFieldSearch(event.target.value)}
              />
            </label>
            <div className="min-h-0 flex-1 overflow-y-auto rounded-md border border-gray-200 bg-white">
              {visibleFields.map((field) => (
                <div
                  key={field.id}
                  data-testid={`pivot-available-field-${field.id}`}
                  className={`group relative flex h-7 items-center gap-1 border-b border-gray-100 px-1 text-[11px] text-gray-800 transition-opacity last:border-b-0 hover:bg-gray-50 focus-within:bg-gray-50 ${
                    fieldDragState?.source.kind === "available"
                    && fieldDragState.source.fieldId === field.id
                      ? "opacity-40"
                      : ""
                  }`}
                >
                  <input
                    type="checkbox"
                    checked={field.areas.length > 0}
                    aria-label={t("pivotTable.toggleField", { label: field.name })}
                    className="h-3.5 w-3.5 shrink-0 accent-green-700"
                    onChange={() => {
                      void toggleField(field.id);
                    }}
                  />
                  <button
                    type="button"
                    tabIndex={-1}
                    data-testid={`pivot-drag-field-${field.id}`}
                    aria-label={t("pivotTable.dragField", {
                      label: field.name,
                    })}
                    title={t("pivotTable.dragField", { label: field.name })}
                    className="flex h-5 w-4 shrink-0 touch-none cursor-grab items-center justify-center rounded text-gray-400 hover:bg-gray-100 hover:text-gray-700 active:cursor-grabbing"
                    onPointerDown={(event) => {
                      startFieldDrag({
                        kind: "available",
                        fieldId: field.id,
                        label: field.name,
                        allowedAreas: field.addCommands.map(
                          (option) => option.area,
                        ),
                      }, event);
                    }}
                  >
                    <DragHandleIcon />
                  </button>
                  <span
                    className={`flex h-3.5 w-3.5 shrink-0 items-center justify-center rounded text-[8px] font-semibold ${
                      field.isNumeric
                        ? "bg-blue-50 text-blue-700"
                        : "bg-gray-100 text-gray-600"
                    }`}
                  >
                    {field.kind === "date" || field.kind === "date-time"
                      ? "D"
                      : field.kind === "time"
                        ? "T"
                        : field.isNumeric ? "#" : "Aa"}
                  </span>
                  <span className="min-w-0 flex-1 truncate" title={field.name}>
                    {field.name}
                  </span>
                  <select
                    data-testid={`pivot-add-${field.id}`}
                    defaultValue=""
                    aria-label={t("pivotTable.addField", { label: field.name })}
                    className="pointer-events-none absolute right-0.5 top-0.5 h-6 w-[104px] rounded border border-gray-200 bg-white px-1 text-[10px] text-gray-600 opacity-0 shadow-sm outline-none transition-opacity group-hover:pointer-events-auto group-hover:opacity-100 group-focus-within:pointer-events-auto group-focus-within:opacity-100 focus:border-blue-400"
                    onChange={(event) => {
                      const option = field.addCommands.find(
                        (candidate) => candidate.area === event.currentTarget.value,
                      );
                      event.currentTarget.value = "";
                      if (option) dispatchCommand(option.command);
                    }}
                  >
                    <option value="">{t("pivotTable.addTo")}</option>
                    {field.addCommands.map((option) => (
                      <option key={option.area} value={option.area}>
                        {option.area === "values"
                          && field.areas.includes("values")
                          ? t("pivotTable.addAnotherValue")
                          : t(`pivotTable.area.${option.area}`)}
                      </option>
                    ))}
                  </select>
                </div>
              ))}
              {visibleFields.length === 0 ? (
                <p className="px-3 py-4 text-center text-[11px] text-gray-500">
                  {t("pivotTable.noMatchingFields")}
                </p>
              ) : null}
            </div>
          </section>

          <div className="grid min-h-0 grid-cols-2 grid-rows-2 gap-3">
            {PIVOT_FIELD_AREAS.map((area) => (
              <PivotTableFieldArea
                key={area}
                area={area}
                dragState={fieldDragState}
                items={viewModel.areas[area]}
                onCommand={dispatchCommand}
                onDragStart={startFieldDrag}
                onOpenFilter={(item, anchor) => {
                  setOpenFilter({
                    itemId: item.id,
                    anchorRect: anchor.getBoundingClientRect(),
                  });
                }}
                onOpenLabelFilter={(item) => {
                  setOpenLabelFilterFieldId(item.fieldId);
                }}
                onOpenManualGrouping={(item) => {
                  setOpenManualGroupingFieldId(item.fieldId);
                }}
                onOpenNumericGrouping={(item) => {
                  setOpenNumericGroupingFieldId(item.fieldId);
                }}
                onOpenValueFieldSettings={(item) => {
                  setOpenValueFieldSettingsId(item.id);
                }}
              />
            ))}
          </div>
        </div>
        <details className="shrink-0 rounded-md border border-gray-200 bg-gray-50/70">
          <summary
            className="flex h-8 cursor-pointer list-none items-center justify-between px-2.5 text-[11px] font-semibold text-gray-700 hover:bg-gray-100"
            data-testid="pivot-layout-style-toggle"
          >
            {t("pivotTable.advancedOptions")}
            <span aria-hidden className="text-gray-400">⌄</span>
          </summary>
          <div className="space-y-3 border-t border-gray-200 p-2.5">
            <PivotTableReportLayoutControl
              itemLabels={viewModel.itemLabels}
              reportLayout={viewModel.reportLayout}
              onCommand={dispatchPivotTableCommand}
            />
            <PivotTableGrandTotalsControl
              grandTotals={viewModel.grandTotals}
              onCommand={dispatchPivotTableCommand}
            />
            <PivotTableStyleControl
              style={viewModel.style}
              onCommand={dispatchPivotTableCommand}
            />
          </div>
        </details>
      </div>
      {openFilter && openFilterItem?.filter ? (
        <PivotTableFilterMenu
          key={`${openFilterItem.id}:${openFilterItem.filter.selectedMemberKeys.join("|")}`}
          anchorRect={openFilter.anchorRect}
          fieldLabel={openFilterItem.label}
          filter={openFilterItem.filter}
          onClose={() => setOpenFilter(null)}
          onCommand={dispatchCommand}
        />
      ) : null}
      {commandMenuAnchor ? (
        <PivotTableCommandMenu
          anchorRect={commandMenuAnchor}
          deleteCommand={viewModel.deleteCommand}
          name={viewModel.name}
          refreshAllCommand={viewModel.refreshAllCommand}
          refreshCommand={viewModel.refreshCommand}
          refreshPolicy={viewModel.refreshPolicy}
          onClose={() => setCommandMenuAnchor(null)}
          onChangeSource={() => setChangeSourceDialogOpen(true)}
          onCommand={dispatchPivotTableCommand}
          onDuplicate={() => setDuplicateDialogOpen(true)}
          onMove={() => setMoveDialogOpen(true)}
        />
      ) : null}
      {changeSourceDialogOpen ? (
        <ChangePivotTableSourceDialog
          command={viewModel.changeSourceCommand}
          name={viewModel.name}
          sheets={viewModel.destinationSheets}
          onClose={() => setChangeSourceDialogOpen(false)}
          onCommand={dispatchPivotTableCommand}
        />
      ) : null}
      {moveDialogOpen ? (
        <MovePivotTableDialog
          command={viewModel.moveCommand}
          name={viewModel.name}
          sheets={viewModel.destinationSheets}
          onClose={() => setMoveDialogOpen(false)}
          onCommand={dispatchPivotTableCommand}
        />
      ) : null}
      {duplicateDialogOpen ? (
        <DuplicatePivotTableDialog
          command={viewModel.duplicateCommand}
          name={viewModel.name}
          sheets={viewModel.destinationSheets}
          onClose={() => setDuplicateDialogOpen(false)}
          onCommand={dispatchPivotTableCommand}
        />
      ) : null}
      {openValueFieldSettingsItem?.settingsCommand ? (
        <PivotTableValueFieldSettingsDialog
          command={openValueFieldSettingsItem.settingsCommand}
          valueCalculationSettings={
            openValueFieldSettingsItem.valueCalculation!
          }
          numberFormatSettings={viewModel.numberFormatSettings}
          onClose={() => setOpenValueFieldSettingsId(null)}
          onCommand={dispatchCommand}
        />
      ) : null}
      {openLabelFilterItem?.labelFilter ? (
        <PivotTableLabelFilterDialog
          fieldLabel={openLabelFilterItem.label}
          labelFilter={openLabelFilterItem.labelFilter}
          onClose={() => setOpenLabelFilterFieldId(null)}
          onCommand={dispatchCommand}
        />
      ) : null}
      {openNumericGroupingItem?.numericGrouping ? (
        <PivotTableNumericGroupingDialog
          fieldLabel={openNumericGroupingItem.label}
          numericGrouping={openNumericGroupingItem.numericGrouping}
          onClose={() => setOpenNumericGroupingFieldId(null)}
          onCommand={dispatchCommand}
        />
      ) : null}
      {openManualGroupingItem?.manualGrouping ? (
        <PivotTableManualGroupingDialog
          fieldLabel={openManualGroupingItem.label}
          manualGrouping={openManualGroupingItem.manualGrouping}
          onClose={() => setOpenManualGroupingFieldId(null)}
          onCommand={dispatchPivotTableCommand}
        />
      ) : null}
      {fieldDragState ? createPortal(
        <div
          data-testid="pivot-field-drag-preview"
          data-pivot-drop-state={fieldDragState.target
            ? fieldDragState.target.valid ? "valid" : "invalid"
            : "idle"}
          className={`pointer-events-none fixed z-[70] max-w-[220px] truncate rounded-md border bg-white px-2.5 py-1.5 text-[11px] font-medium shadow-xl ${
            fieldDragState.target
              ? fieldDragState.target.valid
                ? "border-green-600 text-green-800"
                : "border-red-500 text-red-700"
              : "border-gray-300 text-gray-700"
          }`}
          style={{
            left: fieldDragState.x + 12,
            top: fieldDragState.y + 12,
          }}
        >
          <span>{fieldDragState.source.label}</span>
          {fieldDragState.target ? (
            <span className="ml-1.5 font-normal">
              {fieldDragState.target.valid
                ? t("pivotTable.dropInArea", {
                    area: t(`pivotTable.area.${fieldDragState.target.area}`),
                  })
                : t("pivotTable.dropNotAllowed")}
            </span>
          ) : null}
        </div>,
        document.body,
      ) : null}
    </aside>
  );
}
