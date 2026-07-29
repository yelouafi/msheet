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
  SpreadsheetPivotTableFieldArea,
  SpreadsheetPivotTableFieldAreaItemReadModel,
  SpreadsheetPivotTableFieldCommand,
  SpreadsheetPivotTableFieldCommandErrorCode,
} from "./spreadsheet-ui-session";
import { ChangePivotTableSourceDialog } from "./ChangePivotTableSourceDialog";
import {
  DragHandleIcon,
  FilterIcon,
  GearIcon,
  MoreIcon,
} from "./icons";
import { MovePivotTableDialog } from "./MovePivotTableDialog";
import { PivotTableCommandMenu } from "./PivotTableCommandMenu";
import { PivotTableFilterMenu } from "./PivotTableFilterMenu";
import {
  PivotTableValueFieldSettingsDialog,
} from "./PivotTableValueFieldSettingsDialog";
import { usePivotTableFieldListModel } from "./use-pivot-table-model";
import { useUiStrings } from "./ui-i18n";

const PIVOT_FIELD_AREAS: readonly SpreadsheetPivotTableFieldArea[] = [
  "filters",
  "columns",
  "rows",
  "values",
];

type PivotFieldDragSource =
  | {
      kind: "available";
      fieldId: string;
      label: string;
      allowedAreas: readonly SpreadsheetPivotTableFieldArea[];
    }
  | {
      kind: "placed";
      fieldId: string;
      itemId: string;
      label: string;
      fromArea: SpreadsheetPivotTableFieldArea;
      fromIndex: number;
      allowedAreas: readonly SpreadsheetPivotTableFieldArea[];
    };

interface PivotFieldDropTarget {
  area: SpreadsheetPivotTableFieldArea;
  index: number;
  valid: boolean;
}

interface PivotFieldDragState {
  pointerId: number;
  x: number;
  y: number;
  source: PivotFieldDragSource;
  target: PivotFieldDropTarget | null;
}

function isPivotFieldArea(
  value: string | null,
): value is SpreadsheetPivotTableFieldArea {
  return value !== null
    && PIVOT_FIELD_AREAS.includes(value as SpreadsheetPivotTableFieldArea);
}

function resolvePivotFieldDropTarget(
  eventTarget: EventTarget | null,
  clientX: number,
  clientY: number,
  source: PivotFieldDragSource,
): PivotFieldDropTarget | null {
  let element = eventTarget instanceof Element ? eventTarget : null;
  let areaElement = element?.closest<HTMLElement>("[data-pivot-drop-area]")
    ?? null;
  if (!areaElement && typeof document.elementFromPoint === "function") {
    element = document.elementFromPoint(clientX, clientY);
    areaElement = element?.closest<HTMLElement>("[data-pivot-drop-area]")
      ?? null;
  }
  if (!areaElement) return null;

  const area = areaElement.getAttribute("data-pivot-drop-area");
  if (!isPivotFieldArea(area)) return null;
  const items = Array.from(
    areaElement.querySelectorAll<HTMLElement>("[data-pivot-drop-item]"),
  );
  const beforeIndex = items.findIndex((item) => {
    const rect = item.getBoundingClientRect();
    return clientY < rect.top + (rect.height / 2);
  });
  const index = beforeIndex < 0 ? items.length : beforeIndex;
  return {
    area,
    index,
    valid: source.allowedAreas.includes(area),
  };
}

function createPlacedFieldDragSource(
  area: SpreadsheetPivotTableFieldArea,
  index: number,
  item: SpreadsheetPivotTableFieldAreaItemReadModel,
): PivotFieldDragSource {
  return {
    kind: "placed",
    fieldId: item.fieldId,
    itemId: item.id,
    label: item.label,
    fromArea: area,
    fromIndex: index,
    allowedAreas: [
      area,
      ...item.moveCommands.map((option) => option.area),
    ],
  };
}

function FieldAreaItem({
  area,
  index,
  item,
  isDragging,
  onCommand,
  onDragStart,
  onOpenFilter,
  onOpenValueFieldSettings,
}: {
  area: SpreadsheetPivotTableFieldArea;
  index: number;
  item: SpreadsheetPivotTableFieldAreaItemReadModel;
  isDragging: boolean;
  onCommand(command: SpreadsheetPivotTableFieldCommand): void;
  onDragStart(
    source: PivotFieldDragSource,
    event: ReactPointerEvent<HTMLButtonElement>,
  ): void;
  onOpenFilter(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
    anchor: HTMLElement,
  ): void;
  onOpenValueFieldSettings(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
  ): void;
}) {
  const { t } = useUiStrings();
  return (
    <div
      data-testid={`pivot-area-item-${item.id}`}
      data-pivot-drop-item=""
      className={`group space-y-1 rounded-md border border-gray-200 bg-white p-1.5 text-[12px] text-gray-800 shadow-sm transition-opacity ${
        isDragging ? "opacity-40" : ""
      }`}
    >
      <div className="relative flex min-w-0 items-center gap-1">
        <button
          type="button"
          tabIndex={-1}
          data-testid={`pivot-drag-item-${item.id}`}
          aria-label={t("pivotTable.dragField", { label: item.label })}
          title={t("pivotTable.dragField", { label: item.label })}
          className="flex h-5 w-4 shrink-0 touch-none cursor-grab items-center justify-center rounded text-gray-400 hover:bg-gray-100 hover:text-gray-700 active:cursor-grabbing"
          onPointerDown={(event) => {
            onDragStart(
              createPlacedFieldDragSource(area, index, item),
              event,
            );
          }}
        >
          <DragHandleIcon />
        </button>
        <span className="min-w-0 flex-1 truncate px-1" title={item.label}>
          {item.label}
        </span>
        {item.filter ? (
          <button
            type="button"
            data-testid={`pivot-filter-${item.id}`}
            aria-label={t("pivotTable.filterField", { label: item.label })}
            title={t("pivotTable.filterField", { label: item.label })}
            className={`flex h-5 w-5 items-center justify-center rounded hover:bg-blue-50 hover:text-blue-700 ${
              item.filter.isActive ? "text-blue-700" : "text-gray-500"
            }`}
            onClick={(event) => onOpenFilter(item, event.currentTarget)}
          >
            <FilterIcon />
          </button>
        ) : null}
        {item.captionCommand ? (
          <button
            type="button"
            data-testid={`pivot-caption-${item.id}`}
            aria-label={t("pivotTable.valueFieldSettingsFor", {
              label: item.label,
            })}
            title={t("pivotTable.valueFieldSettings")}
            className="pointer-events-none absolute right-[64px] top-0 z-10 flex h-5 w-5 items-center justify-center rounded bg-white text-gray-500 opacity-0 shadow-sm transition-opacity hover:bg-gray-100 hover:text-gray-800 group-hover:pointer-events-auto group-hover:opacity-100 group-focus-within:pointer-events-auto group-focus-within:opacity-100"
            onClick={() => onOpenValueFieldSettings(item)}
          >
            <GearIcon />
          </button>
        ) : null}
        <button
          type="button"
          disabled={!item.moveUpCommand}
          aria-label={t("pivotTable.moveFieldUp", { label: item.label })}
          title={t("pivotTable.moveUp")}
          className="h-5 w-5 rounded text-[11px] text-gray-500 hover:bg-gray-100 disabled:cursor-default disabled:opacity-25"
          onClick={() => {
            if (item.moveUpCommand) onCommand(item.moveUpCommand);
          }}
        >
          ↑
        </button>
        <button
          type="button"
          disabled={!item.moveDownCommand}
          aria-label={t("pivotTable.moveFieldDown", { label: item.label })}
          title={t("pivotTable.moveDown")}
          className="h-5 w-5 rounded text-[11px] text-gray-500 hover:bg-gray-100 disabled:cursor-default disabled:opacity-25"
          onClick={() => {
            if (item.moveDownCommand) onCommand(item.moveDownCommand);
          }}
        >
          ↓
        </button>
        <button
          type="button"
          disabled={!item.removeCommand}
          aria-label={t("pivotTable.removeField", { label: item.label })}
          title={item.removeCommand
            ? t("pivotTable.remove")
            : t("pivotTable.error.minimumMeasure")}
          className="h-5 w-5 rounded text-[14px] leading-none text-gray-500 hover:bg-red-50 hover:text-red-700 disabled:cursor-default disabled:opacity-25"
          onClick={() => {
            if (item.removeCommand) onCommand(item.removeCommand);
          }}
        >
          ×
        </button>
      </div>

      {item.aggregationCommands ? (
        <select
          data-testid={`pivot-aggregation-${item.id}`}
          value={item.aggregation}
          aria-label={t("pivotTable.summarizeField", { label: item.label })}
          className="h-7 w-full rounded border border-gray-200 bg-white px-1.5 text-[11px] text-gray-700 outline-none focus:border-blue-400"
          onChange={(event) => {
            const option = item.aggregationCommands?.find(
              (candidate) => candidate.aggregation === event.currentTarget.value,
            );
            if (option) onCommand(option.command);
          }}
        >
          {item.aggregationCommands.map((option) => (
            <option key={option.aggregation} value={option.aggregation}>
              {t(`pivotTable.aggregation.${option.aggregation}`)}
            </option>
          ))}
        </select>
      ) : null}

      <select
        data-testid={`pivot-move-${item.id}`}
        defaultValue=""
        disabled={item.moveCommands.length === 0}
        aria-label={t("pivotTable.moveField", { label: item.label })}
        className="h-7 w-full rounded border border-gray-200 bg-white px-1.5 text-[11px] text-gray-700 outline-none focus:border-blue-400 disabled:bg-gray-50 disabled:text-gray-400"
        onChange={(event) => {
          const option = item.moveCommands.find(
            (candidate) => candidate.area === event.currentTarget.value,
          );
          event.currentTarget.value = "";
          if (option) onCommand(option.command);
        }}
      >
        <option value="">{t("pivotTable.moveTo")}</option>
        {item.moveCommands.map((option) => (
          <option key={option.area} value={option.area}>
            {t(`pivotTable.area.${option.area}`)}
          </option>
        ))}
      </select>
    </div>
  );
}

function FieldArea({
  area,
  dragState,
  items,
  onCommand,
  onDragStart,
  onOpenFilter,
  onOpenValueFieldSettings,
}: {
  area: SpreadsheetPivotTableFieldArea;
  dragState: PivotFieldDragState | null;
  items: readonly SpreadsheetPivotTableFieldAreaItemReadModel[];
  onCommand(command: SpreadsheetPivotTableFieldCommand): void;
  onDragStart(
    source: PivotFieldDragSource,
    event: ReactPointerEvent<HTMLButtonElement>,
  ): void;
  onOpenFilter(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
    anchor: HTMLElement,
  ): void;
  onOpenValueFieldSettings(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
  ): void;
}) {
  const { t } = useUiStrings();
  const dropTarget = dragState?.target?.area === area
    ? dragState.target
    : null;
  const showDropIndicator = dropTarget?.valid === true;
  return (
    <section className="flex min-h-0 flex-col">
      <h3 className="mb-1 shrink-0 text-[12px] font-semibold text-gray-600">
        {t(`pivotTable.area.${area}`)}
      </h3>
      <div
        data-testid={`pivot-area-${area}`}
        data-pivot-drop-area={area}
        data-pivot-drop-state={dropTarget
          ? dropTarget.valid ? "valid" : "invalid"
          : undefined}
        className={`relative min-h-0 flex-1 overflow-y-auto rounded-md border border-dashed bg-gray-50/70 p-1.5 transition-colors ${
          dropTarget
            ? dropTarget.valid
              ? "border-green-600 bg-green-50/70 ring-1 ring-green-600/20"
              : "border-red-500 bg-red-50/60 ring-1 ring-red-500/20"
            : "border-gray-300"
        }`}
      >
        {dropTarget && !dropTarget.valid ? (
          <span className="pointer-events-none absolute right-1 top-1 z-10 rounded bg-red-100 px-1.5 py-0.5 text-[9px] font-medium text-red-700">
            {t("pivotTable.dropNotAllowed")}
          </span>
        ) : null}
        {items.length > 0 ? (
          <div className="space-y-1">
            {items.map((item, index) => (
              <div key={item.id} className="space-y-1">
                {showDropIndicator && dropTarget.index === index ? (
                  <div
                    data-testid={`pivot-drop-indicator-${area}-${index}`}
                    className="h-0 rounded-full border-t-2 border-green-600 shadow-[0_0_0_1px_rgba(255,255,255,0.9)]"
                  />
                ) : null}
                <FieldAreaItem
                  area={area}
                  index={index}
                  item={item}
                  isDragging={
                    dragState?.source.kind === "placed"
                    && dragState.source.itemId === item.id
                  }
                  onCommand={onCommand}
                  onDragStart={onDragStart}
                  onOpenFilter={onOpenFilter}
                  onOpenValueFieldSettings={onOpenValueFieldSettings}
                />
              </div>
            ))}
            {showDropIndicator && dropTarget.index === items.length ? (
              <div
                data-testid={`pivot-drop-indicator-${area}-${items.length}`}
                className="h-0 rounded-full border-t-2 border-green-600 shadow-[0_0_0_1px_rgba(255,255,255,0.9)]"
              />
            ) : null}
          </div>
        ) : (
          <>
            {showDropIndicator ? (
              <div
                data-testid={`pivot-drop-indicator-${area}-0`}
                className="h-0 rounded-full border-t-2 border-green-600 shadow-[0_0_0_1px_rgba(255,255,255,0.9)]"
              />
            ) : null}
            <p className="px-1 py-1.5 text-[11px] text-gray-400">
              {t("pivotTable.noFields")}
            </p>
          </>
        )}
      </div>
    </section>
  );
}

function getPivotTableCommandErrorMessage(
  code:
    | SpreadsheetPivotTableCommandErrorCode
    | SpreadsheetPivotTableFieldCommandErrorCode,
  t: ReturnType<typeof useUiStrings>["t"],
): string {
  switch (code) {
    case "minimumMeasure":
      return t("pivotTable.error.minimumMeasure");
    case "duplicatePlacement":
      return t("pivotTable.error.duplicatePlacement");
    case "invalidCaption":
      return t("pivotTable.error.invalidCaption");
    case "refreshFailed":
      return t("pivotTable.error.refreshFailed");
    case "invalidDestination":
      return t("pivotTable.error.invalidDestination");
    case "moveFailed":
      return t("pivotTable.error.moveFailed");
    case "invalidSource":
      return t("pivotTable.error.invalidChangeSource");
    case "changeSourceFailed":
      return t("pivotTable.error.changeSourceFailed");
    case "deleteFailed":
      return t("pivotTable.error.deleteFailed");
    default:
      return t("pivotTable.error.fieldUpdateFailed");
  }
}

export function PivotTableFieldListPanel() {
  const { t } = useUiStrings();
  const { actions, viewModel } = usePivotTableFieldListModel();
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
  const [changeSourceDialogOpen, setChangeSourceDialogOpen] = useState(false);
  const [moveDialogOpen, setMoveDialogOpen] = useState(false);
  const [openValueFieldSettingsId, setOpenValueFieldSettingsId] =
    useState<string | null>(null);
  const [openFilter, setOpenFilter] = useState<{
    itemId: string;
    anchorRect: DOMRect;
  } | null>(null);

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

  if (!viewModel) return null;

  const dispatchCommand = (command: SpreadsheetPivotTableFieldCommand) => {
    const result = actions.dispatchFieldCommand(command);
    setErrorCode(result.ok ? null : result.code);
    return result;
  };
  const dispatchPivotTableCommand = (command: SpreadsheetPivotTableCommand) => {
    const result = actions.dispatchCommand(command);
    setErrorCode(result.ok ? null : result.code);
    return result;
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

  return (
    <aside
      role="complementary"
      aria-label={t("pivotTable.fieldListTitle")}
      data-testid="pivot-table-field-list"
      className="relative flex w-[360px] shrink-0 flex-col border-l border-gray-300 bg-white"
    >
      <div className="flex items-start gap-2 border-b border-gray-200 px-3 py-2.5">
        <div className="min-w-0 flex-1">
          <h2 className="truncate text-[15px] font-semibold text-gray-900">
            {viewModel.name}
          </h2>
          <p className="mt-0.5 truncate text-[11px] text-gray-500">
            {viewModel.sourceLabel}
          </p>
        </div>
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
      </div>

      <div className="flex min-h-0 flex-1 flex-col gap-3 overflow-hidden p-3">
        {errorCode ? (
          <p
            role="alert"
            className="rounded-md border border-red-200 bg-red-50 px-2.5 py-2 text-[11px] text-red-700"
          >
            {getPivotTableCommandErrorMessage(errorCode, t)}
          </p>
        ) : null}

        <div className="grid min-h-0 flex-1 grid-rows-[minmax(132px,0.7fr)_minmax(0,2fr)] gap-3">
          <section className="flex min-h-0 flex-col">
            <h3 className="mb-1 shrink-0 text-[10px] font-semibold uppercase tracking-wide text-gray-500">
              {t("pivotTable.availableFields")}
            </h3>
            <div className="min-h-0 flex-1 overflow-y-auto rounded-md border border-gray-200 bg-white">
              {viewModel.fields.map((field) => (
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
                    {field.isNumeric ? "#" : "Aa"}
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
                        {t(`pivotTable.area.${option.area}`)}
                      </option>
                    ))}
                  </select>
                </div>
              ))}
            </div>
          </section>

          <div className="grid min-h-0 grid-cols-2 grid-rows-2 gap-3">
            {PIVOT_FIELD_AREAS.map((area) => (
              <FieldArea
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
                onOpenValueFieldSettings={(item) => {
                  setOpenValueFieldSettingsId(item.id);
                }}
              />
            ))}
          </div>
        </div>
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
          refreshCommand={viewModel.refreshCommand}
          onClose={() => setCommandMenuAnchor(null)}
          onChangeSource={() => setChangeSourceDialogOpen(true)}
          onCommand={dispatchPivotTableCommand}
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
      {openValueFieldSettingsItem?.captionCommand ? (
        <PivotTableValueFieldSettingsDialog
          command={openValueFieldSettingsItem.captionCommand}
          onClose={() => setOpenValueFieldSettingsId(null)}
          onCommand={dispatchCommand}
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
