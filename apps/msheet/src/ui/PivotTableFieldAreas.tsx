import {
  useEffect,
  useRef,
  useState,
  type KeyboardEvent as ReactKeyboardEvent,
  type PointerEvent as ReactPointerEvent,
  type ReactNode,
} from "react";
import { createPortal } from "react-dom";
import type {
  SpreadsheetPivotTableFieldArea,
  SpreadsheetPivotTableFieldAreaItemReadModel,
  SpreadsheetPivotTableFieldCommand,
} from "./spreadsheet-ui-session";
import {
  ChevronDownIcon,
  DragHandleIcon,
  FilterIcon,
  GearIcon,
  MoreIcon,
} from "./icons";
import { useUiStrings } from "./ui-i18n";

export const PIVOT_FIELD_AREAS:
  readonly SpreadsheetPivotTableFieldArea[] = [
    "filters",
    "columns",
    "rows",
    "values",
  ];

export type PivotFieldDragSource =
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

export interface PivotFieldDropTarget {
  area: SpreadsheetPivotTableFieldArea;
  index: number;
  valid: boolean;
}

export interface PivotFieldDragState {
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

export function resolvePivotFieldDropTarget(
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

interface FieldActionsMenuPosition {
  left: number;
  top: number;
}

function PivotFieldActionsMenu({
  item,
  onCommand,
  onOpenFilter,
  onOpenLabelFilter,
  onOpenValueFieldSettings,
}: {
  item: SpreadsheetPivotTableFieldAreaItemReadModel;
  onCommand(command: SpreadsheetPivotTableFieldCommand): void;
  onOpenFilter(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
    anchor: HTMLElement,
  ): void;
  onOpenLabelFilter(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
  ): void;
  onOpenValueFieldSettings(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
  ): void;
}) {
  const { t } = useUiStrings();
  const [menuPosition, setMenuPosition] =
    useState<FieldActionsMenuPosition | null>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const triggerRef = useRef<HTMLButtonElement>(null);

  useEffect(() => {
    if (!menuPosition) return undefined;
    const focusFrame = requestAnimationFrame(() => {
      menuRef.current
        ?.querySelector<HTMLButtonElement>('[role="menuitem"]:not(:disabled)')
        ?.focus();
    });
    const dismiss = () => setMenuPosition(null);
    const handleKeyDown = (event: globalThis.KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      dismiss();
      requestAnimationFrame(() => triggerRef.current?.focus());
    };
    const handleFocusIn = (event: FocusEvent) => {
      const target = event.target;
      if (!(target instanceof Node)) return;
      if (menuRef.current?.contains(target) || triggerRef.current === target) {
        return;
      }
      dismiss();
    };
    document.addEventListener("pointerdown", dismiss);
    document.addEventListener("keydown", handleKeyDown);
    document.addEventListener("focusin", handleFocusIn);
    window.addEventListener("resize", dismiss);
    window.addEventListener("scroll", dismiss, true);
    return () => {
      cancelAnimationFrame(focusFrame);
      document.removeEventListener("pointerdown", dismiss);
      document.removeEventListener("keydown", handleKeyDown);
      document.removeEventListener("focusin", handleFocusIn);
      window.removeEventListener("resize", dismiss);
      window.removeEventListener("scroll", dismiss, true);
    };
  }, [menuPosition]);

  const closeAndRun = (run: () => void) => {
    setMenuPosition(null);
    run();
  };
  const handleMenuKeyDown = (event: ReactKeyboardEvent<HTMLDivElement>) => {
    if (!["ArrowDown", "ArrowUp", "Home", "End"].includes(event.key)) {
      return;
    }
    const menuItems = Array.from(
      event.currentTarget.querySelectorAll<HTMLButtonElement>(
        '[role="menuitem"]:not(:disabled)',
      ),
    );
    if (menuItems.length === 0) return;
    event.preventDefault();
    const currentIndex = menuItems.indexOf(
      document.activeElement as HTMLButtonElement,
    );
    const nextIndex = event.key === "Home"
      ? 0
      : event.key === "End"
        ? menuItems.length - 1
        : event.key === "ArrowUp"
          ? (currentIndex - 1 + menuItems.length) % menuItems.length
          : (currentIndex + 1) % menuItems.length;
    menuItems[nextIndex]?.focus();
  };
  const menuItemClass =
    "flex h-8 w-full items-center gap-2 rounded px-2.5 text-left text-[11px] text-gray-700 hover:bg-gray-100 disabled:cursor-default disabled:text-gray-300 disabled:hover:bg-transparent";
  const hasActiveFilter = item.labelFilter?.isActive === true
    || item.filter?.isActive === true;

  return (
    <>
      <button
        ref={triggerRef}
        type="button"
        data-testid={`pivot-actions-${item.id}`}
        data-filter-active={hasActiveFilter}
        aria-label={t("pivotTable.fieldActions", { label: item.label })}
        title={t("pivotTable.fieldActions", { label: item.label })}
        aria-haspopup="menu"
        aria-expanded={menuPosition !== null}
        className={`flex h-7 w-6 shrink-0 items-center justify-center rounded hover:bg-gray-100 hover:text-gray-800 ${
          menuPosition
            ? "bg-gray-100 text-gray-800"
            : hasActiveFilter ? "text-blue-700" : "text-gray-500"
        }`}
        onPointerDown={(event) => {
          if (menuPosition) event.stopPropagation();
        }}
        onClick={(event) => {
          if (menuPosition) {
            setMenuPosition(null);
            return;
          }
          const rect = event.currentTarget.getBoundingClientRect();
          const optionalActionCount = Number(Boolean(item.labelFilter))
            + Number(Boolean(item.filter))
            + Number(Boolean(item.settingsCommand));
          const menuHeight = ((optionalActionCount + 3) * 32) + 8;
          const belowTop = rect.bottom + 4;
          setMenuPosition({
            left: Math.max(8, Math.min(rect.right - 190, window.innerWidth - 198)),
            top: belowTop + menuHeight <= window.innerHeight - 8
              ? belowTop
              : Math.max(8, rect.top - menuHeight - 4),
          });
        }}
      >
        <MoreIcon />
      </button>

      {menuPosition ? createPortal(
        <div
          ref={menuRef}
          role="menu"
          aria-label={t("pivotTable.fieldActions", { label: item.label })}
          data-testid={`pivot-field-actions-menu-${item.id}`}
          className="fixed z-[110] w-[190px] rounded-md border border-gray-200 bg-white p-1 shadow-xl"
          style={{ left: menuPosition.left, top: menuPosition.top }}
          onPointerDown={(event) => event.stopPropagation()}
          onKeyDown={handleMenuKeyDown}
        >
          {item.labelFilter ? (
            <button
              type="button"
              role="menuitem"
              data-testid={`pivot-label-filter-${item.id}`}
              data-filter-active={item.labelFilter.isActive}
              aria-label={t("pivotTable.labelFilterField", {
                label: item.label,
              })}
              className={menuItemClass}
              onClick={() => closeAndRun(() => onOpenLabelFilter(item))}
            >
              <span className={item.labelFilter.isActive
                ? "text-blue-700"
                : "text-gray-400"}
              >
                <FilterIcon />
              </span>
              <span>{t("pivotTable.labelFilterField", { label: item.label })}</span>
            </button>
          ) : null}
          {item.filter ? (
            <button
              type="button"
              role="menuitem"
              data-testid={`pivot-filter-${item.id}`}
              data-filter-active={item.filter.isActive}
              aria-label={t("pivotTable.filterField", { label: item.label })}
              className={menuItemClass}
              onClick={(event) => {
                onOpenFilter(item, event.currentTarget);
                setMenuPosition(null);
              }}
            >
              <span className={item.filter.isActive
                ? "text-blue-700"
                : "text-gray-400"}
              >
                <FilterIcon />
              </span>
              <span>{t("pivotTable.filterField", { label: item.label })}</span>
            </button>
          ) : null}
          {item.settingsCommand ? (
            <button
              type="button"
              role="menuitem"
              data-testid={`pivot-caption-${item.id}`}
              aria-label={t("pivotTable.valueFieldSettingsFor", {
                label: item.label,
              })}
              className={menuItemClass}
              onClick={() => closeAndRun(() => onOpenValueFieldSettings(item))}
            >
              <span className="text-gray-400"><GearIcon /></span>
              <span>{t("pivotTable.valueFieldSettingsFor", {
                label: item.label,
              })}</span>
            </button>
          ) : null}
          <div className="my-1 border-t border-gray-100" role="separator" />
          <button
            type="button"
            role="menuitem"
            disabled={!item.moveUpCommand}
            aria-label={t("pivotTable.moveFieldUp", { label: item.label })}
            className={menuItemClass}
            onClick={() => {
              if (item.moveUpCommand) {
                closeAndRun(() => onCommand(item.moveUpCommand!));
              }
            }}
          >
            <span className="w-4 text-center text-gray-400" aria-hidden>↑</span>
            <span>{t("pivotTable.moveUp")}</span>
          </button>
          <button
            type="button"
            role="menuitem"
            disabled={!item.moveDownCommand}
            aria-label={t("pivotTable.moveFieldDown", { label: item.label })}
            className={menuItemClass}
            onClick={() => {
              if (item.moveDownCommand) {
                closeAndRun(() => onCommand(item.moveDownCommand!));
              }
            }}
          >
            <span className="w-4 text-center text-gray-400" aria-hidden>↓</span>
            <span>{t("pivotTable.moveDown")}</span>
          </button>
          <button
            type="button"
            role="menuitem"
            disabled={!item.removeCommand}
            aria-label={t("pivotTable.removeField", { label: item.label })}
            className={`${menuItemClass} text-red-700 hover:bg-red-50 disabled:text-gray-300`}
            title={item.removeCommand
              ? undefined
              : t("pivotTable.error.minimumMeasure")}
            onClick={() => {
              if (item.removeCommand) {
                closeAndRun(() => onCommand(item.removeCommand!));
              }
            }}
          >
            <span className="w-4 text-center" aria-hidden>×</span>
            <span>{t("pivotTable.remove")}</span>
          </button>
        </div>,
        document.body,
      ) : null}
    </>
  );
}

function FieldAreaItem({
  area,
  index,
  item,
  isDragging,
  onCommand,
  onDragStart,
  onOpenFilter,
  onOpenLabelFilter,
  onOpenManualGrouping,
  onOpenNumericGrouping,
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
  onOpenLabelFilter(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
  ): void;
  onOpenManualGrouping(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
  ): void;
  onOpenNumericGrouping(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
  ): void;
  onOpenValueFieldSettings(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
  ): void;
}) {
  const { t } = useUiStrings();
  const [expanded, setExpanded] = useState(false);
  return (
    <div
      data-testid={`pivot-area-item-${item.id}`}
      data-pivot-drop-item=""
      className={`group rounded-md border border-gray-200 bg-white text-[11px] leading-tight text-gray-800 transition-opacity ${
        isDragging ? "opacity-40" : ""
      }`}
    >
      <div className="relative flex h-8 min-w-0 items-center gap-0.5 px-0.5">
        <button
          type="button"
          tabIndex={-1}
          data-testid={`pivot-drag-item-${item.id}`}
          aria-label={t("pivotTable.dragField", { label: item.label })}
          title={t("pivotTable.dragField", { label: item.label })}
          className="flex h-7 w-6 shrink-0 touch-none cursor-grab items-center justify-center rounded text-gray-400 hover:bg-gray-100 hover:text-gray-700 active:cursor-grabbing"
          onPointerDown={(event) => {
            onDragStart(
              createPlacedFieldDragSource(area, index, item),
              event,
            );
          }}
        >
          <DragHandleIcon />
        </button>
        <span
          data-pivot-field-label=""
          className="min-w-0 flex-1 truncate px-0.5 font-medium"
          title={item.label}
        >
          {item.label}
        </span>
        <PivotFieldActionsMenu
          item={item}
          onCommand={onCommand}
          onOpenFilter={onOpenFilter}
          onOpenLabelFilter={onOpenLabelFilter}
          onOpenValueFieldSettings={onOpenValueFieldSettings}
        />
        <button
          type="button"
          data-testid={`pivot-configure-${item.id}`}
          aria-expanded={expanded}
          aria-label={t("pivotTable.configureField", { label: item.label })}
          title={t("pivotTable.configureField", { label: item.label })}
          className={`flex h-7 w-6 shrink-0 items-center justify-center rounded text-gray-500 hover:bg-gray-100 hover:text-gray-800 ${
            expanded ? "bg-gray-100 text-gray-800" : ""
          }`}
          onClick={() => setExpanded((open) => !open)}
        >
          <span className={`transition-transform ${expanded ? "rotate-180" : ""}`}>
            <ChevronDownIcon />
          </span>
        </button>
      </div>

      {expanded ? (
        <div
          className="space-y-1 border-t border-gray-100 bg-gray-50/70 p-1.5"
          data-testid={`pivot-field-options-${item.id}`}
        >
      {item.aggregationCommands ? (
        <select
          data-testid={`pivot-aggregation-${item.id}`}
          value={item.aggregation}
          aria-label={t("pivotTable.summarizeField", { label: item.label })}
          className="h-6 w-full rounded border border-gray-200 bg-white px-1 text-[10px] text-gray-700 outline-none focus:border-blue-400"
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

      {item.dateGrouping ? (
        <select
          data-testid={`pivot-date-grouping-${item.id}`}
          value={item.dateGrouping.presetId}
          aria-label={t("pivotTable.dateGroupingFor", { label: item.label })}
          className="h-6 w-full rounded border border-gray-200 bg-white px-1 text-[10px] text-gray-700 outline-none focus:border-blue-400"
          onChange={(event) => {
            const option = item.dateGrouping?.options.find(
              (candidate) => candidate.id === event.currentTarget.value,
            );
            if (option) onCommand(option.command);
          }}
        >
          {item.dateGrouping.options.map((option) => (
            <option key={option.id} value={option.id}>
              {t(`pivotTable.dateGrouping.${option.id}`)}
            </option>
          ))}
        </select>
      ) : null}

      {item.numericGrouping ? (
        <button
          type="button"
          data-testid={`pivot-numeric-grouping-${item.id}`}
          aria-label={t("pivotTable.numericGroupingFor", {
            label: item.label,
          })}
          className="h-6 w-full truncate rounded border border-gray-200 bg-white px-1 text-left text-[10px] text-gray-700 outline-none hover:bg-gray-50 focus:border-blue-400"
          onClick={() => onOpenNumericGrouping(item)}
        >
          {item.numericGrouping.isActive
            ? t("pivotTable.numericGrouping.active", {
                start: item.numericGrouping.start,
                end: item.numericGrouping.end,
                step: item.numericGrouping.step,
              })
            : t("pivotTable.numericGrouping.open")}
        </button>
      ) : null}

      {item.manualGrouping ? (
        <button
          type="button"
          data-testid={`pivot-manual-grouping-${item.id}`}
          aria-label={t("pivotTable.manualGroupingFor", {
            label: item.label,
          })}
          className="flex h-7 w-full items-center gap-1.5 truncate rounded border border-gray-200 bg-white px-1.5 text-left text-[10px] text-gray-700 outline-none hover:bg-gray-50 focus:border-green-700"
          onClick={() => onOpenManualGrouping(item)}
        >
          <span className="shrink-0 text-gray-400">
            <GearIcon />
          </span>
          <span className="truncate">
            {t(item.manualGrouping.groups.length === 1
              ? "pivotTable.manualGrouping.summary.one"
              : "pivotTable.manualGrouping.summary.many", {
              count: item.manualGrouping.groups.length,
              name: item.manualGrouping.fieldName,
            })}
          </span>
        </button>
      ) : null}

      {item.sortOptions ? (
        <select
          data-testid={`pivot-sort-${item.id}`}
          value={item.sortOptionId}
          aria-label={t("pivotTable.sortField", { label: item.label })}
          className="h-6 w-full rounded border border-gray-200 bg-white px-1 text-[10px] text-gray-700 outline-none focus:border-blue-400"
          onChange={(event) => {
            const option = item.sortOptions?.find(
              (candidate) => candidate.id === event.currentTarget.value,
            );
            if (option) onCommand(option.command);
          }}
        >
          {item.sortOptions.map((option) => (
            <option key={option.id} value={option.id}>
              {option.kind === "none"
                ? t("pivotTable.sort.none")
                : option.kind === "label"
                  ? t(
                      option.direction === "ascending"
                        ? "pivotTable.sort.labelAscending"
                        : "pivotTable.sort.labelDescending",
                    )
                  : t(
                      option.direction === "ascending"
                        ? "pivotTable.sort.valueAscending"
                        : "pivotTable.sort.valueDescending",
                      { measure: option.measureCaption ?? "" },
                    )}
            </option>
          ))}
        </select>
      ) : null}

      {item.subtotal ? (
        <select
          data-testid={`pivot-subtotal-${item.id}`}
          value={item.subtotal.mode}
          aria-label={t("pivotTable.subtotalsFor", { label: item.label })}
          className="h-6 w-full rounded border border-gray-200 bg-white px-1 text-[10px] text-gray-700 outline-none focus:border-blue-400"
          onChange={(event) => {
            const option = item.subtotal?.options.find(
              (candidate) => candidate.mode === event.currentTarget.value,
            );
            if (option) onCommand(option.command);
          }}
        >
          {item.subtotal.options.map((option) => (
            <option key={option.mode} value={option.mode}>
              {t(`pivotTable.subtotal.${option.mode}`)}
            </option>
          ))}
        </select>
      ) : null}

      {item.showItemsWithNoData ? (
        <label className="flex min-h-6 cursor-pointer items-center gap-1.5 rounded px-1 text-[10px] text-gray-700 hover:bg-gray-50">
          <input
            type="checkbox"
            data-testid={`pivot-show-items-with-no-data-${item.id}`}
            checked={item.showItemsWithNoData.checked}
            aria-label={t("pivotTable.showItemsWithNoDataFor", {
              label: item.label,
            })}
            className="h-3.5 w-3.5 accent-green-700"
            onChange={() => onCommand(item.showItemsWithNoData!.command)}
          />
          <span>{t("pivotTable.showItemsWithNoData")}</span>
        </label>
      ) : null}

      <select
        data-testid={`pivot-move-${item.id}`}
        defaultValue=""
        disabled={item.moveCommands.length === 0}
        aria-label={t("pivotTable.moveField", { label: item.label })}
        className="h-6 w-full rounded border border-gray-200 bg-white px-1 text-[10px] text-gray-700 outline-none focus:border-blue-400 disabled:bg-gray-50 disabled:text-gray-400"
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
      ) : null}
    </div>
  );
}

export function PivotTableFieldArea({
  area,
  dragState,
  items,
  onCommand,
  onDragStart,
  onOpenFilter,
  onOpenLabelFilter,
  onOpenManualGrouping,
  onOpenNumericGrouping,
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
  onOpenLabelFilter(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
  ): void;
  onOpenManualGrouping(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
  ): void;
  onOpenNumericGrouping(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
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
  const areaIcon: ReactNode = area === "filters"
    ? <FilterIcon />
    : area === "columns"
      ? "▥"
      : area === "rows"
        ? "☷"
        : "∑";
  return (
    <section className="flex min-h-0 flex-col">
      <h3 className="mb-1 flex shrink-0 items-center gap-1.5 text-[11px] font-semibold text-gray-700">
        <span
          aria-hidden
          className="flex h-4 w-4 items-center justify-center text-[13px] text-gray-500"
        >
          {areaIcon}
        </span>
        {t(`pivotTable.area.${area}`)}
      </h3>
      <div
        data-testid={`pivot-area-${area}`}
        data-pivot-drop-area={area}
        data-pivot-drop-state={dropTarget
          ? dropTarget.valid ? "valid" : "invalid"
          : undefined}
        className={`relative min-h-0 flex-1 overflow-y-auto rounded-md border bg-white p-1 transition-colors ${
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
          <div className="space-y-0.5">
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
                  onOpenLabelFilter={onOpenLabelFilter}
                  onOpenManualGrouping={onOpenManualGrouping}
                  onOpenNumericGrouping={onOpenNumericGrouping}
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
