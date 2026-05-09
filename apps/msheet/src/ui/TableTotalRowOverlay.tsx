import { memo, useCallback, useEffect, useMemo, useRef, useState } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import { CheckIcon, ChevronDownIcon } from "./icons";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import {
  getPaneAdjustedRect,
  type FreezePaneMetrics,
} from "./freeze-pane-layout";
import type { SpreadsheetTableTotalFunction } from "./spreadsheet-ui-session";
import {
  TABLE_TOTAL_FUNCTION_LABEL_KEYS,
  TABLE_TOTAL_FUNCTION_OPTIONS,
} from "./table-total-functions";
import { getTableTotalFunctionPickerModel } from "./table-total-row-overlay-model";
import { useTableTotalRowOverlayStoreBridge } from "./use-table-total-row-overlay-store-bridge";
import { useUiStrings } from "./ui-i18n";

const TABLE_TOTAL_MENU_OWNER_ID = "table-total-row-menu";
const TABLE_TOTAL_PICKER_WIDTH = 22;
const TABLE_TOTAL_MENU_WIDTH = 180;
const TABLE_TOTAL_MENU_MAX_HEIGHT = 256;

interface TableTotalRowOverlayProps {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  viewport: {
    scrollLeft: number;
    scrollTop: number;
    width: number;
    height: number;
  };
}

export const TableTotalRowOverlay = memo(function TableTotalRowOverlay({
  freeze,
  layout,
  viewport,
}: TableTotalRowOverlayProps) {
  const { t } = useUiStrings();
  const {
    activeCell,
    activeSheetId,
    editingCell,
    setTableColumnTotal,
    tables,
  } = useTableTotalRowOverlayStoreBridge();
  const [open, setOpen] = useState(false);
  const triggerRef = useRef<HTMLButtonElement | null>(null);

  const model = useMemo(
    () => editingCell
      ? null
      : getTableTotalFunctionPickerModel(tables, activeSheetId, activeCell, layout),
    [activeCell, activeSheetId, editingCell, layout, tables],
  );

  useEffect(() => {
    setOpen(false);
  }, [model?.table.id, model?.columnIndex]);

  useEffect(() => {
    if (!open) return;

    const handlePointerDown = (event: PointerEvent) => {
      if ((event.target as HTMLElement | null)?.closest(`[data-menu-owned-by="${TABLE_TOTAL_MENU_OWNER_ID}"]`)) {
        return;
      }
      setOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      setOpen(false);
      triggerRef.current?.focus();
    };

    document.addEventListener("pointerdown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("pointerdown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [open]);

  const selectFunction = useCallback((
    value: SpreadsheetTableTotalFunction,
  ) => {
    if (!model) return;
    setTableColumnTotal(model.table.id, model.columnIndex, value);
    setOpen(false);
  }, [model, setTableColumnTotal]);

  if (!model) return null;

  const surfaceWidth = Math.max(0, viewport.width - ROW_HEADER_WIDTH);
  const surfaceHeight = Math.max(0, viewport.height - COL_HEADER_HEIGHT);
  const adjustedRect = getPaneAdjustedRect(model.rect, viewport, freeze);
  const buttonHeight = Math.max(18, Math.min(24, model.rect.height - 2));
  const buttonExteriorLeft = adjustedRect.left + adjustedRect.width - 1;
  const maxButtonLeft = viewport.scrollLeft + surfaceWidth - TABLE_TOTAL_PICKER_WIDTH - 2;
  const buttonLeft = Math.max(
    viewport.scrollLeft + 2,
    Math.min(buttonExteriorLeft, maxButtonLeft),
  );
  const buttonTop = adjustedRect.top + Math.max(1, Math.round((model.rect.height - buttonHeight) / 2));
  const menuLeft = Math.max(
    viewport.scrollLeft + 4,
    Math.min(
      buttonLeft + TABLE_TOTAL_PICKER_WIDTH - TABLE_TOTAL_MENU_WIDTH,
      viewport.scrollLeft + surfaceWidth - TABLE_TOTAL_MENU_WIDTH - 4,
    ),
  );
  const preferredMenuTop = adjustedRect.top + adjustedRect.height + 2;
  const viewportBottom = viewport.scrollTop + surfaceHeight;
  const menuTop = preferredMenuTop + TABLE_TOTAL_MENU_MAX_HEIGHT > viewportBottom
    ? Math.max(viewport.scrollTop + 4, adjustedRect.top - TABLE_TOTAL_MENU_MAX_HEIGHT - 2)
    : preferredMenuTop;

  return (
    <div
      className="pointer-events-none absolute inset-0 z-[36]"
      data-menu-owned-by={TABLE_TOTAL_MENU_OWNER_ID}
      data-testid="table-total-row-overlay"
    >
      <button
        ref={triggerRef}
        type="button"
        aria-label={t("toolbar.tableTotalFunction")}
        aria-haspopup="menu"
        aria-expanded={open}
        className="pointer-events-auto absolute flex items-center justify-center rounded-[2px] border border-slate-400 bg-white text-slate-700 shadow-sm transition hover:border-slate-500 hover:text-slate-900 focus:outline-none focus:ring-2 focus:ring-green-700/40"
        data-testid="table-total-function-button"
        style={{
          left: `${buttonLeft}px`,
          top: `${buttonTop}px`,
          width: `${TABLE_TOTAL_PICKER_WIDTH}px`,
          height: `${buttonHeight}px`,
        }}
        title={t("toolbar.tableTotalFunction")}
        onPointerDown={(event) => event.stopPropagation()}
        onMouseDown={(event) => event.stopPropagation()}
        onClick={(event) => {
          event.stopPropagation();
          setOpen((value) => !value);
        }}
      >
        <ChevronDownIcon />
      </button>

      {open ? (
        <div
          role="menu"
          aria-label={t("toolbar.tableTotalFunction")}
          className="pointer-events-auto absolute overflow-y-auto rounded-md border border-gray-300 bg-white py-1 text-[12px] text-gray-800 shadow-[0_10px_24px_rgba(15,23,42,0.18)]"
          data-menu-owned-by={TABLE_TOTAL_MENU_OWNER_ID}
          data-testid="table-total-function-menu"
          style={{
            left: `${menuLeft}px`,
            top: `${menuTop}px`,
            width: `${TABLE_TOTAL_MENU_WIDTH}px`,
            maxHeight: `${TABLE_TOTAL_MENU_MAX_HEIGHT}px`,
          }}
          onPointerDown={(event) => event.stopPropagation()}
          onMouseDown={(event) => event.stopPropagation()}
        >
          {TABLE_TOTAL_FUNCTION_OPTIONS.map((value) => {
            const checked = value === model.totalFunction;
            return (
              <button
                key={value}
                type="button"
                role="menuitemradio"
                aria-checked={checked}
                className={`flex h-7 w-full items-center gap-2 whitespace-nowrap px-2.5 text-left hover:bg-green-50 focus:bg-green-50 focus:outline-none ${
                  checked ? "font-medium text-green-800" : "text-gray-800"
                }`}
                data-testid={`table-total-function-option-${value}`}
                onClick={(event) => {
                  event.stopPropagation();
                  selectFunction(value);
                }}
              >
                <span className="flex h-4 w-4 items-center justify-center text-green-700">
                  {checked ? <CheckIcon /> : null}
                </span>
                <span>{t(TABLE_TOTAL_FUNCTION_LABEL_KEYS[value])}</span>
              </button>
            );
          })}
        </div>
      ) : null}
    </div>
  );
});
