import { memo, useCallback, useEffect, useMemo, useRef, useState } from "react";
import { CheckIcon, ChevronDownIcon } from "./icons";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridWindowModel } from "./spreadsheet-ui-renderer";
import type { SpreadsheetTableTotalFunction } from "./spreadsheet-ui-session";
import {
  TABLE_TOTAL_FUNCTION_LABEL_KEYS,
  TABLE_TOTAL_FUNCTION_OPTIONS,
} from "./table-total-functions";
import { getTableTotalFunctionPickerModel } from "./table-total-row-overlay-model";
import { useTableTotalRowOverlayStoreBridge } from "./use-table-total-row-overlay-store-bridge";
import { useUiStrings } from "./ui-i18n";

const TABLE_TOTAL_MENU_OWNER_ID = "table-total-row-menu";

interface TableTotalRowOverlayProps {
  gridWindow: GridWindowModel;
  layout: GridLayoutMetrics;
}

export const TableTotalRowOverlay = memo(function TableTotalRowOverlay({
  gridWindow,
  layout,
}: TableTotalRowOverlayProps) {
  const { renderTransaction } = gridWindow;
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
    () => getTableTotalFunctionPickerModel(
      tables,
      activeSheetId,
      activeCell,
      editingCell,
      layout,
      renderTransaction,
    ),
    [activeCell, activeSheetId, editingCell, layout, renderTransaction, tables],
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

  return (
    <div
      className="pointer-events-none absolute left-0 top-0 z-[36]"
      data-menu-owned-by={TABLE_TOTAL_MENU_OWNER_ID}
      data-testid="table-total-row-overlay"
      style={{
        left: "0",
        pointerEvents: "none",
        position: "absolute",
        top: "0",
        zIndex: 36,
      }}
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
          alignItems: "center",
          display: "flex",
          height: `${model.buttonRect.height}px`,
          justifyContent: "center",
          left: `${model.buttonRect.left}px`,
          pointerEvents: "auto",
          position: "absolute",
          top: `${model.buttonRect.top}px`,
          width: `${model.buttonRect.width}px`,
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
            left: `${model.menuRect.left}px`,
            maxHeight: `${model.menuRect.height}px`,
            pointerEvents: "auto",
            position: "absolute",
            top: `${model.menuRect.top}px`,
            width: `${model.menuRect.width}px`,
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
