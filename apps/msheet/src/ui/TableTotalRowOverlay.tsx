import {
  memo,
  useCallback,
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type RefObject,
} from "react";
import { CheckIcon, ChevronDownIcon } from "./icons";
import type {
  SpreadsheetTable,
  SpreadsheetTableTotalFunction,
} from "./spreadsheet-ui-session";
import type { GridTableTotalRowOverlayViewModel } from "./spreadsheet-ui-renderer";
import {
  TABLE_TOTAL_FUNCTION_LABEL_KEYS,
  TABLE_TOTAL_FUNCTION_OPTIONS,
} from "./table-total-functions";
import { useUiStrings } from "./ui-i18n";

const TABLE_TOTAL_MENU_OWNER_ID = "table-total-row-menu";
const TABLE_TOTAL_MENU_MIN_WIDTH = 180;
const TABLE_TOTAL_MENU_MAX_HEIGHT = 256;
const TABLE_TOTAL_MENU_GAP = 2;
const TABLE_TOTAL_MENU_VIEWPORT_PADDING = 8;

type TableTotalFunctionPickerModel = GridTableTotalRowOverlayViewModel<
  SpreadsheetTable,
  SpreadsheetTableTotalFunction
>;

export interface TableTotalRowOverlayProps {
  model: TableTotalFunctionPickerModel | null;
  overlayHostRef: RefObject<HTMLElement | null>;
}

export const TableTotalRowOverlay = memo(function TableTotalRowOverlay({
  model,
  overlayHostRef,
}: TableTotalRowOverlayProps) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const menuRef = useRef<HTMLDivElement | null>(null);
  const triggerRef = useRef<HTMLButtonElement | null>(null);
  const [menuPosition, setMenuPosition] = useState(() =>
    getInitialTableTotalMenuPosition(model)
  );

  useEffect(() => {
    setOpen(false);
    setMenuPosition(getInitialTableTotalMenuPosition(model));
  }, [model?.table.id, model?.columnIndex]);

  useLayoutEffect(() => {
    if (!open || typeof window === "undefined") return;

    const triggerRect = triggerRef.current?.getBoundingClientRect();
    const hostRect = overlayHostRef.current?.getBoundingClientRect();
    if (!triggerRect || !hostRect) return;

    setMenuPosition(getTableTotalMenuPosition({
      hostRect,
      menuRect: menuRef.current?.getBoundingClientRect(),
      triggerRect,
      viewportHeight: window.innerHeight,
      viewportWidth: window.innerWidth,
    }));
  }, [model?.id, open, overlayHostRef]);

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
    model.commands.dispatchCommand(model.commands.createSetTotalCommand(value));
    setOpen(false);
  }, [model]);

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
          ref={menuRef}
          role="menu"
          aria-label={t("toolbar.tableTotalFunction")}
          className="pointer-events-auto absolute overflow-y-auto rounded-md border border-gray-300 bg-white py-1 text-[12px] text-gray-800 shadow-[0_10px_24px_rgba(15,23,42,0.18)]"
          data-menu-owned-by={TABLE_TOTAL_MENU_OWNER_ID}
          data-testid="table-total-function-menu"
          style={{
            left: `${menuPosition.left}px`,
            maxHeight: `${TABLE_TOTAL_MENU_MAX_HEIGHT}px`,
            minWidth: `${TABLE_TOTAL_MENU_MIN_WIDTH}px`,
            pointerEvents: "auto",
            position: "absolute",
            top: `${menuPosition.top}px`,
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

function getInitialTableTotalMenuPosition(
  model: TableTotalFunctionPickerModel | null,
) {
  if (!model) return { left: 0, top: 0 };

  return {
    left: model.buttonRect.left + model.buttonRect.width - TABLE_TOTAL_MENU_MIN_WIDTH,
    top: model.buttonRect.top + model.buttonRect.height + TABLE_TOTAL_MENU_GAP,
  };
}

function getTableTotalMenuPosition({
  hostRect,
  menuRect,
  triggerRect,
  viewportHeight,
  viewportWidth,
}: {
  hostRect: Pick<DOMRect, "left" | "top">;
  menuRect?: Pick<DOMRect, "height" | "width"> | null;
  triggerRect: Pick<DOMRect, "bottom" | "left" | "right" | "top">;
  viewportHeight: number;
  viewportWidth: number;
}) {
  const menuHeight = Math.min(
    menuRect?.height || TABLE_TOTAL_MENU_MAX_HEIGHT,
    TABLE_TOTAL_MENU_MAX_HEIGHT,
  );
  const menuWidth = menuRect?.width || TABLE_TOTAL_MENU_MIN_WIDTH;
  const preferredLeft = triggerRect.right - menuWidth;
  const viewportLeft = clampTableTotalMenuStart(
    preferredLeft,
    menuWidth,
    viewportWidth,
  );
  const preferredTop = triggerRect.bottom + TABLE_TOTAL_MENU_GAP;
  const opensBelow = preferredTop + menuHeight
    <= viewportHeight - TABLE_TOTAL_MENU_VIEWPORT_PADDING;
  const viewportTop = opensBelow
    ? preferredTop
    : Math.max(
        TABLE_TOTAL_MENU_VIEWPORT_PADDING,
        triggerRect.top - menuHeight - TABLE_TOTAL_MENU_GAP,
      );

  return {
    left: viewportLeft - hostRect.left,
    top: viewportTop - hostRect.top,
  };
}

function clampTableTotalMenuStart(
  preferredStart: number,
  menuSize: number,
  viewportSize: number,
): number {
  return Math.min(
    Math.max(
      TABLE_TOTAL_MENU_VIEWPORT_PADDING,
      viewportSize - menuSize - TABLE_TOTAL_MENU_VIEWPORT_PADDING,
    ),
    Math.max(TABLE_TOTAL_MENU_VIEWPORT_PADDING, preferredStart),
  );
}
