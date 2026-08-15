import {
  memo,
  useCallback,
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type KeyboardEvent as ReactKeyboardEvent,
  type RefObject,
} from "react";
import { CheckIcon, ChevronDownIcon } from "./icons";
import type { GridDataValidationDropdownOverlayViewModel } from "./spreadsheet-ui-renderer";
import { getDropdownOverlayMenuPosition } from "./overlay-menu-position";
import { useDataValidationDropdownActions } from "./use-data-validation-dropdown-model";
import { useUiStrings } from "./ui-i18n";
import { getDataValidationSourceErrorMessage } from "./data-validation-source-error";

const MENU_OWNER_ID = "data-validation-dropdown";
const MENU_MIN_WIDTH = 160;
const MENU_MAX_HEIGHT = 256;
const MENU_GAP = 2;

interface DataValidationDropdownOverlayProps {
  model: GridDataValidationDropdownOverlayViewModel | null;
  overlayHostRef: RefObject<HTMLElement | null>;
}

export const DataValidationDropdownOverlay = memo(function DataValidationDropdownOverlay({
  model,
  overlayHostRef,
}: DataValidationDropdownOverlayProps) {
  const { t } = useUiStrings();
  const dispatchCommand = useDataValidationDropdownActions();
  const [open, setOpen] = useState(false);
  const [menuPosition, setMenuPosition] = useState({ left: 0, top: 0 });
  const menuRef = useRef<HTMLDivElement | null>(null);
  const triggerRef = useRef<HTMLButtonElement | null>(null);

  useEffect(() => {
    setOpen(false);
    setMenuPosition(getInitialMenuPosition(model));
  }, [model?.id]);

  useLayoutEffect(() => {
    if (!open || typeof window === "undefined") return;
    const triggerRect = triggerRef.current?.getBoundingClientRect();
    const hostRect = overlayHostRef.current?.getBoundingClientRect();
    if (!triggerRect || !hostRect) return;
    const menuRect = menuRef.current?.getBoundingClientRect();
    setMenuPosition(getDropdownOverlayMenuPosition({
      fallbackSize: { height: MENU_MAX_HEIGHT, width: MENU_MIN_WIDTH },
      gap: MENU_GAP,
      hostRect,
      menuRect: menuRect
        ? { height: Math.min(menuRect.height, MENU_MAX_HEIGHT), width: menuRect.width }
        : null,
      triggerRect,
      viewportSize: { height: window.innerHeight, width: window.innerWidth },
    }));
  }, [model?.id, open, overlayHostRef]);

  useEffect(() => {
    if (!open) return;
    const closeOnOutsidePointer = (event: PointerEvent) => {
      if ((event.target as HTMLElement | null)?.closest(`[data-menu-owned-by="${MENU_OWNER_ID}"]`)) {
        return;
      }
      setOpen(false);
    };
    const closeOnEscape = (event: globalThis.KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      setOpen(false);
      triggerRef.current?.focus();
    };
    document.addEventListener("pointerdown", closeOnOutsidePointer);
    document.addEventListener("keydown", closeOnEscape);
    return () => {
      document.removeEventListener("pointerdown", closeOnOutsidePointer);
      document.removeEventListener("keydown", closeOnEscape);
    };
  }, [open]);

  const selectOption = useCallback((index: number) => {
    const option = model?.options[index];
    if (!option) return;
    dispatchCommand(option.command);
    setOpen(false);
    triggerRef.current?.focus();
  }, [dispatchCommand, model]);

  const handleMenuKeyDown = useCallback((event: ReactKeyboardEvent<HTMLDivElement>) => {
    if (!model || model.options.length === 0) return;
    const current = document.activeElement;
    const currentIndex = model.options.findIndex((_, index) => (
      current === document.querySelector(`[data-testid="data-validation-option-${index}"]`)
    ));
    let nextIndex: number | null = null;
    if (event.key === "ArrowDown") nextIndex = Math.min(model.options.length - 1, currentIndex + 1);
    if (event.key === "ArrowUp") nextIndex = Math.max(0, currentIndex <= 0 ? 0 : currentIndex - 1);
    if (event.key === "Home") nextIndex = 0;
    if (event.key === "End") nextIndex = model.options.length - 1;
    if (nextIndex === null) return;
    event.preventDefault();
    document.querySelector<HTMLButtonElement>(`[data-testid="data-validation-option-${nextIndex}"]`)?.focus();
  }, [model]);

  if (!model) return null;

  return (
    <div
      className="pointer-events-none absolute left-0 top-0 z-[36]"
      data-menu-owned-by={MENU_OWNER_ID}
      data-testid="data-validation-dropdown-overlay"
      style={{ left: "0", position: "absolute", top: "0", zIndex: 36 }}
      >
      {model.inputMessage?.title || model.inputMessage?.message ? (
        <div
          role="note"
          aria-label={model.inputMessage.title || undefined}
          className="pointer-events-none absolute rounded border border-sky-200 bg-sky-50 px-2 py-1 text-[11px] leading-4 text-sky-900 shadow-sm"
          data-testid="data-validation-input-help"
          style={{
            left: `${model.buttonRect.left}px`,
            maxWidth: "240px",
            position: "absolute",
            top: `${model.buttonRect.top + model.buttonRect.height + 3}px`,
          }}
        >
          {model.inputMessage.title ? (
            <div className="font-medium">{model.inputMessage.title}</div>
          ) : null}
          {model.inputMessage.message ? <div>{model.inputMessage.message}</div> : null}
        </div>
      ) : null}
      {model.sourceError ? (
        <div
          role="alert"
          className="pointer-events-none absolute rounded border border-amber-200 bg-amber-50 px-2 py-1 text-[11px] leading-4 text-amber-900 shadow-sm"
          data-testid="data-validation-source-error"
          style={{
            left: `${model.buttonRect.left}px`,
            maxWidth: "260px",
            position: "absolute",
            top: `${model.buttonRect.top + model.buttonRect.height + 3}px`,
          }}
        >
          {getDataValidationSourceErrorMessage(model.sourceError, t)}
        </div>
      ) : null}
      <button
        ref={triggerRef}
        type="button"
        aria-label={t("dataValidation.openDropdown")}
        aria-haspopup="menu"
        aria-expanded={open}
        disabled={Boolean(model.sourceError)}
        className="pointer-events-auto absolute flex items-center justify-center rounded-[2px] border border-slate-400 bg-white text-slate-700 shadow-sm transition hover:border-slate-500 hover:text-slate-900 focus:outline-none focus:ring-2 focus:ring-green-700/40"
        data-testid="data-validation-dropdown-button"
        style={{
          display: "flex",
          height: `${model.buttonRect.height}px`,
          left: `${model.buttonRect.left}px`,
          position: "absolute",
          top: `${model.buttonRect.top}px`,
          width: `${model.buttonRect.width}px`,
        }}
        title={t("dataValidation.openDropdown")}
        onPointerDown={(event) => event.stopPropagation()}
        onMouseDown={(event) => event.stopPropagation()}
        onClick={(event) => {
          event.stopPropagation();
          setOpen((current) => !current);
        }}
        onKeyDown={(event) => {
          if (event.key !== "ArrowDown" && event.key !== "Enter" && event.key !== " ") return;
          event.preventDefault();
          setOpen(true);
          requestAnimationFrame(() => {
            document.querySelector<HTMLButtonElement>("[data-testid='data-validation-option-0']")?.focus();
          });
        }}
      >
        <ChevronDownIcon />
      </button>

      {open ? (
        <div
          ref={menuRef}
          role="menu"
          aria-label={t("dataValidation.dropdownLabel")}
          className="pointer-events-auto absolute overflow-y-auto rounded-md border border-gray-300 bg-white py-1 text-[12px] text-gray-800 shadow-[0_10px_24px_rgba(15,23,42,0.18)]"
          data-menu-owned-by={MENU_OWNER_ID}
          data-testid="data-validation-dropdown-menu"
          style={{
            left: `${menuPosition.left}px`,
            maxHeight: `${MENU_MAX_HEIGHT}px`,
            minWidth: `${MENU_MIN_WIDTH}px`,
            position: "absolute",
            top: `${menuPosition.top}px`,
          }}
          onPointerDown={(event) => event.stopPropagation()}
          onMouseDown={(event) => event.stopPropagation()}
          onKeyDown={handleMenuKeyDown}
        >
          {model.options.map((option, index) => (
            <button
              key={`${option.value}-${index}`}
              type="button"
              role="menuitemradio"
              aria-checked={option.selected}
              className={`flex h-7 w-full items-center gap-2 whitespace-nowrap px-2.5 text-left hover:bg-green-50 focus:bg-green-50 focus:outline-none ${
                option.selected ? "font-medium text-green-800" : "text-gray-800"
              }`}
              data-testid={`data-validation-option-${index}`}
              onClick={(event) => {
                event.stopPropagation();
                selectOption(index);
              }}
            >
              <span className="flex h-4 w-4 items-center justify-center text-green-700">
                {option.selected ? <CheckIcon /> : null}
              </span>
              <span>{option.label}</span>
            </button>
          ))}
        </div>
      ) : null}
    </div>
  );
});

function getInitialMenuPosition(
  model: GridDataValidationDropdownOverlayViewModel | null,
): { left: number; top: number } {
  if (!model) return { left: 0, top: 0 };
  return {
    left: model.buttonRect.left + model.buttonRect.width - MENU_MIN_WIDTH,
    top: model.buttonRect.top + model.buttonRect.height + MENU_GAP,
  };
}
