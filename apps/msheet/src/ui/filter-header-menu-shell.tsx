import { createPortal } from "react-dom";
import type {
  KeyboardEventHandler,
  PointerEventHandler,
  ReactNode,
  RefObject,
} from "react";
import { useUiStrings } from "./ui-i18n";

export const FILTER_HEADER_MENU_WIDTH = 320;
export const FILTER_HEADER_MENU_OWNER_ID = "filter-header-menu";

interface FilterHeaderMenuShellProps {
  children: ReactNode;
  columnLabel: string;
  position: { left: number; top: number };
  rootRef: RefObject<HTMLDivElement | null>;
  onKeyDown: KeyboardEventHandler<HTMLDivElement>;
  onPointerDownCapture: PointerEventHandler<HTMLDivElement>;
}

export function FilterHeaderMenuShell({
  children,
  columnLabel,
  position,
  rootRef,
  onKeyDown,
  onPointerDownCapture,
}: FilterHeaderMenuShellProps) {
  const { t } = useUiStrings();

  if (typeof document === "undefined") {
    return null;
  }

  return createPortal(
    <div
      ref={rootRef}
      data-testid="filter-header-menu"
      data-menu-owned-by={FILTER_HEADER_MENU_OWNER_ID}
      id={FILTER_HEADER_MENU_OWNER_ID}
      role="dialog"
      aria-modal="true"
      aria-label={t("filterMenu.optionsForColumn", { label: columnLabel })}
      onPointerDownCapture={onPointerDownCapture}
      onPointerDown={(event) => event.stopPropagation()}
      onMouseDown={(event) => event.stopPropagation()}
      onKeyDown={onKeyDown}
      className="fixed z-[72] overflow-hidden rounded-[18px] border border-gray-300 bg-white shadow-[0_18px_48px_rgba(15,23,42,0.22)]"
      style={{
        left: `${position.left}px`,
        top: `${position.top}px`,
        width: `${FILTER_HEADER_MENU_WIDTH}px`,
      }}
    >
      <div className="border-b border-gray-200 px-3.5 py-1.5 text-center">
        <div className="truncate text-[16px] font-medium text-gray-800">{columnLabel}</div>
      </div>

      <div className="max-h-[min(72vh,620px)] overscroll-contain overflow-y-auto px-3.5 py-3">
        {children}
      </div>
    </div>,
    document.body,
  );
}
