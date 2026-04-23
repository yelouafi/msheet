import { createPortal } from "react-dom";
import { useEffect, useLayoutEffect, useRef, useState } from "react";
import type { WorksheetFilterCriterion } from "../engine/core/types";
import { worksheetFilterCriteriaEqual } from "../filter-criteria";
import { ClearFilterIcon } from "./icons";
import { useUiStrings } from "./ui-i18n";

const MENU_WIDTH = 216;
const VIEWPORT_PADDING = 8;

export interface FilterHeaderOption {
  key: string;
  label: string;
  criterion: WorksheetFilterCriterion;
}

interface FilterHeaderMenuProps {
  x: number;
  y: number;
  options: FilterHeaderOption[];
  activeCriterion?: WorksheetFilterCriterion;
  canClearFilter: boolean;
  onSelectCriterion: (criterion: WorksheetFilterCriterion) => void;
  onClearFilter: () => void;
  onClose: () => void;
}

export function FilterHeaderMenu({
  x,
  y,
  options,
  activeCriterion,
  canClearFilter,
  onSelectCriterion,
  onClearFilter,
  onClose,
}: FilterHeaderMenuProps) {
  const { t } = useUiStrings();
  const rootRef = useRef<HTMLDivElement>(null);
  const [position, setPosition] = useState({ left: x, top: y });

  useLayoutEffect(() => {
    if (typeof window === "undefined") return;

    const menuHeight = rootRef.current?.offsetHeight ?? 240;
    const left = Math.min(
      window.innerWidth - MENU_WIDTH - VIEWPORT_PADDING,
      Math.max(VIEWPORT_PADDING, x),
    );
    const top = Math.min(
      window.innerHeight - menuHeight - VIEWPORT_PADDING,
      Math.max(VIEWPORT_PADDING, y),
    );
    setPosition({ left, top });
  }, [x, y, options.length, canClearFilter]);

  useEffect(() => {
    const handlePointerDown = (event: PointerEvent) => {
      if (rootRef.current?.contains(event.target as Node)) return;
      onClose();
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") onClose();
    };
    const handleWindowChange = () => onClose();

    document.addEventListener("pointerdown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    window.addEventListener("blur", handleWindowChange);
    window.addEventListener("resize", handleWindowChange);
    window.addEventListener("scroll", handleWindowChange, true);

    return () => {
      document.removeEventListener("pointerdown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
      window.removeEventListener("blur", handleWindowChange);
      window.removeEventListener("resize", handleWindowChange);
      window.removeEventListener("scroll", handleWindowChange, true);
    };
  }, [onClose]);

  if (typeof document === "undefined") {
    return null;
  }

  return createPortal(
    <div
      ref={rootRef}
      data-testid="filter-header-menu"
      role="menu"
      aria-label={t("filterMenu.options")}
      onPointerDown={(event) => event.stopPropagation()}
      onMouseDown={(event) => event.stopPropagation()}
      className="fixed z-[72] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
      style={{
        left: `${position.left}px`,
        top: `${position.top}px`,
        width: `${MENU_WIDTH}px`,
      }}
    >
      {canClearFilter ? (
        <>
          <button
            type="button"
            data-testid="filter-header-menu-clear-filter"
            role="menuitem"
            className="flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-[13px] text-gray-700 hover:bg-gray-100"
            onClick={() => {
              onClearFilter();
              onClose();
            }}
          >
            <span className="flex h-5 w-5 shrink-0 items-center justify-center text-gray-500">
              <ClearFilterIcon />
            </span>
            <span className="min-w-0 flex-1">{t("contextMenu.clearFilter")}</span>
          </button>
          <div className="my-1 h-px bg-gray-200" />
        </>
      ) : null}
      {options.length > 0 ? (
        <div className="max-h-64 overflow-y-auto py-0.5">
          {options.map((option, index) => {
            const selected = worksheetFilterCriteriaEqual(activeCriterion, option.criterion);
            return (
              <button
                key={option.key}
                type="button"
                data-testid={`filter-header-menu-option-${index}`}
                role="menuitemradio"
                aria-checked={selected}
                className={`flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-[13px] ${
                  selected ? "bg-blue-50 text-blue-700" : "text-gray-700 hover:bg-gray-100"
                }`}
                onClick={() => {
                  onSelectCriterion(option.criterion);
                  onClose();
                }}
              >
                <span
                  aria-hidden="true"
                  className={`h-2 w-2 shrink-0 rounded-full ${
                    selected ? "bg-blue-600" : "bg-gray-300"
                  }`}
                />
                <span className="min-w-0 flex-1 truncate">{option.label}</span>
              </button>
            );
          })}
        </div>
      ) : (
        <div className="px-2 py-1.5 text-[13px] text-gray-400">{t("filterMenu.noValues")}</div>
      )}
    </div>,
    document.body,
  );
}
