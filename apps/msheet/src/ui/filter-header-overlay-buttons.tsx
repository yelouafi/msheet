import { memo } from "react";
import { FilterIcon } from "./icons";
import {
  getFilterHeaderButtonLayout,
  type FilterHeaderOverlayColumn,
} from "./filter-header-overlay-columns";

interface FilterHeaderOverlayButtonsProps {
  activeMenuCol: number | null;
  activeMenuTargetKey: string | null;
  columns: FilterHeaderOverlayColumn[];
  getColumnButtonLabel: (headerLabel: string) => string;
  onToggleMenu: (
    entry: FilterHeaderOverlayColumn,
    trigger: HTMLButtonElement,
  ) => void;
}

export const FilterHeaderOverlayButtons = memo(function FilterHeaderOverlayButtons({
  activeMenuCol,
  activeMenuTargetKey,
  columns,
  getColumnButtonLabel,
  onToggleMenu,
}: FilterHeaderOverlayButtonsProps) {
  return (
    <div
      data-testid="filter-header-overlay"
      className="pointer-events-none absolute inset-0 z-[35]"
    >
      {columns.map((entry) => {
        const { left, size, top } = getFilterHeaderButtonLayout(entry);
        const menuIsActive = activeMenuTargetKey === entry.targetKey && activeMenuCol === entry.col;
        const active = entry.filtered || entry.sorted;

        return (
          <button
            key={`${entry.targetKey}:${entry.col}`}
            type="button"
            data-testid={`filter-header-button-${entry.col}`}
            data-filter-target={entry.targetKey}
            data-filtered={entry.filtered ? "true" : "false"}
            data-sorted={entry.sorted ? "true" : "false"}
            aria-label={getColumnButtonLabel(entry.headerLabel)}
            aria-haspopup="dialog"
            aria-expanded={menuIsActive}
            aria-controls={menuIsActive ? "filter-header-menu" : undefined}
            className={`pointer-events-auto absolute flex items-center justify-center rounded-sm transition ${
              active
                ? "text-blue-700"
                : "text-gray-500 hover:text-gray-700"
            }`}
            style={{
              left: `${left}px`,
              top: `${top}px`,
              width: `${size}px`,
              height: `${size}px`,
            }}
            onPointerDown={(event) => event.stopPropagation()}
            onMouseDown={(event) => event.stopPropagation()}
            onClick={(event) => {
              event.stopPropagation();
              onToggleMenu(entry, event.currentTarget);
            }}
          >
            <FilterIcon />
          </button>
        );
      })}
    </div>
  );
});
