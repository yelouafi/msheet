import { memo } from "react";
import {
  ChevronDownIcon,
  ColorFilterIcon,
  FilterIcon,
  MoveDownIcon,
  MoveUpIcon,
} from "./icons";
import type {
  GridFilterHeaderButtonViewModel,
  GridFilterHeaderMenuAnchorViewModel,
} from "./spreadsheet-ui-renderer";
import type {
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";

type FilterHeaderOverlayButton = GridFilterHeaderButtonViewModel<
  WorksheetFilterTarget,
  WorksheetFilterSort
>;

type FilterHeaderMenuAnchor = GridFilterHeaderMenuAnchorViewModel<
  WorksheetFilterTarget,
  WorksheetFilterSort
>;

interface FilterHeaderOverlayButtonsProps {
  activeMenuAnchor: FilterHeaderMenuAnchor | null;
  columns: FilterHeaderOverlayButton[];
  getColumnButtonLabel: (headerLabel: string) => string;
  onToggleMenu: (entry: FilterHeaderOverlayButton) => void;
}

function getFilterHeaderButtonIcon(entry: FilterHeaderOverlayButton) {
  if (entry.filtered) return <FilterIcon />;
  if (entry.sort?.kind === "value") {
    return entry.sort.order === "asc" ? <MoveUpIcon /> : <MoveDownIcon />;
  }
  if (entry.sort?.kind === "color") return <ColorFilterIcon />;
  return <ChevronDownIcon />;
}

export const FilterHeaderOverlayButtons = memo(function FilterHeaderOverlayButtons({
  activeMenuAnchor,
  columns,
  getColumnButtonLabel,
  onToggleMenu,
}: FilterHeaderOverlayButtonsProps) {
  return (
    <>
      {columns.map((entry) => {
        const menuIsActive = activeMenuAnchor?.button.id === entry.id;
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
            className={`pointer-events-auto absolute flex items-center justify-center rounded-[2px] border shadow-sm transition focus:outline-none focus:ring-2 focus:ring-blue-500/70 ${
              active
                ? "border-blue-700 bg-white text-blue-700"
                : "border-slate-400 bg-slate-100 text-slate-700 hover:border-slate-500 hover:bg-white hover:text-slate-900"
            }`}
            style={{
              alignItems: "center",
              display: "flex",
              justifyContent: "center",
              left: `${entry.rect.left}px`,
              pointerEvents: "auto",
              position: "absolute",
              top: `${entry.rect.top}px`,
              width: `${entry.rect.width}px`,
              height: `${entry.rect.height}px`,
              zIndex: 35,
            }}
            onPointerDown={(event) => event.stopPropagation()}
            onMouseDown={(event) => event.stopPropagation()}
            onClick={(event) => {
              event.stopPropagation();
              onToggleMenu(entry);
            }}
          >
            {getFilterHeaderButtonIcon(entry)}
          </button>
        );
      })}
    </>
  );
});
