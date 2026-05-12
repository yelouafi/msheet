import { memo } from "react";
import { gridRenderController } from "./grid-render-controller";
import {
  ChevronDownIcon,
  ColorFilterIcon,
  FilterIcon,
  MoveDownIcon,
  MoveUpIcon,
} from "./icons";
import type { FilterHeaderOverlayColumn } from "./filter-header-overlay-columns";
import { GridStickyPane, getStickyPanePositionStyle } from "./GridStickyPane";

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

function getFilterHeaderButtonIcon(entry: FilterHeaderOverlayColumn) {
  if (entry.filtered) return <FilterIcon />;
  if (entry.sort?.kind === "value") {
    return entry.sort.order === "asc" ? <MoveUpIcon /> : <MoveDownIcon />;
  }
  if (entry.sort?.kind === "color") return <ColorFilterIcon />;
  return <ChevronDownIcon />;
}

export const FilterHeaderOverlayButtons = memo(function FilterHeaderOverlayButtons({
  activeMenuCol,
  activeMenuTargetKey,
  columns,
  getColumnButtonLabel,
  onToggleMenu,
}: FilterHeaderOverlayButtonsProps) {
  return (
    <>
      {columns.map((entry) => {
        const menuIsActive = activeMenuTargetKey === entry.targetKey && activeMenuCol === entry.col;
        const active = entry.filtered || entry.sorted;
        const { stickyX, stickyY } = gridRenderController.getOverlayPaneStickyAxes(entry);

        const button = (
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
              ...getStickyPanePositionStyle({
                left: entry.buttonRect.left,
                placement: entry,
                top: entry.buttonRect.top,
              }),
              alignItems: "center",
              display: "flex",
              justifyContent: "center",
              pointerEvents: "auto",
              position: "absolute",
              width: `${entry.buttonRect.width}px`,
              height: `${entry.buttonRect.height}px`,
            }}
            onPointerDown={(event) => event.stopPropagation()}
            onMouseDown={(event) => event.stopPropagation()}
            onClick={(event) => {
              event.stopPropagation();
              onToggleMenu(entry, event.currentTarget);
            }}
          >
            {getFilterHeaderButtonIcon(entry)}
          </button>
        );

        return (
          <GridStickyPane
            key={`${entry.targetKey}:${entry.col}`}
            className="pointer-events-none"
            stickyX={stickyX}
            stickyY={stickyY}
            zIndex={35}
          >
            {button}
          </GridStickyPane>
        );
      })}
    </>
  );
});
