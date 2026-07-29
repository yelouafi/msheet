import {
  memo,
  useEffect,
  useMemo,
  useState,
} from "react";
import { ChevronDownIcon, FilterIcon } from "./icons";
import { PivotTableFilterMenu } from "./PivotTableFilterMenu";
import type { GridPivotTableOverlayViewModel } from "./spreadsheet-ui-renderer";
import { usePivotTableFieldListModel } from "./use-pivot-table-model";
import { useUiStrings } from "./ui-i18n";

interface PivotTableGridOverlayProps {
  model: GridPivotTableOverlayViewModel;
}

interface OpenPivotFilter {
  anchorRect: DOMRect;
  filterId: string;
}

export const PivotTableGridOverlay = memo(function PivotTableGridOverlay({
  model,
}: PivotTableGridOverlayProps) {
  const { t } = useUiStrings();
  const { actions, viewModel } = usePivotTableFieldListModel();
  const [openFilter, setOpenFilter] = useState<OpenPivotFilter | null>(null);

  useEffect(() => {
    setOpenFilter(null);
  }, [model.pivotTableId]);

  const filterItem = useMemo(() => (
    openFilter
      ? viewModel?.areas.filters.find(
          (item) => item.id === openFilter.filterId,
        ) ?? null
      : null
  ), [openFilter, viewModel]);

  if (!model.pivotTableId) return null;

  return (
    <>
      <div
        className="pointer-events-none absolute inset-0 z-[31]"
        data-testid="pivot-table-grid-overlay"
      >
        {model.outlineFrames.map((frame) => (
          <div
            key={frame.id}
            data-testid="pivot-table-outline-frame"
            className="pointer-events-none absolute"
            style={{
              borderBottom: frame.sides.bottom
                ? "2px solid rgb(22 163 74)"
                : "none",
              borderLeft: frame.sides.left
                ? "2px solid rgb(22 163 74)"
                : "none",
              borderRight: frame.sides.right
                ? "2px solid rgb(22 163 74)"
                : "none",
              borderTop: frame.sides.top
                ? "2px solid rgb(22 163 74)"
                : "none",
              boxSizing: "border-box",
              height: `${frame.rect.height}px`,
              left: `${frame.rect.left}px`,
              position: "absolute",
              top: `${frame.rect.top}px`,
              width: `${frame.rect.width}px`,
            }}
          />
        ))}

        {model.fieldHeaderAnchors.map((anchor) => (
          <button
            key={anchor.id}
            type="button"
            aria-label={t("pivotTable.gridSelectField", {
              label: anchor.label,
            })}
            className="pointer-events-auto absolute flex items-center justify-center rounded-[2px] border border-emerald-700/40 bg-white/95 text-emerald-800 opacity-0 shadow-sm transition-opacity hover:opacity-100 focus:opacity-100 focus:outline-none focus:ring-2 focus:ring-emerald-600/40"
            data-pivot-header-role={anchor.role}
            data-testid={`pivot-table-field-header-anchor-${anchor.coord.row}-${anchor.coord.col}`}
            style={{
              height: `${anchor.buttonRect.height}px`,
              left: `${anchor.buttonRect.left}px`,
              pointerEvents: "auto",
              position: "absolute",
              top: `${anchor.buttonRect.top}px`,
              width: `${anchor.buttonRect.width}px`,
              zIndex: 34,
            }}
            title={t("pivotTable.gridSelectField", {
              label: anchor.label,
            })}
            onPointerDown={(event) => {
              event.preventDefault();
              event.stopPropagation();
              actions.selectGridHeader(anchor.coord);
            }}
            onClick={(event) => event.stopPropagation()}
          >
            <ChevronDownIcon />
          </button>
        ))}

        {model.filterAnchors.map((anchor) => (
          <button
            key={anchor.id}
            type="button"
            aria-label={t("pivotTable.filterTitle", {
              label: anchor.label,
            })}
            aria-haspopup="dialog"
            aria-expanded={openFilter?.filterId === anchor.filterId}
            className={`pointer-events-auto absolute flex items-center justify-center rounded-[2px] border bg-white shadow-sm transition hover:opacity-100 focus:outline-none focus:ring-2 focus:ring-emerald-600/40 ${
              anchor.isActive
                ? "border-emerald-700 text-emerald-800 opacity-100"
                : "border-emerald-700/50 text-emerald-700 opacity-70"
            }`}
            data-filter-active={anchor.isActive ? "true" : "false"}
            data-testid={`pivot-table-filter-anchor-${anchor.filterId}`}
            style={{
              height: `${anchor.buttonRect.height}px`,
              left: `${anchor.buttonRect.left}px`,
              pointerEvents: "auto",
              position: "absolute",
              top: `${anchor.buttonRect.top}px`,
              width: `${anchor.buttonRect.width}px`,
              zIndex: 35,
            }}
            title={t("pivotTable.filterTitle", {
              label: anchor.label,
            })}
            onPointerDown={(event) => {
              event.preventDefault();
              event.stopPropagation();
            }}
            onClick={(event) => {
              event.stopPropagation();
              const nextOpen = openFilter?.filterId === anchor.filterId
                ? null
                : {
                    anchorRect: event.currentTarget.getBoundingClientRect(),
                    filterId: anchor.filterId,
                  };
              setOpenFilter(nextOpen);
            }}
          >
            <FilterIcon />
          </button>
        ))}
      </div>

      {openFilter && filterItem?.filter ? (
        <PivotTableFilterMenu
          anchorRect={openFilter.anchorRect}
          fieldLabel={filterItem.label}
          filter={filterItem.filter}
          onClose={() => setOpenFilter(null)}
          onCommand={(command) => {
            actions.dispatchFieldCommand(command);
          }}
        />
      ) : null}
    </>
  );
});
