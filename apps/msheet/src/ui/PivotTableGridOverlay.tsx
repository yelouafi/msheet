import {
  memo,
  useEffect,
  useState,
} from "react";
import { createPortal } from "react-dom";
import {
  ChevronDownIcon,
  FilterIcon,
  MoveDownIcon,
  MoveUpIcon,
} from "./icons";
import { PivotTableFilterMenu } from "./PivotTableFilterMenu";
import { PivotTableGridFieldMenu } from "./PivotTableGridFieldMenu";
import { PivotTableLabelFilterDialog } from "./PivotTableLabelFilterDialog";
import { PivotTableRankFilterDialog } from "./PivotTableRankFilterDialog";
import { PivotTableValueFilterDialog } from "./PivotTableValueFilterDialog";
import type { GridPivotTableOverlayViewModel } from "./spreadsheet-ui-renderer";
import { usePivotTableGridModel } from "./use-pivot-table-grid-model";
import { useUiStrings } from "./ui-i18n";

interface PivotTableGridOverlayProps {
  model: GridPivotTableOverlayViewModel;
}

function restorePivotTableFieldHeaderFocus(
  coord: { row: number; col: number },
): void {
  document.getElementById(
    `pivot-table-field-header-${coord.row}-${coord.col}`,
  )?.focus();
}

export const PivotTableGridOverlay = memo(function PivotTableGridOverlay({
  model,
}: PivotTableGridOverlayProps) {
  const { t } = useUiStrings();
  const { actions, filterMenu } = usePivotTableGridModel();
  const [filterAnchorRect, setFilterAnchorRect] = useState<DOMRect | null>(null);
  const [fieldMenuTarget, setFieldMenuTarget] = useState<{
    anchorId: string;
    anchorRect: DOMRect;
  } | null>(null);
  const [labelFilterTarget, setLabelFilterTarget] = useState<{
    anchorId: string;
    operator:
      NonNullable<GridPivotTableOverlayViewModel[
        "fieldHeaderAnchors"
      ][number]["axisField"]>["labelFilter"]["operator"];
  } | null>(null);
  const [valueFilterTarget, setValueFilterTarget] = useState<{
    anchorId: string;
    operator:
      NonNullable<GridPivotTableOverlayViewModel[
        "fieldHeaderAnchors"
      ][number]["axisField"]>["valueFilter"]["operator"];
  } | null>(null);
  const [rankFilterTarget, setRankFilterTarget] = useState<{
    anchorId: string;
    direction:
      NonNullable<GridPivotTableOverlayViewModel[
        "fieldHeaderAnchors"
      ][number]["axisField"]>["rankFilter"]["direction"];
  } | null>(null);

  useEffect(() => {
    setFilterAnchorRect(null);
    setFieldMenuTarget(null);
    setLabelFilterTarget(null);
    setValueFilterTarget(null);
    setRankFilterTarget(null);
  }, [model.pivotTableId]);

  const pivotTableId = model.pivotTableId;
  if (!pivotTableId) return null;
  const fieldMenuAnchor = fieldMenuTarget
    ? model.fieldHeaderAnchors.find(
        (anchor) => (
          anchor.id === fieldMenuTarget.anchorId
          && Boolean(anchor.axisField)
        ),
      ) ?? null
    : null;
  const labelFilterAnchor = labelFilterTarget
    ? model.fieldHeaderAnchors.find(
        (anchor) => (
          anchor.id === labelFilterTarget.anchorId
          && Boolean(anchor.axisField)
        ),
      ) ?? null
    : null;
  const valueFilterAnchor = valueFilterTarget
    ? model.fieldHeaderAnchors.find(
        (anchor) => (
          anchor.id === valueFilterTarget.anchorId
          && Boolean(anchor.axisField)
        ),
      ) ?? null
    : null;
  const rankFilterAnchor = rankFilterTarget
    ? model.fieldHeaderAnchors.find(
        (anchor) => (
          anchor.id === rankFilterTarget.anchorId
          && Boolean(anchor.axisField)
        ),
      ) ?? null
    : null;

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

        {model.memberExpansionAnchors.map((anchor) => {
          const label = t(
            anchor.isExpanded
              ? "pivotTable.collapseMember"
              : "pivotTable.expandMember",
            { label: anchor.label },
          );
          return (
            <button
              key={anchor.id}
              type="button"
              aria-label={label}
              aria-expanded={anchor.isExpanded}
              className="pointer-events-auto absolute flex items-center justify-center rounded-none border border-[#9fb4cc] bg-[#eef1f4] p-0 shadow-none transition-colors hover:border-[#7896b5] hover:bg-[#e4e9ee] focus:outline-none focus:ring-1 focus:ring-green-600/60"
              data-member-axis={anchor.axis}
              data-member-id={anchor.memberId}
              data-testid={`pivot-table-member-expansion-${anchor.coord.row}-${anchor.coord.col}`}
              style={{
                height: `${anchor.buttonRect.height}px`,
                left: `${anchor.buttonRect.left}px`,
                pointerEvents: "auto",
                position: "absolute",
                top: `${anchor.buttonRect.top}px`,
                width: `${anchor.buttonRect.width}px`,
                zIndex: 35,
              }}
              title={label}
              onPointerDown={(event) => {
                event.preventDefault();
                event.stopPropagation();
              }}
              onClick={(event) => {
                event.stopPropagation();
                actions.dispatchCommand(anchor.command);
              }}
            >
              <span
                aria-hidden="true"
                className="relative block h-[10px] w-[10px]"
                data-testid="pivot-table-member-expansion-icon"
              >
                <span className="absolute left-0 top-1/2 h-px w-full -translate-y-1/2 bg-[#365f91]" />
                {!anchor.isExpanded ? (
                  <span className="absolute left-1/2 top-0 h-full w-px -translate-x-1/2 bg-[#365f91]" />
                ) : null}
              </span>
            </button>
          );
        })}

        {model.fieldHeaderAnchors.map((anchor) => {
          const hasAxisMenu = Boolean(anchor.axisField);
          const active = anchor.isFiltered || Boolean(anchor.sortDirection);
          const menuIsOpen = fieldMenuAnchor?.id === anchor.id;
          const label = hasAxisMenu
            ? t("pivotTable.gridFieldMenuButton", { label: anchor.label })
            : t("pivotTable.gridSelectField", { label: anchor.label });

          return (
            <button
              key={anchor.id}
              id={`pivot-table-field-header-${anchor.coord.row}-${anchor.coord.col}`}
              type="button"
              aria-label={label}
              aria-haspopup={hasAxisMenu ? "dialog" : undefined}
              aria-expanded={hasAxisMenu ? menuIsOpen : undefined}
              aria-controls={
                menuIsOpen ? "pivot-table-grid-field-menu" : undefined
              }
              className={`pointer-events-auto absolute flex items-center justify-center rounded-[2px] border bg-white shadow-sm transition focus:outline-none focus:ring-2 focus:ring-green-600/40 ${
                hasAxisMenu
                  ? active
                    ? "border-green-700 text-green-700"
                    : "border-slate-400 bg-slate-100 text-slate-700 hover:border-slate-500 hover:bg-white hover:text-slate-900"
                  : "border-emerald-700/40 text-emerald-800 opacity-0 hover:opacity-100 focus:opacity-100"
              }`}
              data-filter-active={anchor.isFiltered ? "true" : "false"}
              data-pivot-header-role={anchor.role}
              data-sort-direction={anchor.sortDirection ?? "none"}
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
              title={label}
              onPointerDown={(event) => {
                event.preventDefault();
                event.stopPropagation();
                if (!hasAxisMenu) actions.selectHeader(anchor.coord);
              }}
              onClick={(event) => {
                event.stopPropagation();
                if (!hasAxisMenu) return;
                if (menuIsOpen) {
                  setFieldMenuTarget(null);
                  return;
                }
                actions.closeFilterMenu();
                setFilterAnchorRect(null);
                setFieldMenuTarget({
                  anchorId: anchor.id,
                  anchorRect: event.currentTarget.getBoundingClientRect(),
                });
              }}
            >
              {anchor.isFiltered ? (
                <FilterIcon />
              ) : anchor.sortDirection === "ascending" ? (
                <MoveUpIcon />
              ) : anchor.sortDirection === "descending" ? (
                <MoveDownIcon />
              ) : (
                <ChevronDownIcon />
              )}
            </button>
          );
        })}

        {model.filterAnchors.map((anchor) => (
          <button
            key={anchor.id}
            type="button"
            aria-label={t("pivotTable.filterTitle", {
              label: anchor.label,
            })}
            aria-haspopup="dialog"
            aria-expanded={
              filterMenu?.target.filterId === anchor.filterId
              && filterMenu.target.pivotTableId === pivotTableId
            }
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
              setFieldMenuTarget(null);
              const isOpen =
                filterMenu?.target.filterId === anchor.filterId
                && filterMenu.target.pivotTableId === pivotTableId;
              if (isOpen) {
                actions.closeFilterMenu();
                setFilterAnchorRect(null);
                return;
              }
              const opened = actions.openFilterMenu({
                fieldId: anchor.fieldId,
                filterId: anchor.filterId,
                pivotTableId,
              });
              if (opened) {
                setFilterAnchorRect(
                  event.currentTarget.getBoundingClientRect(),
                );
              }
            }}
          >
            <FilterIcon />
          </button>
        ))}
      </div>

      {filterAnchorRect && filterMenu ? (
        <PivotTableFilterMenu
          anchorRect={filterAnchorRect}
          fieldLabel={filterMenu.fieldLabel}
          filter={filterMenu.filter}
          onClose={() => {
            actions.closeFilterMenu();
            setFilterAnchorRect(null);
          }}
          onCommand={(command) => actions.dispatchFieldCommand(command)}
        />
      ) : null}

      {fieldMenuTarget && fieldMenuAnchor?.axisField ? (
        <PivotTableGridFieldMenu
          anchorRect={fieldMenuTarget.anchorRect}
          axisField={fieldMenuAnchor.axisField}
          fieldLabel={fieldMenuAnchor.label}
          onClose={() => setFieldMenuTarget(null)}
          onReturnFocus={() => {
            restorePivotTableFieldHeaderFocus(fieldMenuAnchor.coord);
          }}
          onCommand={(command) => actions.dispatchFieldCommand(command)}
          onOpenLabelFilter={(operator) => {
            setLabelFilterTarget({
              anchorId: fieldMenuAnchor.id,
              operator,
            });
            setValueFilterTarget(null);
            setRankFilterTarget(null);
          }}
          onOpenRankFilter={(direction) => {
            setRankFilterTarget({
              anchorId: fieldMenuAnchor.id,
              direction,
            });
            setLabelFilterTarget(null);
            setValueFilterTarget(null);
          }}
          onOpenValueFilter={(operator) => {
            setValueFilterTarget({
              anchorId: fieldMenuAnchor.id,
              operator,
            });
            setLabelFilterTarget(null);
            setRankFilterTarget(null);
          }}
        />
      ) : null}

      {labelFilterAnchor?.axisField
        ? createPortal(
            <PivotTableLabelFilterDialog
              fieldLabel={labelFilterAnchor.label}
              initialOperator={labelFilterTarget?.operator}
              labelFilter={labelFilterAnchor.axisField.labelFilter}
              onClose={() => setLabelFilterTarget(null)}
              onCommand={(command) => actions.dispatchFieldCommand(command)}
            />,
            document.body,
          )
        : null}

      {rankFilterAnchor?.axisField
        ? createPortal(
            <PivotTableRankFilterDialog
              fieldLabel={rankFilterAnchor.label}
              initialDirection={rankFilterTarget?.direction}
              rankFilter={rankFilterAnchor.axisField.rankFilter}
              onClose={() => setRankFilterTarget(null)}
              onCommand={(command) => actions.dispatchFieldCommand(command)}
            />,
            document.body,
          )
        : null}

      {valueFilterAnchor?.axisField
        ? createPortal(
            <PivotTableValueFilterDialog
              fieldLabel={valueFilterAnchor.label}
              initialOperator={valueFilterTarget?.operator}
              valueFilter={valueFilterAnchor.axisField.valueFilter}
              onClose={() => setValueFilterTarget(null)}
              onCommand={(command) => actions.dispatchFieldCommand(command)}
            />,
            document.body,
          )
        : null}
    </>
  );
});
