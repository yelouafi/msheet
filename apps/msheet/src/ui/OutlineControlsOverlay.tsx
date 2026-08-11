import { memo } from "react";
import type { GridOutlineControlsViewModel } from "./spreadsheet-ui-renderer";
import { useUiStrings } from "./ui-i18n";
import { useOutlineControlsActions } from "./use-outline-controls-actions";

export const OutlineControlsOverlay = memo(function OutlineControlsOverlay({
  model,
}: {
  model: GridOutlineControlsViewModel;
}) {
  const { t } = useUiStrings();
  const dispatchCommand = useOutlineControlsActions();
  return (
    <>
      {model.brackets.flatMap((bracket) => bracket.segments.map((segment, index) => (
        <div
          key={`${bracket.id}:${index}`}
          data-testid={index === 0
            ? `outline-bracket-${bracket.axis}-${bracket.groupId}`
            : undefined}
          aria-hidden="true"
          className="pointer-events-none absolute bg-slate-400"
          style={{
            left: `${segment.left}px`,
            top: `${segment.top}px`,
            width: `${segment.width}px`,
            height: `${segment.height}px`,
            zIndex: 34,
          }}
        />
      )))}
      {model.levelControls.map((control) => (
        <button
          key={control.id}
          type="button"
          data-testid={`outline-level-${control.axis}-${control.level}`}
          aria-label={t(
            control.axis === "row"
              ? "outline.showRowLevel"
              : "outline.showColumnLevel",
            { level: control.level },
          )}
          aria-pressed={control.selected}
          className={`pointer-events-auto absolute flex items-center justify-center rounded-[2px] border text-[10px] font-medium leading-none shadow-sm focus:outline-none focus:ring-2 focus:ring-blue-500/70 ${
            control.selected
              ? "border-blue-500 bg-blue-50 text-blue-700"
              : "border-slate-400 bg-slate-50 text-slate-700 hover:border-blue-500 hover:text-blue-700"
          }`}
          style={{
            left: `${control.rect.left}px`,
            top: `${control.rect.top}px`,
            width: `${control.rect.width}px`,
            height: `${control.rect.height}px`,
            pointerEvents: "auto",
            zIndex: 36,
          }}
          onPointerDown={(event) => event.stopPropagation()}
          onMouseDown={(event) => event.stopPropagation()}
          onClick={(event) => {
            event.stopPropagation();
            dispatchCommand(control.command);
          }}
        >
          {control.level}
        </button>
      ))}
      {model.controls.map((control) => {
        const labelKey = control.axis === "row"
          ? control.collapsed ? "outline.expandRows" : "outline.collapseRows"
          : control.collapsed ? "outline.expandColumns" : "outline.collapseColumns";
        return (
          <button
            key={control.id}
            type="button"
            data-testid={`outline-control-${control.axis}-${control.groupId}`}
            data-outline-axis={control.axis}
            data-outline-collapsed={control.collapsed ? "true" : "false"}
            aria-label={t(labelKey, {
              start: control.start + 1,
              end: control.end + 1,
            })}
            className="pointer-events-auto absolute flex items-center justify-center rounded-[2px] border border-slate-400 bg-slate-50 text-[11px] font-semibold leading-none text-slate-700 shadow-sm hover:border-blue-500 hover:text-blue-700 focus:outline-none focus:ring-2 focus:ring-blue-500/70"
            style={{
              left: `${control.rect.left}px`,
              top: `${control.rect.top}px`,
              width: `${control.rect.width}px`,
              height: `${control.rect.height}px`,
              pointerEvents: "auto",
              zIndex: 36,
            }}
            onPointerDown={(event) => event.stopPropagation()}
            onMouseDown={(event) => event.stopPropagation()}
            onClick={(event) => {
              event.stopPropagation();
              dispatchCommand(control.command);
            }}
          >
            {control.collapsed ? "+" : "−"}
          </button>
        );
      })}
    </>
  );
});
