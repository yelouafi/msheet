import { memo } from "react";
import type { GridOutlineControlsViewModel } from "./spreadsheet-ui-renderer";
import { useUiStrings } from "./ui-i18n";

export const OutlineControlsOverlay = memo(function OutlineControlsOverlay({
  model,
}: {
  model: GridOutlineControlsViewModel;
}) {
  const { t } = useUiStrings();
  return (
    <>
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
            className="pointer-events-auto absolute flex items-center justify-center rounded-[2px] border border-slate-400 bg-white text-[12px] font-semibold leading-none text-slate-700 shadow-sm hover:border-blue-500 hover:text-blue-700 focus:outline-none focus:ring-2 focus:ring-blue-500/70"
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
              model.dispatchCommand(control.command);
            }}
          >
            {control.collapsed ? "+" : "−"}
          </button>
        );
      })}
    </>
  );
});
