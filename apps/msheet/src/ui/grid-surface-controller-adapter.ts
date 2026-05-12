import type { CSSProperties, HTMLAttributes } from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridRootSurfaceController } from "./use-grid-root-interaction-system";

export type GridSurfaceElementProps = Pick<
  HTMLAttributes<HTMLDivElement>,
  | "className"
  | "onContextMenu"
  | "onDoubleClick"
  | "onPointerDown"
  | "onPointerLeave"
  | "onPointerMove"
> & {
  "data-testid": string;
  style: CSSProperties;
};

export interface GridSurfaceElementPropsInput {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  surfaceController: GridRootSurfaceController;
}

export function getGridSurfaceElementProps({
  freeze,
  layout,
  surfaceController,
}: GridSurfaceElementPropsInput): GridSurfaceElementProps {
  return {
    "data-testid": "grid-surface",
    className: "absolute z-[2] select-none",
    onPointerDown: surfaceController.onPointerDown,
    onPointerLeave: surfaceController.onPointerLeave,
    onPointerMove: surfaceController.onPointerMove,
    onDoubleClick: surfaceController.onDoubleClick,
    onContextMenu: surfaceController.onContextMenu,
    style: {
      touchAction: "none",
      left: `${ROW_HEADER_WIDTH}px`,
      top: `${COL_HEADER_HEIGHT}px`,
      width: `${layout.width + freeze.width}px`,
      height: `${layout.height + freeze.height}px`,
      ...(surfaceController.surfaceCursor
        ? { cursor: surfaceController.surfaceCursor }
        : {}),
    },
  };
}
