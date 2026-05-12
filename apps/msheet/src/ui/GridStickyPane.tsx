import type { CSSProperties, ReactNode } from "react";
import { gridRenderController } from "./grid-render-controller";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { OverlayPanePlacement } from "./spreadsheet-ui-renderer";

export type GridStickyPanePlacement = OverlayPanePlacement;

interface GridStickyPaneProps extends OverlayPanePlacement {
  children: ReactNode;
  className?: string;
  zIndex?: CSSProperties["zIndex"];
}

export function getStickyPanePositionStyle({
  left,
  placement,
  top,
}: {
  left: number;
  placement: GridStickyPanePlacement;
  top: number;
}): Pick<CSSProperties, "left" | "top"> {
  const position = getStickyPanePosition({ left, placement, top });

  return {
    left: `${position.left}px`,
    top: `${position.top}px`,
  };
}

export function getStickyPanePosition({
  left,
  placement,
  top,
}: {
  left: number;
  placement: GridStickyPanePlacement;
  top: number;
}): { left: number; top: number } {
  return gridRenderController.getOverlayPaneLocalPosition({ left, placement, top });
}

export function GridStickyPane({
  children,
  className,
  stickyX,
  stickyY,
  zIndex,
}: GridStickyPaneProps) {
  if (!stickyX && !stickyY) return <>{children}</>;

  return (
    <div
      className={["sticky", className].filter(Boolean).join(" ")}
      style={{
        pointerEvents: "none",
        position: "sticky",
        left: stickyX ? `${ROW_HEADER_WIDTH}px` : undefined,
        top: stickyY ? `${COL_HEADER_HEIGHT}px` : undefined,
        width: 0,
        height: 0,
        zIndex,
      }}
    >
      {children}
    </div>
  );
}
