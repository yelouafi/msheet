import type { CSSProperties, ReactNode } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";

export interface GridStickyPanePlacement {
  stickyLeftOffset?: number;
  stickyTopOffset?: number;
  stickyX?: boolean;
  stickyY?: boolean;
}

interface GridStickyPaneProps extends GridStickyPanePlacement {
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
  return {
    left: placement.stickyX ? left - (placement.stickyLeftOffset ?? 0) : left,
    top: placement.stickyY ? top - (placement.stickyTopOffset ?? 0) : top,
  };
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
