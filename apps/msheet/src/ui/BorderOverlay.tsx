import { memo } from "react";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import { useBorderOverlayModel } from "./use-border-overlay-model";

interface BorderOverlayProps {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
}

export const BorderOverlay = memo(function BorderOverlay({
  layout,
  renderTransaction,
}: BorderOverlayProps) {
  const lines = useBorderOverlayModel(layout, renderTransaction);

  return (
    <div
      data-testid="border-overlay"
      aria-hidden="true"
      className="pointer-events-none absolute inset-0 z-10 overflow-visible"
    >
      {lines.map((line) => (
        <BorderLine key={line.key} line={line} />
      ))}
    </div>
  );
});

function BorderLine({
  line,
}: {
  line: ReturnType<typeof useBorderOverlayModel>[number];
}) {
  const style = {
    ...line.style,
    left: line.stickyX
      ? `${getStylePixelValue(line.style.left) - (line.stickyLeftOffset ?? 0)}px`
      : line.style.left,
    top: line.stickyY
      ? `${getStylePixelValue(line.style.top) - (line.stickyTopOffset ?? 0)}px`
      : line.style.top,
  };
  const border = (
    <div
      data-border-edge-key={line.key}
      className="absolute"
      style={style}
    />
  );

  if (!line.stickyX && !line.stickyY) return border;

  return (
    <div
      className="sticky pointer-events-none"
      style={{
        left: line.stickyX ? `${ROW_HEADER_WIDTH}px` : undefined,
        top: line.stickyY ? `${COL_HEADER_HEIGHT}px` : undefined,
        width: 0,
        height: 0,
      }}
    >
      {border}
    </div>
  );
}

function getStylePixelValue(value: unknown): number {
  if (typeof value === "number") return value;
  if (typeof value !== "string") return 0;
  const parsed = Number.parseFloat(value);
  return Number.isFinite(parsed) ? parsed : 0;
}
