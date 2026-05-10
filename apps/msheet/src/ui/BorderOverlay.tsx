import { memo } from "react";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import { useBorderOverlayModel } from "./use-border-overlay-model";
import { GridStickyPane, getStickyPanePositionStyle } from "./GridStickyPane";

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
      style={{ opacity: 0 }}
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
  const placement = {
    stickyLeftOffset: line.stickyLeftOffset,
    stickyTopOffset: line.stickyTopOffset,
    stickyX: line.stickyX,
    stickyY: line.stickyY,
  };
  const style = {
    ...line.style,
    ...getStickyPanePositionStyle({
      left: getStylePixelValue(line.style.left),
      placement,
      top: getStylePixelValue(line.style.top),
    }),
  };
  const border = (
    <div
      data-border-edge-key={line.key}
      className="absolute"
      style={style}
    />
  );

  return (
    <GridStickyPane
      className="pointer-events-none"
      stickyX={line.stickyX}
      stickyY={line.stickyY}
    >
      {border}
    </GridStickyPane>
  );
}

function getStylePixelValue(value: unknown): number {
  if (typeof value === "number") return value;
  if (typeof value !== "string") return 0;
  const parsed = Number.parseFloat(value);
  return Number.isFinite(parsed) ? parsed : 0;
}
