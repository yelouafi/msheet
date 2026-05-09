import { memo } from "react";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { useBorderOverlayModel } from "./use-border-overlay-model";

interface BorderOverlayProps {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  viewport: GridViewportState;
}

export const BorderOverlay = memo(function BorderOverlay({
  freeze,
  layout,
  viewport,
}: BorderOverlayProps) {
  const lines = useBorderOverlayModel(layout, viewport, freeze);

  return (
    <div
      data-testid="border-overlay"
      aria-hidden="true"
      className="pointer-events-none absolute inset-0 z-10 overflow-visible"
    >
      {lines.map((line) => (
        <div
          key={line.key}
          data-border-edge-key={line.key}
          className="absolute"
          style={line.style}
        />
      ))}
    </div>
  );
});
