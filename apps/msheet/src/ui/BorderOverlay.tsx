import { memo } from "react";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import { useBorderOverlayModel } from "./use-border-overlay-model";

interface BorderOverlayProps {
  layout: GridLayoutMetrics;
}

export const BorderOverlay = memo(function BorderOverlay({ layout }: BorderOverlayProps) {
  const lines = useBorderOverlayModel(layout);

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
