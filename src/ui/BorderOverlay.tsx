import { memo, useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { BorderStyle } from "../engine/core/types";
import { parseBorderEdgeKey } from "../engine/formatting";
import {
  getBorderEdgeLayoutRect,
  type GridLayoutMetrics,
} from "../engine/layout";
import { coverGridSeamStrokeRect, rectToStyle, snapThinStrokeRect } from "./layout/sheet-layout";

interface BorderOverlayProps {
  layout: GridLayoutMetrics;
}

export const BorderOverlay = memo(function BorderOverlay({ layout }: BorderOverlayProps) {
  const borderEdgesKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.borderEdges ?? {}),
  );

  const borderEdges = useMemo(
    () => JSON.parse(borderEdgesKey) as Record<string, BorderStyle>,
    [borderEdgesKey],
  );

  const lines = useMemo(() => {
    return Object.entries(borderEdges).flatMap(([key, style]) => {
      const edge = parseBorderEdgeKey(key);
      if (!edge) return [];
      const rect = getBorderEdgeLayoutRect(layout, edge, style.width);
      if (!rect) return [];
      const snappedRect = snapThinStrokeRect(
        coverGridSeamStrokeRect(rect, edge.axis === "horizontal" ? "horizontal" : "vertical"),
        edge.axis === "horizontal" ? "horizontal" : "vertical",
      );

      return [{
        key,
        style: {
          ...rectToStyle(snappedRect),
          backgroundColor: style.color,
        },
      }];
    });
  }, [borderEdges, layout]);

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
