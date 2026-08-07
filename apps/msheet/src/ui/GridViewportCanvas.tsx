import { memo, type CSSProperties } from "react";
import type {
  GridViewportCanvasModel,
  GridViewportDynamicOverlayItem,
} from "./spreadsheet-ui-renderer";

interface GridViewportCanvasProps {
  attachCanvasElement: (canvas: HTMLCanvasElement | null) => void;
  attachOverlayCanvasElement: (canvas: HTMLCanvasElement | null) => void;
  model: GridViewportCanvasModel;
}

export const GridViewportCanvas = memo(function GridViewportCanvas({
  attachCanvasElement,
  attachOverlayCanvasElement,
  model,
}: GridViewportCanvasProps) {
  const { host } = model;

  return (
    <div
      className={host.root.className}
      aria-hidden={host.root.ariaHidden}
      style={host.root.style}
    >
      <canvas
        ref={attachCanvasElement}
        data-testid={host.canvas.testId}
        className={host.canvas.className}
        style={host.canvas.style}
      />
      <canvas
        ref={attachOverlayCanvasElement}
        data-testid={host.overlayCanvas.testId}
        className={host.overlayCanvas.className}
        style={host.overlayCanvas.style}
      />
      {model.dynamicOverlayItems.map((item, index) => (
        <div
          key={`${item.kind}:${item.rect.left}:${item.rect.top}:${index}`}
          data-grid-dynamic-overlay-kind={item.kind}
          data-grid-dynamic-overlay-color={item.backgroundColor}
          data-grid-dynamic-overlay-height={item.rect.height}
          data-grid-dynamic-overlay-left={item.rect.left}
          data-grid-dynamic-overlay-top={item.rect.top}
          data-grid-dynamic-overlay-width={item.rect.width}
          style={getDynamicOverlayItemStyle(item)}
        >
          {item.text}
        </div>
      ))}
    </div>
  );
});

function getDynamicOverlayItemStyle(
  item: GridViewportDynamicOverlayItem,
): CSSProperties {
  const style: CSSProperties = {
    backgroundColor: item.backgroundColor,
    height: item.rect.height,
    left: item.rect.left,
    pointerEvents: "none",
    position: "absolute",
    top: item.rect.top,
    width: item.rect.width,
  };
  if (item.composite) style.mixBlendMode = item.composite;
  if (item.kind === "header") {
    return {
      ...style,
      alignItems: "center",
      color: item.textColor,
      display: "flex",
      font: item.font,
      justifyContent: "center",
    };
  }
  if (item.kind === "line" && item.lineStyle !== "solid") {
    const dash = item.lineStyle === "dotted" ? 2 : 6;
    const gap = item.lineStyle === "dotted" ? 3 : 4;
    const direction = item.axis === "horizontal" ? "to right" : "to bottom";
    return {
      ...style,
      backgroundColor: "transparent",
      backgroundImage: `repeating-linear-gradient(${direction}, ${item.backgroundColor} 0 ${dash}px, transparent ${dash}px ${dash + gap}px)`,
    };
  }
  return style;
}
