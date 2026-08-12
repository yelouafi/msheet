import { SplitPaneInteractionController } from "@msheet/interaction";
import { memo, useRef, type CSSProperties, type PointerEvent } from "react";
import {
  resolveGridSplitPaneDragRatio,
  type GridSplitPaneAxis,
  type GridSplitPaneViewModel,
} from "./spreadsheet-ui-renderer";

interface GridSplitPaneOverlayProps {
  model: GridSplitPaneViewModel | undefined;
  onRatioChange: (axis: GridSplitPaneAxis, ratio: number | null) => void;
}

export const GridSplitPaneOverlay = memo(function GridSplitPaneOverlay({
  model,
  onRatioChange,
}: GridSplitPaneOverlayProps) {
  const controllerRef = useRef(new SplitPaneInteractionController());
  const hostRef = useRef<HTMLDivElement | null>(null);
  if (!model?.enabled) return null;

  const move = (event: PointerEvent<HTMLDivElement>) => {
    const drag = controllerRef.current.getState();
    const host = hostRef.current;
    if (!drag || !host || event.pointerId !== drag.pointerId) return;
    const rect = host.getBoundingClientRect();
    const result = controllerRef.current.handle({
      kind: "moveSplitPaneDrag",
      pointerId: event.pointerId,
      ratio: resolveGridSplitPaneDragRatio({
        axis: drag.axis,
        point: {
          x: event.clientX - rect.left,
          y: event.clientY - rect.top,
        },
        surfaceRect: model.dragBounds,
      }),
    });
    if (result.command) {
      onRatioChange(result.command.axis, result.command.ratio);
    }
  };
  const finish = (event: PointerEvent<HTMLDivElement>) => {
    controllerRef.current.handle({
      kind: "endSplitPaneDrag",
      pointerId: event.pointerId,
    });
    event.currentTarget.releasePointerCapture?.(event.pointerId);
  };

  return (
    <div
      ref={hostRef}
      className="pointer-events-none absolute inset-0 z-[6]"
      data-active-split-pane={model.activePaneId}
      data-pane-scrolls={JSON.stringify(Object.fromEntries(
        model.panes.map((pane) => [pane.id, pane.scroll]),
      ))}
      data-testid="grid-split-pane-overlay"
    >
      {model.bars.map((bar) => (
        <div
          key={bar.axis}
          aria-label={bar.axis === "horizontal"
            ? "Move horizontal split"
            : "Move vertical split"}
          className="pointer-events-auto absolute bg-gray-300 outline-none hover:bg-green-500 focus-visible:ring-2 focus-visible:ring-green-600"
          data-split-axis={bar.axis}
          data-testid={bar.testId}
          role="separator"
          tabIndex={0}
          style={{
            cursor: bar.cursor,
            height: `${bar.rect.height}px`,
            left: `${bar.rect.left}px`,
            top: `${bar.rect.top}px`,
            width: `${bar.rect.width}px`,
          } satisfies CSSProperties}
          onPointerDown={(event) => {
            if (event.button !== 0 || event.isPrimary === false) return;
            controllerRef.current.handle({
              axis: bar.axis,
              kind: "beginSplitPaneDrag",
              pointerId: event.pointerId,
            });
            event.currentTarget.setPointerCapture?.(event.pointerId);
            event.preventDefault();
            event.stopPropagation();
          }}
          onPointerMove={move}
          onPointerUp={finish}
          onPointerCancel={(event) => {
            controllerRef.current.handle({
              kind: "cancelSplitPaneDrag",
              pointerId: event.pointerId,
            });
          }}
        />
      ))}
    </div>
  );
});
