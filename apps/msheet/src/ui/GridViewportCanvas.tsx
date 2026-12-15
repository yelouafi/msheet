import { memo } from "react";
import type { GridViewportCanvasModel } from "./spreadsheet-ui-renderer";
import { PICK_TARGET_ATTRIBUTE } from "./kit/ModalDialog";

interface GridViewportCanvasProps {
  attachCanvasElement: (canvas: HTMLCanvasElement | null) => void;
  formatPainterActive?: boolean;
  model: GridViewportCanvasModel;
}

export const GridViewportCanvas = memo(function GridViewportCanvas({
  attachCanvasElement,
  formatPainterActive = false,
  model,
}: GridViewportCanvasProps) {
  const { host } = model;
  const pageLayout = model.frameModel.pageLayout;

  return (
    <div
      className={host.root.className}
      aria-hidden={host.root.ariaHidden}
      data-page-count={pageLayout.pageCount}
      data-page-view-mode={pageLayout.mode}
      data-split-pane-count={model.frameModel.renderTransaction.splitPane?.panes.length ?? 1}
      data-active-split-pane={model.frameModel.renderTransaction.splitPane?.activePaneId ?? "single"}
      data-testid="grid-page-view"
      {...{[PICK_TARGET_ATTRIBUTE]: ""}}
      style={host.root.style}
    >
      <canvas
        ref={attachCanvasElement}
        data-format-painter-active={formatPainterActive ? "true" : undefined}
        data-testid={host.canvas.testId}
        {...{[PICK_TARGET_ATTRIBUTE]: ""}}
        className={host.canvas.className}
        style={{
          ...host.canvas.style,
          ...(formatPainterActive ? { cursor: "copy" } : {}),
        }}
      />
    </div>
  );
});
