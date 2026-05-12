import {
  memo,
  useEffect,
  useRef,
} from "react";
import { CellEditor } from "./CellEditor";
import { FilterHeaderOverlay } from "./FilterHeaderOverlay";
import { GridContextMenuLayer } from "./GridContextMenuLayer";
import { TableTotalRowOverlay } from "./TableTotalRowOverlay";
import type { GridContextMenuState } from "./grid-context-menu-types";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import type { CellDisplayResolver } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics, GridWindow } from "./spreadsheet-ui-layout";
import type { GridSurfaceController } from "./use-grid-surface-controller";

interface GridSurfaceProps {
  cols: number;
  contextMenu: GridContextMenuState | null;
  hiddenColumnsKey: string;
  hiddenRowsKey: string;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  resolveMeasuredDisplay: CellDisplayResolver;
  rows: number;
  surfaceController: GridSurfaceController;
  visibleWindow: GridWindow;
  onCloseContextMenu: () => void;
}

export const GridSurface = memo(function GridSurface({
  cols,
  contextMenu,
  hiddenColumnsKey,
  hiddenRowsKey,
  freeze,
  layout,
  renderTransaction,
  resolveMeasuredDisplay,
  rows,
  surfaceController,
  visibleWindow,
  onCloseContextMenu,
}: GridSurfaceProps) {
  const surfaceControllerRef = useRef(surfaceController);
  surfaceControllerRef.current = surfaceController;

  useEffect(() => {
    const handleWindowPointerMove = (event: PointerEvent) => {
      surfaceControllerRef.current.onWindowPointerMove(event);
    };
    const handleWindowPointerUp = (event: PointerEvent) => {
      surfaceControllerRef.current.onWindowPointerUp(event);
    };
    const handleWindowPointerCancel = (event: PointerEvent) => {
      surfaceControllerRef.current.onWindowPointerCancel(event);
    };
    const handleWindowBlur = () => {
      surfaceControllerRef.current.onWindowBlur();
    };

    document.addEventListener("pointermove", handleWindowPointerMove);
    document.addEventListener("pointerup", handleWindowPointerUp);
    document.addEventListener("pointercancel", handleWindowPointerCancel);
    window.addEventListener("blur", handleWindowBlur);

    return () => {
      document.removeEventListener("pointermove", handleWindowPointerMove);
      document.removeEventListener("pointerup", handleWindowPointerUp);
      document.removeEventListener("pointercancel", handleWindowPointerCancel);
      window.removeEventListener("blur", handleWindowBlur);
    };
  }, []);

  return (
    <div
      data-testid="grid-surface"
      className="absolute z-[2] select-none"
      onPointerDown={surfaceController.onPointerDown}
      onPointerLeave={surfaceController.onPointerLeave}
      onPointerMove={surfaceController.onPointerMove}
      onDoubleClick={surfaceController.onDoubleClick}
      onContextMenu={surfaceController.onContextMenu}
      style={{
        touchAction: "none",
        left: `${ROW_HEADER_WIDTH}px`,
        top: `${COL_HEADER_HEIGHT}px`,
        width: `${layout.width + freeze.width}px`,
        height: `${layout.height + freeze.height}px`,
        ...(surfaceController.surfaceCursor
          ? { cursor: surfaceController.surfaceCursor }
          : {}),
      }}
    >
      <FilterHeaderOverlay
        layout={layout}
        renderTransaction={renderTransaction}
        visibleWindow={visibleWindow}
        resolveDisplayText={(cell) => resolveMeasuredDisplay(cell).text}
      />
      <TableTotalRowOverlay
        layout={layout}
        renderTransaction={renderTransaction}
      />
      <CellEditor layout={layout} renderTransaction={renderTransaction} />
      <GridContextMenuLayer
        cols={cols}
        contextMenu={contextMenu}
        hiddenColumnsKey={hiddenColumnsKey}
        hiddenRowsKey={hiddenRowsKey}
        onClose={onCloseContextMenu}
        rows={rows}
      />
    </div>
  );
});
