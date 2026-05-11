import { gridRenderController } from "./grid-render-controller";
import { createGridFrameCellSourceProvider } from "./grid-frame-cell-source-provider";
import type {
  GridFrameCellsSource,
  GridFrameHeaderSource,
  GridFrameOverlaySource,
  GridFrameTableSource,
} from "./grid-frame-source";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { CellReadModel } from "./spreadsheet-ui-session";
import type { GridFrameSnapshotSource } from "./spreadsheet-ui-renderer";

export interface CreateGridFrameSnapshotSourceInput {
  cells: GridFrameCellsSource;
  headers: GridFrameHeaderSource;
  layout: GridLayoutMetrics;
  overlays: GridFrameOverlaySource;
  tables: GridFrameTableSource;
}

export function createGridFrameSnapshotSourceFromAppSections({
  cells,
  headers,
  layout,
  overlays,
  tables,
}: CreateGridFrameSnapshotSourceInput): GridFrameSnapshotSource<CellReadModel> {
  return gridRenderController.createFrameSnapshotSource({
    cells: {
      cellSourceProvider: createGridFrameCellSourceProvider(layout, cells),
    },
    headers: {
      headerSelection: headers.selection,
    },
    overlays: {
      borderOverlayKeys: overlays.borderKeys,
      clipboardModel: overlays.clipboard,
      fillModel: overlays.fill,
      refHighlightModel: overlays.referenceHighlights,
    },
    tables: {
      tableModel: tables.model,
    },
  });
}
