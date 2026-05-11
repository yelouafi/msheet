import { createGridFrameCellSourceProvider } from "./grid-frame-cell-source-provider";
import type {
  GridFrameCellsSource,
  GridFrameHeaderSource,
  GridFrameOverlaySource,
  GridFrameTableSource,
} from "./grid-frame-source";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { CellReadModel } from "./spreadsheet-ui-session";
import type { GridFrameSnapshotSourceSections } from "./spreadsheet-ui-renderer";

export interface CreateGridFrameSnapshotSectionsInput {
  cells: GridFrameCellsSource;
  headers: GridFrameHeaderSource;
  layout: GridLayoutMetrics;
  overlays: GridFrameOverlaySource;
  tables: GridFrameTableSource;
}

export function createGridFrameSnapshotSectionsFromAppSections({
  cells,
  headers,
  layout,
  overlays,
  tables,
}: CreateGridFrameSnapshotSectionsInput): GridFrameSnapshotSourceSections<CellReadModel> {
  return {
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
  };
}
