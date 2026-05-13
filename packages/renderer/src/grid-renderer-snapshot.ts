import type { RectBounds } from "@msheet/core/bounds";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "@msheet/grid-layout";
import type {
  GridFrameFillPreview,
  GridFrameSnapshotSourceSections,
} from "./grid-frame-snapshot";
import type { TableResizePreview } from "./table-resize-overlay";
import type {
  FreezePaneMetrics,
  GridRenderTransaction,
} from "./transaction";

export interface GridRendererSnapshot<TReadModel extends { bounds: RectBounds }>
  extends GridFrameSnapshotSourceSections<TReadModel> {
  fillPreview?: GridFrameFillPreview | null;
  freeze: Pick<FreezePaneMetrics, "frozenRows" | "frozenColumns">;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  tableResizePreview?: TableResizePreview | null;
  visibleWindow: GridWindow;
}
