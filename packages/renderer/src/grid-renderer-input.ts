import type {
  GridLayoutMetrics,
  GridWindow,
} from "@msheet/grid-layout";
import type { SpreadsheetTableTotalFunction } from "@msheet/core/types";
import type { SpreadsheetPivotTableGridOverlayReadModel } from "@msheet/session";
import type { BorderOverlayKeys } from "./border-overlay";
import type {
  GridFrameClipboardModel,
  GridFrameFillModel,
  GridFrameReferenceHighlightModel,
  GridFrameTableModel,
} from "./grid-frame-model";
import type {
  GridFrameFillPreview,
  GridFrameSnapshotSourceSections,
} from "./grid-frame-snapshot";
import type { GridCellEditorOverlaySource } from "./cell-editor-overlay-view-model";
import type {
  GridFilterHeaderMenuCommandModel,
  GridFilterHeaderModel,
  GridFilterHeaderMenuSource,
  GridFilterHeaderTarget,
} from "./filter-header-overlay-view-model";
import type { HeaderSelectionState } from "./header-canvas";
import {
  createCanvasCellSourceProvider,
  type CanvasCellSourceProviderTextClipInput,
  type CanvasCellSourceReadModel,
  type CanvasCellSourceReader,
} from "./sheet-canvas-cell-model";
import type {
  CanvasCell,
  CanvasCellTextClipRect,
} from "./sheet-canvas-types";
import type { TableResizePreview } from "./table-resize-overlay";
import type { GridTableTotalRowOverlayCommandModelFactory } from "./table-total-row-overlay-view-model";
import type { GridSheetObjectOverlaySource } from "./sheet-object-overlay-view-model";
import type { GridDataValidationDropdownOverlaySource } from "./data-validation-dropdown-overlay-view-model";
import type { GridCheckboxOverlaySource } from "./checkbox-overlay-view-model";
import type { GridOutlineControlsSource } from "./outline-controls-view-model";
import type {
  FreezePaneMetrics,
  GridRenderTransaction,
} from "./transaction";
import {
  NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL,
  type GridPageLayoutViewModel,
} from "./page-layout-view-model";

export interface GridRendererCellSource<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> {
  cacheScope: object;
  renderKey: string;
  reader: CanvasCellSourceReader<TReadModel, TReadContext>;
  scale?: number;
  resolveDisplayText: (model: TReadModel) => string;
  resolveTextAlign: (model: TReadModel) => CanvasCell["textAlign"];
  resolveTextClipRect: (
    input: CanvasCellSourceProviderTextClipInput<TReadModel, TReadContext>,
  ) => CanvasCellTextClipRect;
  resolveTextColorOverride: (model: TReadModel) => string | null;
}

export interface GridRendererInputCells<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> {
  cellSource: GridRendererCellSource<TReadModel, TReadContext>;
}

export type GridRendererInputHeaders = HeaderSelectionState;

export interface GridRendererInputOverlays {
  borderOverlayKeys: BorderOverlayKeys;
  clipboard: GridFrameClipboardModel;
  fill: GridFrameFillModel;
  referenceHighlights: GridFrameReferenceHighlightModel;
}

export type GridRendererInputTables = GridFrameTableModel;

export interface GridRendererInputFilterHeaderOverlay<
  TFilterTarget extends GridFilterHeaderTarget,
  TSort,
  TFilterMenu = unknown,
> {
  activeMenuSource?:
    | GridFilterHeaderMenuSource<TFilterTarget>
    | null;
  commands?: GridFilterHeaderMenuCommandModel;
  headers: readonly GridFilterHeaderModel<TFilterTarget, TSort>[];
  menu?: TFilterMenu | null;
}

export interface GridRendererInputTableTotalRowOverlay {
  createCommandModel?: GridTableTotalRowOverlayCommandModelFactory<
    SpreadsheetTableTotalFunction
  >;
}

export interface GridRendererInputSheetOverlays<
  TFilterTarget extends GridFilterHeaderTarget,
  TSort,
  TFilterMenu = unknown,
> {
  cellEditor?: GridCellEditorOverlaySource | null;
  checkboxes?: readonly GridCheckboxOverlaySource[];
  dataValidationDropdown?: GridDataValidationDropdownOverlaySource | null;
  filterHeader: GridRendererInputFilterHeaderOverlay<
    TFilterTarget,
    TSort,
    TFilterMenu
  >;
  outlineControls?: GridOutlineControlsSource;
  pivotTable?: SpreadsheetPivotTableGridOverlayReadModel | null;
  sheetObjects?: GridSheetObjectOverlaySource;
  tableTotalRow: GridRendererInputTableTotalRowOverlay;
}

export interface GridRendererInput<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
  TFilterMenu = unknown,
> {
  cells: GridRendererInputCells<TReadModel, TReadContext>;
  fillPreview?: GridFrameFillPreview | null;
  freeze: Pick<FreezePaneMetrics, "frozenRows" | "frozenColumns">;
  headers: GridRendererInputHeaders;
  layout: GridLayoutMetrics;
  overlays: GridRendererInputOverlays;
  pageLayout: GridPageLayoutViewModel;
  renderTransaction: GridRenderTransaction;
  showGridlines: boolean;
  sheetOverlays: GridRendererInputSheetOverlays<
    TFilterTarget,
    TSort,
    TFilterMenu
  >;
  tables: GridRendererInputTables;
  tableResizePreview?: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export interface GridRendererInputClipboardInput {
  activeSheetId: GridFrameClipboardModel["activeSheetId"];
  clipboard: GridFrameClipboardModel["clipboard"];
  clipboardMode: GridFrameClipboardModel["clipboardMode"];
  showClipboardOverlay: GridFrameClipboardModel["showClipboardOverlay"];
}

export interface CreateGridRendererInput<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
  TFilterMenu = unknown,
> {
  borderOverlayKeys: GridRendererInputOverlays["borderOverlayKeys"];
  cells: GridRendererInputCells<TReadModel, TReadContext>;
  clipboard: GridRendererInputClipboardInput;
  fill: GridFrameFillModel;
  fillPreview?: GridFrameFillPreview | null;
  freeze: GridRendererInput<
    TReadModel,
    TReadContext,
    TFilterTarget,
    TSort,
    TFilterMenu
  >["freeze"];
  gridWindow: Pick<
    GridRendererInput<
      TReadModel,
      TReadContext,
      TFilterTarget,
      TSort,
      TFilterMenu
    >,
    "renderTransaction" | "visibleWindow"
  >;
  headers: GridRendererInputHeaders;
  layout: GridLayoutMetrics;
  pageLayout?: GridPageLayoutViewModel;
  referenceHighlights: GridFrameReferenceHighlightModel;
  showGridlines?: boolean;
  sheetOverlays?: GridRendererInputSheetOverlays<
    TFilterTarget,
    TSort,
    TFilterMenu
  >;
  tables: GridRendererInputTables;
  tableResizePreview?: TableResizePreview | null;
}

export function createGridRendererInput<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
  TFilterMenu = unknown,
>({
  borderOverlayKeys,
  cells,
  clipboard,
  fill,
  fillPreview = null,
  freeze,
  gridWindow,
  headers,
  layout,
  pageLayout = NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL,
  referenceHighlights,
  showGridlines = true,
  sheetOverlays,
  tables,
  tableResizePreview = null,
}: CreateGridRendererInput<
  TReadModel,
  TReadContext,
  TFilterTarget,
  TSort,
  TFilterMenu
>): GridRendererInput<
  TReadModel,
  TReadContext,
  TFilterTarget,
  TSort,
  TFilterMenu
> {
  return {
    cells,
    fillPreview,
    freeze,
    headers,
    layout,
    overlays: {
      borderOverlayKeys,
      clipboard: {
        activeSheetId: clipboard.activeSheetId,
        clipboard: clipboard.clipboard
          ? {
              bounds: clipboard.clipboard.bounds,
              sourceSheetId: clipboard.clipboard.sourceSheetId,
            }
          : null,
        clipboardMode: clipboard.clipboardMode,
        showClipboardOverlay: clipboard.showClipboardOverlay,
      },
      fill,
      referenceHighlights,
    },
    pageLayout,
    renderTransaction: gridWindow.renderTransaction,
    showGridlines,
    sheetOverlays: sheetOverlays ?? {
      cellEditor: null,
      dataValidationDropdown: null,
      filterHeader: {
        activeMenuSource: null,
        headers: [],
        menu: null,
      },
      pivotTable: null,
      sheetObjects: {
        objects: [],
        selectedObjectId: null,
      },
      tableTotalRow: {},
    },
    tables,
    tableResizePreview,
    visibleWindow: gridWindow.visibleWindow,
  };
}

export function createGridFrameSnapshotSectionsFromRendererInput<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
>({
  cells,
  headers,
  layout,
  overlays,
  tables,
}: Pick<
  GridRendererInput<TReadModel, TReadContext>,
  "cells" | "headers" | "layout" | "overlays" | "tables"
>): GridFrameSnapshotSourceSections<TReadModel> {
  return {
    cells: {
      cellSourceProvider: createCanvasCellSourceProvider({
        layout,
        ...cells.cellSource,
      }),
    },
    headers: {
      headerSelection: headers,
    },
    overlays: {
      borderOverlayKeys: overlays.borderOverlayKeys,
      clipboardModel: overlays.clipboard,
      fillModel: overlays.fill,
      refHighlightModel: overlays.referenceHighlights,
    },
    tables: {
      tableModel: tables,
    },
  };
}
