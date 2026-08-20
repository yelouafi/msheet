import { memo, useRef } from "react";
import { CellEditor } from "./CellEditor";
import { CheckboxOverlay } from "./CheckboxOverlay";
import { DataValidationDropdownOverlay } from "./DataValidationDropdownOverlay";
import { FilterHeaderOverlay } from "./FilterHeaderOverlay";
import { GridContextMenuLayer } from "./GridContextMenuLayer";
import { GridResizeOverlay } from "./GridResizeOverlay";
import { PivotTableGridOverlay } from "./PivotTableGridOverlay";
import { OutlineControlsOverlay } from "./OutlineControlsOverlay";
import { SheetObjectOverlay } from "./SheetObjectOverlay";
import { TableTotalRowOverlay } from "./TableTotalRowOverlay";
import type {
  GridContextMenuRuntimePayload,
} from "./grid-context-menu-types";
import {
  type GridInteractionLayerHostModel,
  type GridRuntimeRendererModel,
} from "./spreadsheet-ui-renderer";
import type {
  FilterHeaderMenuModel,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";

type GridInteractionLayerSheetOverlayModel = GridRuntimeRendererModel<
  WorksheetFilterTarget,
  WorksheetFilterSort,
  FilterHeaderMenuModel
>["sheetOverlayModel"];

interface GridInteractionLayerProps {
  contextMenu: GridContextMenuRuntimePayload | null;
  host: GridInteractionLayerHostModel;
  sheetOverlayModel: GridInteractionLayerSheetOverlayModel;
  onCloseContextMenu: () => void;
  onOpenPasteSpecial: () => void;
  onOpenRemoveDuplicates: () => void;
  onOpenHyperlink: () => void;
}

export const GridInteractionLayer = memo(function GridInteractionLayer({
  contextMenu,
  host,
  sheetOverlayModel,
  onCloseContextMenu,
  onOpenPasteSpecial,
  onOpenRemoveDuplicates,
  onOpenHyperlink,
}: GridInteractionLayerProps) {
  const overlayHostRef = useRef<HTMLDivElement | null>(null);

  return (
    <div
      ref={overlayHostRef}
      data-testid={host.testId}
      className={host.className}
      style={host.style}
    >
      <OutlineControlsOverlay model={sheetOverlayModel.outlineControls} />
      <FilterHeaderOverlay
        model={sheetOverlayModel.filterHeader}
        overlayHostRef={overlayHostRef}
      />
      <PivotTableGridOverlay
        model={sheetOverlayModel.pivotTable}
      />
      <TableTotalRowOverlay
        model={sheetOverlayModel.tableTotalRow}
        overlayHostRef={overlayHostRef}
      />
      <SheetObjectOverlay model={sheetOverlayModel.sheetObjects} />
      <GridResizeOverlay model={sheetOverlayModel.resizePreview} />
      <CellEditor model={sheetOverlayModel.cellEditor} />
      <CheckboxOverlay models={sheetOverlayModel.checkboxes} />
      <DataValidationDropdownOverlay
        model={sheetOverlayModel.dataValidationDropdown}
        overlayHostRef={overlayHostRef}
      />
      <GridContextMenuLayer
        contextMenu={contextMenu}
        onClose={onCloseContextMenu}
        onOpenPasteSpecial={onOpenPasteSpecial}
        onOpenRemoveDuplicates={onOpenRemoveDuplicates}
        onOpenHyperlink={onOpenHyperlink}
      />
    </div>
  );
});
