import { createPortal } from "react-dom";
import type {
  GridContextMenuActions,
  GridContextMenuKind,
} from "./grid-context-menu-types";
import {
  GridContextMenuClearSection,
  GridContextMenuColumnStructuralSection,
  GridContextMenuColumnVisibilitySection,
  GridContextMenuFilterSection,
  GridContextMenuRowStructuralSection,
  GridContextMenuRowVisibilitySection,
} from "./grid-context-menu-sections";
import { GridContextMenuClipboardSection } from "./grid-context-menu-clipboard-section";
import { GridContextMenuSeparator } from "./grid-context-menu-primitives";
import { useUiStrings } from "./ui-i18n";
import { GRID_CONTEXT_MENU_WIDTH } from "./grid-context-menu-layout";
import { useGridContextMenuPosition } from "./use-grid-context-menu-position";
import { useGridContextMenuDismissal } from "./use-grid-context-menu-dismissal";
import {
  getGridContextMenuAriaLabelKey,
  getGridContextMenuVisibility,
} from "./grid-context-menu-visibility";

interface GridContextMenuProps extends GridContextMenuActions {
  x: number;
  y: number;
  kind: GridContextMenuKind;
  canInsertClipboardCells: boolean;
  canPasteSpecial: boolean;
  canStructuralEdit: boolean;
  canEditTableRows: boolean;
  canEditTableColumns: boolean;
  canHideRows: boolean;
  canShowHiddenRows: boolean;
  canHideColumns: boolean;
  canShowHiddenColumns: boolean;
  canCreateFilter: boolean;
  canFilterByCellValue: boolean;
  canClearFilter: boolean;
  clipboardMode: "copy" | "cut" | null;
  onClose: () => void;
}

export function GridContextMenu({
  x,
  y,
  kind,
  canInsertClipboardCells,
  canPasteSpecial,
  canStructuralEdit,
  canEditTableRows,
  canEditTableColumns,
  canHideRows,
  canShowHiddenRows,
  canHideColumns,
  canShowHiddenColumns,
  canCreateFilter,
  canFilterByCellValue,
  canClearFilter,
  clipboardMode,
  onClose,
  onClearContent,
  onCreateFilter,
  onFilterByCellValue,
  onClearFilter,
  onCopy,
  onCut,
  onClearFormatting,
  onClearAll,
  onInsertClipboardCells,
  onPaste,
  onPasteSpecial,
  onHideRows,
  onShowHiddenRows,
  onInsertRowsAbove,
  onInsertRowsBelow,
  onDeleteRows,
  onInsertTableRowsAbove,
  onInsertTableRowsBelow,
  onDeleteTableRows,
  onInsertTableColumnsLeft,
  onInsertTableColumnsRight,
  onDeleteTableColumns,
  onHideColumns,
  onShowHiddenColumns,
  onInsertColumnsLeft,
  onInsertColumnsRight,
  onDeleteColumns,
}: GridContextMenuProps) {
  const { t } = useUiStrings();
  const {
    pasteSpecialRef,
    position,
    rootRef,
    setSubmenuOpen,
    submenuOpen,
    submenuPosition,
    submenuRef,
  } = useGridContextMenuPosition({ x, y });
  const visibility = getGridContextMenuVisibility({
    canClearFilter,
    canCreateFilter,
    canFilterByCellValue,
    canHideColumns,
    canHideRows,
    canShowHiddenColumns,
    canShowHiddenRows,
    kind,
  });
  const ariaLabel = t(getGridContextMenuAriaLabelKey(kind));

  useGridContextMenuDismissal({
    onClose,
    rootRef,
  });

  if (typeof document === "undefined") {
    return null;
  }

  return createPortal(
    <div
      ref={rootRef}
      data-testid="grid-context-menu"
      role="menu"
      aria-label={ariaLabel}
      onPointerDown={(event) => event.stopPropagation()}
      onMouseDown={(event) => event.stopPropagation()}
      className="fixed z-[70] min-w-[256px] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
      style={{
        left: `${position.left}px`,
        top: `${position.top}px`,
        width: `${GRID_CONTEXT_MENU_WIDTH}px`,
      }}
    >
      <GridContextMenuClipboardSection
        kind={kind}
        canInsertClipboardCells={canInsertClipboardCells}
        canPasteSpecial={canPasteSpecial}
        clipboardMode={clipboardMode}
        pasteSpecialRef={pasteSpecialRef}
        submenuRef={submenuRef}
        submenuOpen={submenuOpen}
        submenuPosition={submenuPosition}
        setSubmenuOpen={setSubmenuOpen}
        onClose={onClose}
        onCopy={onCopy}
        onCut={onCut}
        onInsertClipboardCells={onInsertClipboardCells}
        onPaste={onPaste}
        onPasteSpecial={onPasteSpecial}
      />
      <GridContextMenuSeparator />
      <GridContextMenuClearSection
        onClose={onClose}
        onClearAll={onClearAll}
        onClearContent={onClearContent}
        onClearFormatting={onClearFormatting}
      />
      {visibility.showFilterActions ? (
        <>
          <GridContextMenuSeparator />
          <GridContextMenuFilterSection
            canClearFilter={canClearFilter}
            canCreateFilter={canCreateFilter}
            canFilterByCellValue={canFilterByCellValue}
            onClose={onClose}
            onClearFilter={onClearFilter}
            onCreateFilter={onCreateFilter}
            onFilterByCellValue={onFilterByCellValue}
          />
        </>
      ) : null}
      {visibility.showRowVisibilityActions
      || visibility.showColumnVisibilityActions
      || visibility.showStructuralActions ? (
        <GridContextMenuSeparator />
      ) : null}
      {visibility.showRowVisibilityActions ? (
        <>
          <GridContextMenuRowVisibilitySection
            canHideRows={canHideRows}
            canShowHiddenRows={canShowHiddenRows}
            onClose={onClose}
            onHideRows={onHideRows}
            onShowHiddenRows={onShowHiddenRows}
          />
          {visibility.showStructuralActions ? (
            <GridContextMenuSeparator />
          ) : null}
        </>
      ) : null}
      {visibility.showColumnVisibilityActions ? (
        <>
          <GridContextMenuColumnVisibilitySection
            canHideColumns={canHideColumns}
            canShowHiddenColumns={canShowHiddenColumns}
            onClose={onClose}
            onHideColumns={onHideColumns}
            onShowHiddenColumns={onShowHiddenColumns}
          />
          {visibility.showStructuralActions ? (
            <GridContextMenuSeparator />
          ) : null}
        </>
      ) : null}
      {visibility.showRowActions ? (
        <GridContextMenuRowStructuralSection
          canStructuralEdit={canStructuralEdit}
          canEditTableRows={canEditTableRows}
          canEditTableColumns={canEditTableColumns}
          onClose={onClose}
          onDeleteRows={onDeleteRows}
          onDeleteTableRows={onDeleteTableRows}
          onDeleteTableColumns={onDeleteTableColumns}
          onInsertRowsAbove={onInsertRowsAbove}
          onInsertRowsBelow={onInsertRowsBelow}
          onInsertTableRowsAbove={onInsertTableRowsAbove}
          onInsertTableRowsBelow={onInsertTableRowsBelow}
          onInsertTableColumnsLeft={onInsertTableColumnsLeft}
          onInsertTableColumnsRight={onInsertTableColumnsRight}
        />
      ) : null}
      {visibility.showRowActions && visibility.showColumnActions ? (
        <GridContextMenuSeparator />
      ) : null}
      {visibility.showColumnActions ? (
        <GridContextMenuColumnStructuralSection
          canStructuralEdit={canStructuralEdit}
          canEditTableColumns={visibility.showRowActions ? false : canEditTableColumns}
          onClose={onClose}
          onDeleteColumns={onDeleteColumns}
          onDeleteTableColumns={onDeleteTableColumns}
          onInsertColumnsLeft={onInsertColumnsLeft}
          onInsertColumnsRight={onInsertColumnsRight}
          onInsertTableColumnsLeft={onInsertTableColumnsLeft}
          onInsertTableColumnsRight={onInsertTableColumnsRight}
        />
      ) : null}
    </div>,
    document.body,
  );
}
