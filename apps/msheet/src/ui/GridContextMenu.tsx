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
  canPasteSpecial: boolean;
  canStructuralEdit: boolean;
  canHideRows: boolean;
  canShowHiddenRows: boolean;
  canHideColumns: boolean;
  canShowHiddenColumns: boolean;
  canCreateFilter: boolean;
  canFilterByCellValue: boolean;
  canClearFilter: boolean;
  onClose: () => void;
}

export function GridContextMenu({
  x,
  y,
  kind,
  canPasteSpecial,
  canStructuralEdit,
  canHideRows,
  canShowHiddenRows,
  canHideColumns,
  canShowHiddenColumns,
  canCreateFilter,
  canFilterByCellValue,
  canClearFilter,
  onClose,
  onClearContent,
  onCreateFilter,
  onFilterByCellValue,
  onClearFilter,
  onCopy,
  onCut,
  onClearFormatting,
  onClearAll,
  onPaste,
  onPasteSpecial,
  onHideRows,
  onShowHiddenRows,
  onInsertRowsAbove,
  onInsertRowsBelow,
  onDeleteRows,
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
        canPasteSpecial={canPasteSpecial}
        pasteSpecialRef={pasteSpecialRef}
        submenuRef={submenuRef}
        submenuOpen={submenuOpen}
        submenuPosition={submenuPosition}
        setSubmenuOpen={setSubmenuOpen}
        onClose={onClose}
        onCopy={onCopy}
        onCut={onCut}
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
          onClose={onClose}
          onDeleteRows={onDeleteRows}
          onInsertRowsAbove={onInsertRowsAbove}
          onInsertRowsBelow={onInsertRowsBelow}
        />
      ) : null}
      {visibility.showRowActions && visibility.showColumnActions ? (
        <GridContextMenuSeparator />
      ) : null}
      {visibility.showColumnActions ? (
        <GridContextMenuColumnStructuralSection
          canStructuralEdit={canStructuralEdit}
          onClose={onClose}
          onDeleteColumns={onDeleteColumns}
          onInsertColumnsLeft={onInsertColumnsLeft}
          onInsertColumnsRight={onInsertColumnsRight}
        />
      ) : null}
    </div>,
    document.body,
  );
}
