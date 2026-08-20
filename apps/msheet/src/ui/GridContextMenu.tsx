import {
  Fragment,
} from "react";
import { createPortal } from "react-dom";
import type {
  GridContextMenuCommandRegistry,
  GridContextMenuKind,
  GridContextMenuSection,
} from "./grid-context-menu-types";
import {
  GridContextMenuClearSection,
  GridContextMenuCellStructuralSection,
  GridContextMenuColumnStructuralSection,
  GridContextMenuColumnOutlineSection,
  GridContextMenuColumnVisibilitySection,
  GridContextMenuDataCleanupSection,
  GridContextMenuFilterSection,
  GridContextMenuFillSection,
  GridContextMenuHyperlinkSection,
  GridContextMenuPivotSection,
  GridContextMenuRowStructuralSection,
  GridContextMenuRowOutlineSection,
  GridContextMenuRowVisibilitySection,
} from "./grid-context-menu-sections";
import { GridContextMenuClipboardSection } from "./grid-context-menu-clipboard-section";
import { GridContextMenuSeparator } from "./grid-context-menu-primitives";
import { useUiStrings } from "./ui-i18n";
import {
  GRID_CONTEXT_MENU_MIN_WIDTH,
} from "./grid-context-menu-layout";
import { useGridContextMenuPosition } from "./use-grid-context-menu-position";
import { useGridContextMenuDismissal } from "./use-grid-context-menu-dismissal";
import {
  getGridContextMenuAriaLabelKey,
} from "./grid-context-menu-labels";
import type { GridContextMenuAnchorPoint } from "./spreadsheet-ui-renderer";
import {
  handleMenuKeyboardNavigation,
  MENU_SURFACE_CLASS,
} from "./menu-primitives";

interface GridContextMenuProps extends GridContextMenuCommandRegistry {
  kind: GridContextMenuKind;
  anchorPoint: GridContextMenuAnchorPoint;
  clipboardMode: "copy" | "cut" | null;
  sections: readonly GridContextMenuSection[];
  onClose: () => void;
  onOpenPasteSpecial: () => void;
  onOpenRemoveDuplicates: () => void;
  onOpenHyperlink: () => void;
}

export function GridContextMenu({
  kind,
  anchorPoint,
  clipboardMode,
  sections,
  onClose,
  onOpenPasteSpecial,
  onOpenRemoveDuplicates,
  onOpenHyperlink,
  dispatchCommand,
}: GridContextMenuProps) {
  const { t } = useUiStrings();
  const { rootPosition, rootRef } = useGridContextMenuPosition({
    anchorPoint,
  });
  const ariaLabel = t(getGridContextMenuAriaLabelKey(kind));

  useGridContextMenuDismissal({
    onClose,
    rootRef,
  });

  if (typeof document === "undefined") {
    return null;
  }

  const renderSection = (section: GridContextMenuSection) => {
    switch (section.kind) {
      case "clipboard":
        return (
          <GridContextMenuClipboardSection
            section={section}
            clipboardMode={clipboardMode}
            onClose={onClose}
            onOpenPasteSpecial={onOpenPasteSpecial}
            dispatchCommand={dispatchCommand}
          />
        );
      case "clear":
        return (
          <GridContextMenuClearSection
            section={section}
            onClose={onClose}
            dispatchCommand={dispatchCommand}
          />
        );
      case "hyperlink":
        return (
          <GridContextMenuHyperlinkSection
            section={section}
            onClose={onClose}
            onOpenHyperlink={onOpenHyperlink}
            dispatchCommand={dispatchCommand}
          />
        );
      case "dataCleanup":
        return (
          <GridContextMenuDataCleanupSection
            section={section}
            onClose={onClose}
            onOpenRemoveDuplicates={onOpenRemoveDuplicates}
            dispatchCommand={dispatchCommand}
          />
        );
      case "cellStructural":
        return (
          <GridContextMenuCellStructuralSection
            section={section}
            onClose={onClose}
            dispatchCommand={dispatchCommand}
          />
        );
      case "filter":
        return (
          <GridContextMenuFilterSection
            section={section}
            onClose={onClose}
            dispatchCommand={dispatchCommand}
          />
        );
      case "fill":
        return (
          <GridContextMenuFillSection
            section={section}
            onClose={onClose}
            dispatchCommand={dispatchCommand}
          />
        );
      case "pivot":
        return (
          <GridContextMenuPivotSection
            section={section}
            onClose={onClose}
            dispatchCommand={dispatchCommand}
          />
        );
      case "rowVisibility":
        return (
          <GridContextMenuRowVisibilitySection
            section={section}
            onClose={onClose}
            dispatchCommand={dispatchCommand}
          />
        );
      case "columnVisibility":
        return (
          <GridContextMenuColumnVisibilitySection
            section={section}
            onClose={onClose}
            dispatchCommand={dispatchCommand}
          />
        );
      case "rowOutline":
        return (
          <GridContextMenuRowOutlineSection
            section={section}
            onClose={onClose}
            dispatchCommand={dispatchCommand}
          />
        );
      case "columnOutline":
        return (
          <GridContextMenuColumnOutlineSection
            section={section}
            onClose={onClose}
            dispatchCommand={dispatchCommand}
          />
        );
      case "rowStructural":
        return (
          <GridContextMenuRowStructuralSection
            section={section}
            onClose={onClose}
            dispatchCommand={dispatchCommand}
          />
        );
      case "columnStructural":
        return (
          <GridContextMenuColumnStructuralSection
            section={section}
            onClose={onClose}
            dispatchCommand={dispatchCommand}
          />
        );
    }
  };

  return createPortal(
    <div
      ref={rootRef}
      data-testid="grid-context-menu"
      role="menu"
      aria-label={ariaLabel}
      onPointerDown={(event) => event.stopPropagation()}
      onMouseDown={(event) => event.stopPropagation()}
      onKeyDown={handleMenuKeyboardNavigation}
      className={`fixed z-[70] ${MENU_SURFACE_CLASS}`}
      style={{
        left: `${rootPosition.left}px`,
        minWidth: `${GRID_CONTEXT_MENU_MIN_WIDTH}px`,
        top: `${rootPosition.top}px`,
      }}
    >
      {sections.map((section, index) => (
        <Fragment key={section.kind}>
          {index > 0 ? <GridContextMenuSeparator /> : null}
          {renderSection(section)}
        </Fragment>
      ))}
    </div>,
    document.body,
  );
}
