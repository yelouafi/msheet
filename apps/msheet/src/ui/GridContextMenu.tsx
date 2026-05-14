import { Fragment } from "react";
import { createPortal } from "react-dom";
import type {
  GridContextMenuActions,
  GridContextMenuKind,
  GridContextMenuSection,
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
} from "./grid-context-menu-labels";

interface GridContextMenuProps extends GridContextMenuActions {
  x: number;
  y: number;
  kind: GridContextMenuKind;
  clipboardMode: "copy" | "cut" | null;
  sections: readonly GridContextMenuSection[];
  onClose: () => void;
}

export function GridContextMenu({
  x,
  y,
  kind,
  clipboardMode,
  sections,
  onClose,
  dispatchCommand,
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
            pasteSpecialRef={pasteSpecialRef}
            submenuRef={submenuRef}
            submenuOpen={submenuOpen}
            submenuPosition={submenuPosition}
            setSubmenuOpen={setSubmenuOpen}
            onClose={onClose}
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
      case "filter":
        return (
          <GridContextMenuFilterSection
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
      className="fixed z-[70] min-w-[256px] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
      style={{
        left: `${position.left}px`,
        top: `${position.top}px`,
        width: `${GRID_CONTEXT_MENU_WIDTH}px`,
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
