import { useEffect, useLayoutEffect, useRef, useState } from "react";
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

const MENU_WIDTH = 256;
const SUBMENU_WIDTH = 172;
const VIEWPORT_PADDING = 8;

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
  const rootRef = useRef<HTMLDivElement>(null);
  const pasteSpecialRef = useRef<HTMLDivElement>(null);
  const submenuRef = useRef<HTMLDivElement>(null);
  const [submenuOpen, setSubmenuOpen] = useState(false);
  const [position, setPosition] = useState({ left: x, top: y });
  const [submenuPosition, setSubmenuPosition] = useState({ left: MENU_WIDTH - 6, top: 0 });

  const showRowActions = kind !== "column";
  const showColumnActions = kind !== "row";
  const showStructuralActions = showRowActions || showColumnActions;
  const showRowVisibilityActions = kind === "row" && (canHideRows || canShowHiddenRows);
  const showColumnVisibilityActions = kind === "column" && (canHideColumns || canShowHiddenColumns);
  const showFilterActions = kind === "cell" && (canCreateFilter || canFilterByCellValue || canClearFilter);
  const ariaLabel =
    kind === "row"
      ? t("contextMenu.rowActions")
      : kind === "column"
        ? t("contextMenu.columnActions")
        : t("contextMenu.cellActions");

  useLayoutEffect(() => {
    if (typeof window === "undefined") return;
    const menuHeight = rootRef.current?.offsetHeight ?? 240;
    const left = Math.min(
      window.innerWidth - MENU_WIDTH - VIEWPORT_PADDING,
      Math.max(VIEWPORT_PADDING, x),
    );
    const top = Math.min(
      window.innerHeight - menuHeight - VIEWPORT_PADDING,
      Math.max(VIEWPORT_PADDING, y),
    );
    setPosition({ left, top });
  }, [x, y]);

  useLayoutEffect(() => {
    if (!submenuOpen || typeof window === "undefined") return;
    const trigger = pasteSpecialRef.current;
    if (!trigger) return;

    const triggerRect = trigger.getBoundingClientRect();
    const submenuHeight = submenuRef.current?.offsetHeight ?? 160;
    const openRight =
      triggerRect.right + SUBMENU_WIDTH <= window.innerWidth - VIEWPORT_PADDING;
    const viewportTop = Math.min(
      window.innerHeight - submenuHeight - VIEWPORT_PADDING,
      Math.max(VIEWPORT_PADDING, triggerRect.top - 4),
    );

    setSubmenuPosition({
      left: openRight ? triggerRect.width - 6 : -SUBMENU_WIDTH + 6,
      top: viewportTop - triggerRect.top,
    });
  }, [submenuOpen, position.left, position.top]);

  useEffect(() => {
    const handlePointerDown = (event: PointerEvent) => {
      if (rootRef.current?.contains(event.target as Node)) return;
      onClose();
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") onClose();
    };
    const handleWindowChange = () => onClose();

    document.addEventListener("pointerdown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    window.addEventListener("blur", handleWindowChange);
    window.addEventListener("resize", handleWindowChange);
    window.addEventListener("scroll", handleWindowChange, true);

    return () => {
      document.removeEventListener("pointerdown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
      window.removeEventListener("blur", handleWindowChange);
      window.removeEventListener("resize", handleWindowChange);
      window.removeEventListener("scroll", handleWindowChange, true);
    };
  }, [onClose]);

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
        width: `${MENU_WIDTH}px`,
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
      {showFilterActions ? (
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
      {showRowVisibilityActions || showColumnVisibilityActions || showStructuralActions ? (
        <GridContextMenuSeparator />
      ) : null}
      {showRowVisibilityActions ? (
        <>
          <GridContextMenuRowVisibilitySection
            canHideRows={canHideRows}
            canShowHiddenRows={canShowHiddenRows}
            onClose={onClose}
            onHideRows={onHideRows}
            onShowHiddenRows={onShowHiddenRows}
          />
          {showStructuralActions ? (
            <GridContextMenuSeparator />
          ) : null}
        </>
      ) : null}
      {showColumnVisibilityActions ? (
        <>
          <GridContextMenuColumnVisibilitySection
            canHideColumns={canHideColumns}
            canShowHiddenColumns={canShowHiddenColumns}
            onClose={onClose}
            onHideColumns={onHideColumns}
            onShowHiddenColumns={onShowHiddenColumns}
          />
          {showStructuralActions ? (
            <GridContextMenuSeparator />
          ) : null}
        </>
      ) : null}
      {showRowActions ? (
        <GridContextMenuRowStructuralSection
          canStructuralEdit={canStructuralEdit}
          onClose={onClose}
          onDeleteRows={onDeleteRows}
          onInsertRowsAbove={onInsertRowsAbove}
          onInsertRowsBelow={onInsertRowsBelow}
        />
      ) : null}
      {showRowActions && showColumnActions ? (
        <GridContextMenuSeparator />
      ) : null}
      {showColumnActions ? (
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
