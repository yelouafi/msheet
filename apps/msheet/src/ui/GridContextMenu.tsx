import { useEffect, useLayoutEffect, useRef, useState, type ReactNode } from "react";
import { createPortal } from "react-dom";
import {
  ChevronRightIcon,
  ClearAllIcon,
  ClearContentIcon,
  ClearFormattingIcon,
  ColumnDeleteIcon,
  ColumnInsertLeftIcon,
  ColumnInsertRightIcon,
  CopyIcon,
  CutIcon,
  ClearFilterIcon,
  FilterIcon,
  HideIcon,
  PasteColumnWidthsIcon,
  PasteFormatsIcon,
  PasteFormulasIcon,
  PasteIcon,
  PasteSpecialIcon,
  PasteValuesIcon,
  RowDeleteIcon,
  RowInsertAboveIcon,
  RowInsertBelowIcon,
  ShowIcon,
} from "./icons";
import type { GridContextMenuKind } from "./grid-context-menu-types";
import type { SpreadsheetPasteSpecialMode } from "./spreadsheet-ui-session";
import { useUiStrings } from "./ui-i18n";

const MENU_WIDTH = 256;
const SUBMENU_WIDTH = 172;
const VIEWPORT_PADDING = 8;

export interface GridContextMenuCommands {
  onClearContent: () => void;
  onClearFormatting: () => void;
  onClearAll: () => void;
  onCreateFilter: () => void;
  onFilterByCellValue: () => void;
  onClearFilter: () => void;
  onCopy: () => void;
  onCut: () => void;
  onPaste: () => void;
  onPasteSpecial: (mode: SpreadsheetPasteSpecialMode) => void;
  onHideRows: () => void;
  onShowHiddenRows: () => void;
  onInsertRowsAbove: () => void;
  onInsertRowsBelow: () => void;
  onDeleteRows: () => void;
  onHideColumns: () => void;
  onShowHiddenColumns: () => void;
  onInsertColumnsLeft: () => void;
  onInsertColumnsRight: () => void;
  onDeleteColumns: () => void;
}

interface GridContextMenuProps extends GridContextMenuCommands {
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

function getPasteSpecialModes(kind: GridContextMenuKind): readonly SpreadsheetPasteSpecialMode[] {
  return kind === "row"
    ? ["values", "formats", "formula"]
    : ["values", "formats", "formula", "column-width"];
}

function MenuIcon({
  children,
  disabled = false,
}: {
  children: ReactNode;
  disabled?: boolean;
}) {
  return (
    <span
      className={`flex h-5 w-5 shrink-0 items-center justify-center ${
        disabled ? "text-gray-400" : "text-gray-500"
      }`}
    >
      {children}
    </span>
  );
}

function MenuButton({
  children,
  icon,
  testId,
  disabled = false,
  onClick,
}: {
  children: ReactNode;
  icon: ReactNode;
  testId: string;
  disabled?: boolean;
  onClick: () => void;
}) {
  return (
    <button
      type="button"
      data-testid={testId}
      role="menuitem"
      disabled={disabled}
      className={`flex w-full items-center gap-2 whitespace-nowrap rounded px-2 py-1.5 text-left text-[13px] ${
        disabled
          ? "cursor-not-allowed text-gray-400"
          : "text-gray-700 hover:bg-gray-100"
      }`}
      onClick={onClick}
    >
      <MenuIcon disabled={disabled}>{icon}</MenuIcon>
      <span className="min-w-0 flex-1">{children}</span>
    </button>
  );
}

function getPasteSpecialIcon(mode: SpreadsheetPasteSpecialMode): ReactNode {
  switch (mode) {
    case "values":
      return <PasteValuesIcon />;
    case "formats":
      return <PasteFormatsIcon />;
    case "formula":
      return <PasteFormulasIcon />;
    case "column-width":
      return <PasteColumnWidthsIcon />;
  }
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

  const showPasteSpecialActions = true;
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

  const getPasteSpecialLabel = (mode: SpreadsheetPasteSpecialMode) => {
    switch (mode) {
      case "values":
        return t("toolbar.pasteSpecial.values");
      case "formats":
        return t("toolbar.pasteSpecial.formats");
      case "formula":
        return t("toolbar.pasteSpecial.formulas");
      case "column-width":
        return t("toolbar.pasteSpecial.columnWidths");
    }
  };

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
      <>
        <MenuButton
          icon={<CutIcon />}
          testId="grid-context-menu-cut"
          onClick={() => {
            onCut();
            onClose();
          }}
        >
          {t("toolbar.cut")}
        </MenuButton>
        <MenuButton
          icon={<CopyIcon />}
          testId="grid-context-menu-copy"
          onClick={() => {
            onCopy();
            onClose();
          }}
        >
          {t("toolbar.copy")}
        </MenuButton>
      </>
      <>
        <MenuButton
          icon={<PasteIcon />}
          testId="grid-context-menu-paste"
          onClick={() => {
            onPaste();
            onClose();
          }}
        >
          {t("toolbar.paste")}
        </MenuButton>
      </>
      {showPasteSpecialActions ? (
        <>
          <div className="my-1 h-px bg-gray-200" />
          <div
            ref={pasteSpecialRef}
            className="relative"
            onMouseEnter={() => {
              if (!canPasteSpecial) return;
              setSubmenuOpen(true);
            }}
            onMouseLeave={() => setSubmenuOpen(false)}
            onFocusCapture={() => {
              if (!canPasteSpecial) return;
              setSubmenuOpen(true);
            }}
            onBlurCapture={(event) => {
              if (event.currentTarget.contains(event.relatedTarget as Node | null)) return;
              setSubmenuOpen(false);
            }}
          >
            <button
              type="button"
              data-testid="grid-context-menu-paste-special-trigger"
              role="menuitem"
              aria-haspopup="true"
              aria-expanded={submenuOpen}
              disabled={!canPasteSpecial}
              className={`flex w-full items-center justify-between rounded px-2 py-1.5 text-left text-[13px] ${
                canPasteSpecial
                  ? submenuOpen
                    ? "bg-gray-100 text-gray-700"
                    : "text-gray-700 hover:bg-gray-100"
                  : "cursor-not-allowed text-gray-400"
              }`}
              onKeyDown={(event) => {
                if (!canPasteSpecial) return;
                if (event.key === "ArrowRight" || event.key === "Enter" || event.key === " ") {
                  event.preventDefault();
                  setSubmenuOpen(true);
                }
                if (event.key === "ArrowLeft") {
                  event.preventDefault();
                  setSubmenuOpen(false);
                }
              }}
            >
              <span className="flex min-w-0 flex-1 items-center gap-2">
                <MenuIcon disabled={!canPasteSpecial}>
                  <PasteSpecialIcon />
                </MenuIcon>
                <span className="min-w-0 flex-1">{t("toolbar.pasteSpecial")}</span>
              </span>
              <ChevronRightIcon className="text-gray-400" />
            </button>
            {submenuOpen && canPasteSpecial ? (
              <div
                ref={submenuRef}
                data-testid="grid-context-menu-paste-special"
                role="menu"
                aria-label={t("toolbar.pasteSpecialOptions")}
                className="absolute z-[71] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
                style={{
                  left: `${submenuPosition.left}px`,
                  top: `${submenuPosition.top}px`,
                  width: `${SUBMENU_WIDTH}px`,
                }}
              >
                {getPasteSpecialModes(kind).map((mode) => (
                  <MenuButton
                    key={mode}
                    icon={getPasteSpecialIcon(mode)}
                    testId={`grid-context-menu-paste-special-${mode}`}
                    onClick={() => {
                      onPasteSpecial(mode);
                      onClose();
                    }}
                  >
                    {getPasteSpecialLabel(mode)}
                  </MenuButton>
                ))}
              </div>
            ) : null}
          </div>
        </>
      ) : null}
      <div className="my-1 h-px bg-gray-200" />
      <MenuButton
        icon={<ClearContentIcon />}
        testId="grid-context-menu-clear-content"
        onClick={() => {
          onClearContent();
          onClose();
        }}
      >
        {t("contextMenu.clearContent")}
      </MenuButton>
      <MenuButton
        icon={<ClearFormattingIcon />}
        testId="grid-context-menu-clear-formatting"
        onClick={() => {
          onClearFormatting();
          onClose();
        }}
      >
        {t("contextMenu.clearFormatting")}
      </MenuButton>
      <MenuButton
        icon={<ClearAllIcon />}
        testId="grid-context-menu-clear-all"
        onClick={() => {
          onClearAll();
          onClose();
        }}
      >
        {t("contextMenu.clearAll")}
      </MenuButton>
      {showFilterActions ? (
        <>
          <div className="my-1 h-px bg-gray-200" />
          {canCreateFilter ? (
            <MenuButton
              icon={<FilterIcon />}
              testId="grid-context-menu-create-filter"
              onClick={() => {
                onCreateFilter();
                onClose();
              }}
            >
              {t("contextMenu.createFilter")}
            </MenuButton>
          ) : null}
          {canFilterByCellValue ? (
            <MenuButton
              icon={<FilterIcon />}
              testId="grid-context-menu-filter-by-cell-value"
              onClick={() => {
                onFilterByCellValue();
                onClose();
              }}
            >
              {t("contextMenu.filterByCellValue")}
            </MenuButton>
          ) : null}
          {canClearFilter ? (
            <MenuButton
              icon={<ClearFilterIcon />}
              testId="grid-context-menu-clear-filter"
              onClick={() => {
                onClearFilter();
                onClose();
              }}
            >
              {t("contextMenu.clearFilter")}
            </MenuButton>
          ) : null}
        </>
      ) : null}
      {showRowVisibilityActions || showColumnVisibilityActions || showStructuralActions ? (
        <div className="my-1 h-px bg-gray-200" />
      ) : null}
      {showRowVisibilityActions ? (
        <>
          {canHideRows ? (
            <MenuButton
              icon={<HideIcon />}
              testId="grid-context-menu-hide-rows"
              onClick={() => {
                onHideRows();
                onClose();
              }}
            >
              {t("contextMenu.hideRows")}
            </MenuButton>
          ) : null}
          {canShowHiddenRows ? (
            <MenuButton
              icon={<ShowIcon />}
              testId="grid-context-menu-show-hidden-rows"
              onClick={() => {
                onShowHiddenRows();
                onClose();
              }}
            >
              {t("contextMenu.showHiddenRows")}
            </MenuButton>
          ) : null}
          {showStructuralActions ? (
            <div className="my-1 h-px bg-gray-200" />
          ) : null}
        </>
      ) : null}
      {showColumnVisibilityActions ? (
        <>
          {canHideColumns ? (
            <MenuButton
              icon={<HideIcon />}
              testId="grid-context-menu-hide-columns"
              onClick={() => {
                onHideColumns();
                onClose();
              }}
            >
              {t("contextMenu.hideColumns")}
            </MenuButton>
          ) : null}
          {canShowHiddenColumns ? (
            <MenuButton
              icon={<ShowIcon />}
              testId="grid-context-menu-show-hidden-columns"
              onClick={() => {
                onShowHiddenColumns();
                onClose();
              }}
            >
              {t("contextMenu.showHiddenColumns")}
            </MenuButton>
          ) : null}
          {showStructuralActions ? (
            <div className="my-1 h-px bg-gray-200" />
          ) : null}
        </>
      ) : null}
      {showRowActions ? (
        <>
          <MenuButton
            icon={<RowInsertAboveIcon />}
            testId="grid-context-menu-insert-rows-above"
            disabled={!canStructuralEdit}
            onClick={() => {
              onInsertRowsAbove();
              onClose();
            }}
          >
            {t("contextMenu.insertRowsAbove")}
          </MenuButton>
          <MenuButton
            icon={<RowInsertBelowIcon />}
            testId="grid-context-menu-insert-rows-below"
            disabled={!canStructuralEdit}
            onClick={() => {
              onInsertRowsBelow();
              onClose();
            }}
          >
            {t("contextMenu.insertRowsBelow")}
          </MenuButton>
          <MenuButton
            icon={<RowDeleteIcon />}
            testId="grid-context-menu-delete-rows"
            disabled={!canStructuralEdit}
            onClick={() => {
              onDeleteRows();
              onClose();
            }}
          >
            {t("contextMenu.deleteRows")}
          </MenuButton>
        </>
      ) : null}
      {showRowActions && showColumnActions ? (
        <div className="my-1 h-px bg-gray-200" />
      ) : null}
      {showColumnActions ? (
        <>
          <MenuButton
            icon={<ColumnInsertLeftIcon />}
            testId="grid-context-menu-insert-columns-left"
            disabled={!canStructuralEdit}
            onClick={() => {
              onInsertColumnsLeft();
              onClose();
            }}
          >
            {t("contextMenu.insertColumnsLeft")}
          </MenuButton>
          <MenuButton
            icon={<ColumnInsertRightIcon />}
            testId="grid-context-menu-insert-columns-right"
            disabled={!canStructuralEdit}
            onClick={() => {
              onInsertColumnsRight();
              onClose();
            }}
          >
            {t("contextMenu.insertColumnsRight")}
          </MenuButton>
          <MenuButton
            icon={<ColumnDeleteIcon />}
            testId="grid-context-menu-delete-columns"
            disabled={!canStructuralEdit}
            onClick={() => {
              onDeleteColumns();
              onClose();
            }}
          >
            {t("contextMenu.deleteColumns")}
          </MenuButton>
        </>
      ) : null}
    </div>,
    document.body,
  );
}
