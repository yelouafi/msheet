import type {
  Dispatch,
  ReactNode,
  RefObject,
  SetStateAction,
} from "react";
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

interface SubmenuPosition {
  left: number;
  top: number;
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

export function GridContextMenuSeparator() {
  return <div className="my-1 h-px bg-gray-200" />;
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

export function GridContextMenuClipboardSection({
  kind,
  canPasteSpecial,
  pasteSpecialRef,
  submenuRef,
  submenuOpen,
  submenuPosition,
  setSubmenuOpen,
  onClose,
  onCopy,
  onCut,
  onPaste,
  onPasteSpecial,
}: {
  kind: GridContextMenuKind;
  canPasteSpecial: boolean;
  pasteSpecialRef: RefObject<HTMLDivElement | null>;
  submenuRef: RefObject<HTMLDivElement | null>;
  submenuOpen: boolean;
  submenuPosition: SubmenuPosition;
  setSubmenuOpen: Dispatch<SetStateAction<boolean>>;
  onClose: () => void;
  onCopy: () => void;
  onCut: () => void;
  onPaste: () => void;
  onPasteSpecial: (mode: SpreadsheetPasteSpecialMode) => void;
}) {
  const { t } = useUiStrings();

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

  return (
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
      <GridContextMenuSeparator />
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
              width: "172px",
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
  );
}

export function GridContextMenuClearSection({
  onClose,
  onClearAll,
  onClearContent,
  onClearFormatting,
}: {
  onClose: () => void;
  onClearAll: () => void;
  onClearContent: () => void;
  onClearFormatting: () => void;
}) {
  const { t } = useUiStrings();

  return (
    <>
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
    </>
  );
}

export function GridContextMenuFilterSection({
  canClearFilter,
  canCreateFilter,
  canFilterByCellValue,
  onClose,
  onClearFilter,
  onCreateFilter,
  onFilterByCellValue,
}: {
  canClearFilter: boolean;
  canCreateFilter: boolean;
  canFilterByCellValue: boolean;
  onClose: () => void;
  onClearFilter: () => void;
  onCreateFilter: () => void;
  onFilterByCellValue: () => void;
}) {
  const { t } = useUiStrings();

  return (
    <>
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
  );
}

export function GridContextMenuRowVisibilitySection({
  canHideRows,
  canShowHiddenRows,
  onClose,
  onHideRows,
  onShowHiddenRows,
}: {
  canHideRows: boolean;
  canShowHiddenRows: boolean;
  onClose: () => void;
  onHideRows: () => void;
  onShowHiddenRows: () => void;
}) {
  const { t } = useUiStrings();

  return (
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
    </>
  );
}

export function GridContextMenuColumnVisibilitySection({
  canHideColumns,
  canShowHiddenColumns,
  onClose,
  onHideColumns,
  onShowHiddenColumns,
}: {
  canHideColumns: boolean;
  canShowHiddenColumns: boolean;
  onClose: () => void;
  onHideColumns: () => void;
  onShowHiddenColumns: () => void;
}) {
  const { t } = useUiStrings();

  return (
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
    </>
  );
}

export function GridContextMenuRowStructuralSection({
  canStructuralEdit,
  onClose,
  onDeleteRows,
  onInsertRowsAbove,
  onInsertRowsBelow,
}: {
  canStructuralEdit: boolean;
  onClose: () => void;
  onDeleteRows: () => void;
  onInsertRowsAbove: () => void;
  onInsertRowsBelow: () => void;
}) {
  const { t } = useUiStrings();

  return (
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
  );
}

export function GridContextMenuColumnStructuralSection({
  canStructuralEdit,
  onClose,
  onDeleteColumns,
  onInsertColumnsLeft,
  onInsertColumnsRight,
}: {
  canStructuralEdit: boolean;
  onClose: () => void;
  onDeleteColumns: () => void;
  onInsertColumnsLeft: () => void;
  onInsertColumnsRight: () => void;
}) {
  const { t } = useUiStrings();

  return (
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
  );
}
