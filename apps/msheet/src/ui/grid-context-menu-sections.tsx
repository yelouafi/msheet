import {
  useRef,
  useState,
  type ReactNode,
} from "react";
import {
  ChevronRightIcon,
  ClearAllIcon,
  ClearContentIcon,
  ClearFormattingIcon,
  DeleteIcon,
  ColumnDeleteIcon,
  ColumnInsertLeftIcon,
  ColumnInsertRightIcon,
  ClearFilterIcon,
  FilterIcon,
  HideIcon,
  RowDeleteIcon,
  RowInsertAboveIcon,
  RowInsertBelowIcon,
  RangeSelectIcon,
  ShowIcon,
  TrimWhitespaceIcon,
} from "./icons";
import {
  GridContextMenuButton,
  GridContextMenuIcon,
  GridContextMenuSeparator,
} from "./grid-context-menu-primitives";
import {
  GRID_CONTEXT_MENU_TABLE_SUBMENU_MIN_WIDTH,
} from "./grid-context-menu-layout";
import { useUiStrings } from "./ui-i18n";
import { useGridContextMenuSubmenuPosition } from "./use-grid-context-menu-submenu-position";
import type {
  GridContextMenuCommand,
  GridContextMenuCommandItem,
  GridContextMenuCommandItemKind,
  GridContextMenuCommandDispatcher,
  GridContextMenuSection,
  GridContextMenuPivotSelectionItem,
  GridContextMenuRemoveDuplicatesItem,
  GridContextMenuTableStructuralItem,
} from "./grid-context-menu-types";
import { getSpreadsheetSemanticCommandId } from "./spreadsheet-command-ids";

function runContextMenuCommand(
  dispatchCommand: GridContextMenuCommandDispatcher,
  command: GridContextMenuCommand,
  onClose: () => void,
  restoreGridFocus = false,
) {
  if (!dispatchCommand(command)) return;
  onClose();
  if (restoreGridFocus) {
    queueMicrotask(() => requestAnimationFrame(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (grid instanceof HTMLElement) grid.focus();
    }));
  }
}

function getCommandItem(
  section: GridContextMenuSection,
  kind: GridContextMenuCommandItemKind,
): GridContextMenuCommandItem | null {
  return section.items.find((item): item is GridContextMenuCommandItem => item.kind === kind)
    ?? null;
}

function getTableStructuralItem(
  section: GridContextMenuSection,
): GridContextMenuTableStructuralItem | null {
  return section.items.find((item): item is GridContextMenuTableStructuralItem =>
    item.kind === "tableStructural"
  ) ?? null;
}

function getPivotSelectionItem(
  section: GridContextMenuSection,
): GridContextMenuPivotSelectionItem | null {
  return section.items.find((item): item is GridContextMenuPivotSelectionItem =>
    item.kind === "pivotSelection"
  ) ?? null;
}

function getRemoveDuplicatesItem(
  section: GridContextMenuSection,
): GridContextMenuRemoveDuplicatesItem | null {
  return section.items.find((item): item is GridContextMenuRemoveDuplicatesItem =>
    item.kind === "removeDuplicates"
  ) ?? null;
}

function GridContextMenuCommandButton({
  children,
  icon,
  item,
  onClose,
  restoreGridFocus = false,
  dispatchCommand,
  testId,
}: {
  children: ReactNode;
  icon: ReactNode;
  item: GridContextMenuCommandItem;
  onClose: () => void;
  restoreGridFocus?: boolean;
  dispatchCommand: GridContextMenuCommandDispatcher;
  testId: string;
}) {
  return (
    <GridContextMenuButton
      commandId={getSpreadsheetSemanticCommandId(item.command)}
      disabled={!item.enabled}
      icon={icon}
      testId={testId}
      onClick={() => {
        if (!item.enabled) return;
        runContextMenuCommand(dispatchCommand, item.command, onClose, restoreGridFocus);
      }}
    >
      {children}
    </GridContextMenuButton>
  );
}

export function GridContextMenuClearSection({
  onClose,
  section,
  dispatchCommand,
}: {
  onClose: () => void;
  section: GridContextMenuSection;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const clearContentItem = getCommandItem(section, "clearContent");
  const clearFormattingItem = getCommandItem(section, "clearFormatting");
  const clearAllItem = getCommandItem(section, "clearAll");

  return (
    <>
      {clearContentItem ? (
        <GridContextMenuCommandButton
          icon={<ClearContentIcon />}
          item={clearContentItem}
          testId="grid-context-menu-clear-content"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.clearContent")}
        </GridContextMenuCommandButton>
      ) : null}
      {clearFormattingItem ? (
        <GridContextMenuCommandButton
          icon={<ClearFormattingIcon />}
          item={clearFormattingItem}
          testId="grid-context-menu-clear-formatting"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.clearFormatting")}
        </GridContextMenuCommandButton>
      ) : null}
      {clearAllItem ? (
        <GridContextMenuCommandButton
          icon={<ClearAllIcon />}
          item={clearAllItem}
          testId="grid-context-menu-clear-all"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.clearAll")}
        </GridContextMenuCommandButton>
      ) : null}
    </>
  );
}

export function GridContextMenuHyperlinkSection({
  onClose,
  onOpenHyperlink,
  section,
  dispatchCommand,
}: {
  onClose: () => void;
  onOpenHyperlink: () => void;
  section: GridContextMenuSection;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const editItem = getCommandItem(section, "editHyperlink");
  const activateItem = getCommandItem(section, "activateHyperlink");
  const removeItem = getCommandItem(section, "removeHyperlink");
  const icon = <span aria-hidden className="text-[13px]">🔗</span>;

  return (
    <>
      {editItem ? (
        <GridContextMenuButton
          commandId={getSpreadsheetSemanticCommandId(editItem.command)}
          disabled={!editItem.enabled}
          icon={icon}
          testId="grid-context-menu-edit-hyperlink"
          onClick={() => {
            if (!editItem.enabled) return;
            onClose();
            onOpenHyperlink();
          }}
        >
          {t(activateItem ? "hyperlink.editTitle" : "hyperlink.insert")}
        </GridContextMenuButton>
      ) : null}
      {activateItem ? (
        <GridContextMenuCommandButton
          icon={icon}
          item={activateItem}
          testId="grid-context-menu-activate-hyperlink"
          onClose={onClose}
          restoreGridFocus
          dispatchCommand={dispatchCommand}
        >
          {t("hyperlink.open")}
        </GridContextMenuCommandButton>
      ) : null}
      {removeItem ? (
        <GridContextMenuCommandButton
          icon={icon}
          item={removeItem}
          testId="grid-context-menu-remove-hyperlink"
          onClose={onClose}
          restoreGridFocus
          dispatchCommand={dispatchCommand}
        >
          {t("hyperlink.remove")}
        </GridContextMenuCommandButton>
      ) : null}
    </>
  );
}

export function GridContextMenuDataCleanupSection({
  onClose,
  onOpenRemoveDuplicates,
  section,
  dispatchCommand,
}: {
  onClose: () => void;
  onOpenRemoveDuplicates: () => void;
  section: GridContextMenuSection;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const removeDuplicatesItem = getRemoveDuplicatesItem(section);
  const trimWhitespaceItem = getCommandItem(section, "trimWhitespace");
  if (!removeDuplicatesItem && !trimWhitespaceItem) return null;

  return (
    <>
      {removeDuplicatesItem ? (
        <GridContextMenuButton
          commandId="remove-duplicates"
          disabled={!removeDuplicatesItem.enabled}
          icon={<DeleteIcon />}
          testId="grid-context-menu-remove-duplicates"
          onClick={() => {
            if (!removeDuplicatesItem.enabled) return;
            onClose();
            onOpenRemoveDuplicates();
          }}
        >
          {t("toolbar.removeDuplicates")}
        </GridContextMenuButton>
      ) : null}
      {trimWhitespaceItem ? (
        <GridContextMenuCommandButton
          icon={<TrimWhitespaceIcon />}
          item={trimWhitespaceItem}
          testId="grid-context-menu-trim-whitespace"
          onClose={onClose}
          restoreGridFocus
          dispatchCommand={dispatchCommand}
        >
          {t("trimWhitespace.title")}
        </GridContextMenuCommandButton>
      ) : null}
    </>
  );
}

export function GridContextMenuFilterSection({
  onClose,
  section,
  dispatchCommand,
}: {
  onClose: () => void;
  section: GridContextMenuSection;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const createFilterItem = getCommandItem(section, "createFilter");
  const filterByCellValueItem = getCommandItem(section, "filterByCellValue");
  const clearFilterItem = getCommandItem(section, "clearFilter");

  return (
    <>
      {createFilterItem ? (
        <GridContextMenuCommandButton
          icon={<FilterIcon />}
          item={createFilterItem}
          testId="grid-context-menu-create-filter"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.createFilter")}
        </GridContextMenuCommandButton>
      ) : null}
      {filterByCellValueItem ? (
        <GridContextMenuCommandButton
          icon={<FilterIcon />}
          item={filterByCellValueItem}
          testId="grid-context-menu-filter-by-cell-value"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.filterByCellValue")}
        </GridContextMenuCommandButton>
      ) : null}
      {clearFilterItem ? (
        <GridContextMenuCommandButton
          icon={<ClearFilterIcon />}
          item={clearFilterItem}
          testId="grid-context-menu-clear-filter"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.clearFilter")}
        </GridContextMenuCommandButton>
      ) : null}
    </>
  );
}

export function GridContextMenuFillSection({
  onClose,
  section,
  dispatchCommand,
}: {
  onClose: () => void;
  section: GridContextMenuSection;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const items = [
    ["fillDown", "fill.down"],
    ["fillUp", "fill.up"],
    ["fillLeft", "fill.left"],
    ["fillRight", "fill.right"],
  ] as const;
  return (
    <>
      {items.map(([kind, label]) => {
        const item = getCommandItem(section, kind);
        return item ? (
          <GridContextMenuCommandButton
            key={kind}
            icon={<RangeSelectIcon />}
            item={item}
            testId={`grid-context-menu-${kind.replace(/[A-Z]/g, (letter) => `-${letter.toLowerCase()}`)}`}
            onClose={onClose}
            dispatchCommand={dispatchCommand}
          >
            {t(label)}
          </GridContextMenuCommandButton>
        ) : null;
      })}
    </>
  );
}

export function GridContextMenuCellStructuralSection({
  onClose,
  section,
  dispatchCommand,
}: {
  onClose: () => void;
  section: GridContextMenuSection;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const items = [
    ["insertCellsDown", "cellShift.insertDown"],
    ["insertCellsRight", "cellShift.insertRight"],
    ["deleteCellsUp", "cellShift.deleteUp"],
    ["deleteCellsLeft", "cellShift.deleteLeft"],
  ] as const;

  return (
    <>
      {items.map(([kind, label]) => {
        const item = getCommandItem(section, kind);
        return item ? (
          <GridContextMenuCommandButton
            key={kind}
            icon={<RangeSelectIcon />}
            item={item}
            testId={`grid-context-menu-${kind.replace(/[A-Z]/g, (letter) => `-${letter.toLowerCase()}`)}`}
            onClose={onClose}
            dispatchCommand={dispatchCommand}
          >
            {t(label)}
          </GridContextMenuCommandButton>
        ) : null;
      })}
    </>
  );
}

export function GridContextMenuPivotSection({
  onClose,
  section,
  dispatchCommand,
}: {
  onClose: () => void;
  section: GridContextMenuSection;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const selectionItem = getPivotSelectionItem(section);
  const showDetailsItem = getCommandItem(section, "showPivotTableDetails");
  const groupItem = getCommandItem(section, "groupPivotTableItems");
  const ungroupItem = getCommandItem(section, "ungroupPivotTableItems");

  return (
    <>
      {selectionItem ? (
        <GridContextMenuPivotSelectionSubmenu
          item={selectionItem}
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        />
      ) : null}
      {showDetailsItem ? (
        <GridContextMenuCommandButton
          icon={<RangeSelectIcon />}
          item={showDetailsItem}
          testId="grid-context-menu-show-pivot-details"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.showPivotDetails")}
        </GridContextMenuCommandButton>
      ) : null}
      {groupItem ? (
        <GridContextMenuCommandButton
          icon={<RangeSelectIcon />}
          item={groupItem}
          testId="grid-context-menu-group-pivot-items"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.groupPivotItems")}
        </GridContextMenuCommandButton>
      ) : null}
      {ungroupItem ? (
        <GridContextMenuCommandButton
          icon={<RangeSelectIcon />}
          item={ungroupItem}
          testId="grid-context-menu-ungroup-pivot-items"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.ungroupPivotItems")}
        </GridContextMenuCommandButton>
      ) : null}
    </>
  );
}

function GridContextMenuPivotSelectionSubmenu({
  item,
  onClose,
  dispatchCommand,
}: {
  item: GridContextMenuPivotSelectionItem;
  onClose: () => void;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const triggerRef = useRef<HTMLDivElement>(null);
  const submenuRef = useRef<HTMLDivElement>(null);
  const [open, setOpen] = useState(false);
  const position = useGridContextMenuSubmenuPosition({
    fallbackWidth: GRID_CONTEXT_MENU_TABLE_SUBMENU_MIN_WIDTH,
    open,
    submenuRef,
    triggerRef,
  });

  return (
    <div
      ref={triggerRef}
      className="relative"
      onMouseEnter={() => setOpen(true)}
      onFocusCapture={() => setOpen(true)}
      onBlurCapture={(event) => {
        if (event.currentTarget.contains(event.relatedTarget as Node | null)) return;
        setOpen(false);
      }}
    >
      <button
        type="button"
        data-testid="grid-context-menu-select-pivot-trigger"
        role="menuitem"
        aria-haspopup="true"
        aria-expanded={open}
        className={`flex w-full items-center justify-between rounded px-2 py-1.5 text-left text-[13px] ${
          open ? "bg-gray-100 text-gray-700" : "text-gray-700 hover:bg-gray-100"
        }`}
        onClick={() => setOpen(true)}
        onKeyDown={(event) => {
          if (event.key === "ArrowRight" || event.key === "Enter" || event.key === " ") {
            event.preventDefault();
            setOpen(true);
          }
          if (event.key === "ArrowLeft") {
            event.preventDefault();
            setOpen(false);
          }
        }}
      >
        <span className="flex min-w-0 flex-1 items-center gap-2">
          <GridContextMenuIcon><RangeSelectIcon /></GridContextMenuIcon>
          <span className="min-w-0 flex-1">{t("contextMenu.selectPivotTable")}</span>
        </span>
        <ChevronRightIcon className="text-gray-400" />
      </button>
      {open ? (
        <div
          ref={submenuRef}
          data-testid="grid-context-menu-select-pivot"
          role="menu"
          aria-label={t("contextMenu.selectPivotTableOptions")}
          className="absolute z-[71] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
          style={{
            left: `${position.left}px`,
            minWidth: `${GRID_CONTEXT_MENU_TABLE_SUBMENU_MIN_WIDTH}px`,
            top: `${position.top}px`,
          }}
        >
          {item.items.map((selectionCommand) => {
            const config = selectionCommand.kind === "selectPivotTableReport"
              ? {
                  label: t("contextMenu.selectEntirePivotTable"),
                  testId: "grid-context-menu-select-pivot-report",
                }
              : selectionCommand.kind === "selectPivotTableLabels"
                ? {
                    label: t("contextMenu.selectPivotTableLabels"),
                    testId: "grid-context-menu-select-pivot-labels",
                  }
                : {
                    label: t("contextMenu.selectPivotTableValues"),
                    testId: "grid-context-menu-select-pivot-values",
                  };
            return (
              <GridContextMenuCommandButton
                key={selectionCommand.kind}
                icon={<RangeSelectIcon />}
                item={selectionCommand}
                testId={config.testId}
                onClose={onClose}
                dispatchCommand={dispatchCommand}
              >
                {config.label}
              </GridContextMenuCommandButton>
            );
          })}
        </div>
      ) : null}
    </div>
  );
}

export function GridContextMenuRowVisibilitySection({
  onClose,
  section,
  dispatchCommand,
}: {
  onClose: () => void;
  section: GridContextMenuSection;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const hideRowsItem = getCommandItem(section, "hideRows");
  const showHiddenRowsItem = getCommandItem(section, "showHiddenRows");

  return (
    <>
      {hideRowsItem ? (
        <GridContextMenuCommandButton
          icon={<HideIcon />}
          item={hideRowsItem}
          testId="grid-context-menu-hide-rows"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.hideRows")}
        </GridContextMenuCommandButton>
      ) : null}
      {showHiddenRowsItem ? (
        <GridContextMenuCommandButton
          icon={<ShowIcon />}
          item={showHiddenRowsItem}
          testId="grid-context-menu-show-hidden-rows"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.showHiddenRows")}
        </GridContextMenuCommandButton>
      ) : null}
    </>
  );
}

export function GridContextMenuColumnVisibilitySection({
  onClose,
  section,
  dispatchCommand,
}: {
  onClose: () => void;
  section: GridContextMenuSection;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const hideColumnsItem = getCommandItem(section, "hideColumns");
  const showHiddenColumnsItem = getCommandItem(section, "showHiddenColumns");

  return (
    <>
      {hideColumnsItem ? (
        <GridContextMenuCommandButton
          icon={<HideIcon />}
          item={hideColumnsItem}
          testId="grid-context-menu-hide-columns"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.hideColumns")}
        </GridContextMenuCommandButton>
      ) : null}
      {showHiddenColumnsItem ? (
        <GridContextMenuCommandButton
          icon={<ShowIcon />}
          item={showHiddenColumnsItem}
          testId="grid-context-menu-show-hidden-columns"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.showHiddenColumns")}
        </GridContextMenuCommandButton>
      ) : null}
    </>
  );
}

export function GridContextMenuRowOutlineSection({
  onClose,
  section,
  dispatchCommand,
}: {
  onClose: () => void;
  section: GridContextMenuSection;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const groupItem = getCommandItem(section, "groupRows");
  const ungroupItem = getCommandItem(section, "ungroupRows");
  return (
    <>
      {groupItem ? (
        <GridContextMenuCommandButton
          icon={<RangeSelectIcon />}
          item={groupItem}
          testId="grid-context-menu-group-rows"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.groupRows")}
        </GridContextMenuCommandButton>
      ) : null}
      {ungroupItem ? (
        <GridContextMenuCommandButton
          icon={<ShowIcon />}
          item={ungroupItem}
          testId="grid-context-menu-ungroup-rows"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.ungroupRows")}
        </GridContextMenuCommandButton>
      ) : null}
    </>
  );
}

export function GridContextMenuColumnOutlineSection({
  onClose,
  section,
  dispatchCommand,
}: {
  onClose: () => void;
  section: GridContextMenuSection;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const groupItem = getCommandItem(section, "groupColumns");
  const ungroupItem = getCommandItem(section, "ungroupColumns");
  return (
    <>
      {groupItem ? (
        <GridContextMenuCommandButton
          icon={<RangeSelectIcon />}
          item={groupItem}
          testId="grid-context-menu-group-columns"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.groupColumns")}
        </GridContextMenuCommandButton>
      ) : null}
      {ungroupItem ? (
        <GridContextMenuCommandButton
          icon={<ShowIcon />}
          item={ungroupItem}
          testId="grid-context-menu-ungroup-columns"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.ungroupColumns")}
        </GridContextMenuCommandButton>
      ) : null}
    </>
  );
}

function GridContextMenuTableStructuralSubmenu({
  item,
  onClose,
  dispatchCommand,
}: {
  item: GridContextMenuTableStructuralItem;
  onClose: () => void;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const tableTriggerRef = useRef<HTMLDivElement>(null);
  const tableSubmenuRef = useRef<HTMLDivElement>(null);
  const [tableSubmenuOpen, setTableSubmenuOpen] = useState(false);
  const tableSubmenuPosition = useGridContextMenuSubmenuPosition({
    fallbackWidth: GRID_CONTEXT_MENU_TABLE_SUBMENU_MIN_WIDTH,
    open: tableSubmenuOpen,
    submenuRef: tableSubmenuRef,
    triggerRef: tableTriggerRef,
  });

  if (item.rowItems.length === 0 && item.columnItems.length === 0) return null;

  return (
    <>
      <div
        ref={tableTriggerRef}
        className="relative"
        onMouseEnter={() => setTableSubmenuOpen(true)}
        onFocusCapture={() => setTableSubmenuOpen(true)}
        onBlurCapture={(event) => {
          if (event.currentTarget.contains(event.relatedTarget as Node | null)) return;
          setTableSubmenuOpen(false);
        }}
      >
        <button
          type="button"
          data-testid="grid-context-menu-table-trigger"
          role="menuitem"
          aria-haspopup="true"
          aria-expanded={tableSubmenuOpen}
          className={`flex w-full items-center justify-between rounded px-2 py-1.5 text-left text-[13px] ${
            tableSubmenuOpen
              ? "bg-gray-100 text-gray-700"
              : "text-gray-700 hover:bg-gray-100"
          }`}
          onClick={() => setTableSubmenuOpen((open) => !open)}
          onKeyDown={(event) => {
            if (event.key === "ArrowRight" || event.key === "Enter" || event.key === " ") {
              event.preventDefault();
              setTableSubmenuOpen(true);
            }
            if (event.key === "ArrowLeft") {
              event.preventDefault();
              setTableSubmenuOpen(false);
            }
          }}
        >
          <span className="flex min-w-0 flex-1 items-center gap-2">
            <GridContextMenuIcon>
              <RangeSelectIcon />
            </GridContextMenuIcon>
            <span className="min-w-0 flex-1">{t("contextMenu.table")}</span>
          </span>
          <ChevronRightIcon className="text-gray-400" />
        </button>
        {tableSubmenuOpen ? (
          <div
            ref={tableSubmenuRef}
            data-testid="grid-context-menu-table"
            role="menu"
            aria-label={t("contextMenu.tableOptions")}
            className="absolute z-[71] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
            style={{
              left: `${tableSubmenuPosition.left}px`,
              minWidth: `${GRID_CONTEXT_MENU_TABLE_SUBMENU_MIN_WIDTH}px`,
              top: `${tableSubmenuPosition.top}px`,
            }}
          >
            {item.rowItems.length > 0 ? (
              <>
                {item.rowItems.map((rowItem) => {
                  switch (rowItem.kind) {
                    case "insertTableRowsAbove":
                      return (
                        <GridContextMenuCommandButton
                          key={rowItem.kind}
                          icon={<RowInsertAboveIcon />}
                          item={rowItem}
                          testId="grid-context-menu-insert-table-rows-above"
                          onClose={onClose}
                          dispatchCommand={dispatchCommand}
                        >
                          {t("contextMenu.insertRowsAbove")}
                        </GridContextMenuCommandButton>
                      );
                    case "insertTableRowsBelow":
                      return (
                        <GridContextMenuCommandButton
                          key={rowItem.kind}
                          icon={<RowInsertBelowIcon />}
                          item={rowItem}
                          testId="grid-context-menu-insert-table-rows-below"
                          onClose={onClose}
                          dispatchCommand={dispatchCommand}
                        >
                          {t("contextMenu.insertRowsBelow")}
                        </GridContextMenuCommandButton>
                      );
                    case "deleteTableRows":
                      return (
                        <GridContextMenuCommandButton
                          key={rowItem.kind}
                          icon={<RowDeleteIcon />}
                          item={rowItem}
                          testId="grid-context-menu-delete-table-rows"
                          onClose={onClose}
                          dispatchCommand={dispatchCommand}
                        >
                          {t("contextMenu.deleteRows")}
                        </GridContextMenuCommandButton>
                      );
                    default:
                      return null;
                  }
                })}
              </>
            ) : null}
            {item.rowItems.length > 0 && item.columnItems.length > 0 ? (
              <GridContextMenuSeparator />
            ) : null}
            {item.columnItems.length > 0 ? (
              <>
                {item.columnItems.map((columnItem) => {
                  switch (columnItem.kind) {
                    case "insertTableColumnsLeft":
                      return (
                        <GridContextMenuCommandButton
                          key={columnItem.kind}
                          icon={<ColumnInsertLeftIcon />}
                          item={columnItem}
                          testId="grid-context-menu-insert-table-columns-left"
                          onClose={onClose}
                          dispatchCommand={dispatchCommand}
                        >
                          {t("contextMenu.insertColumnsLeft")}
                        </GridContextMenuCommandButton>
                      );
                    case "insertTableColumnsRight":
                      return (
                        <GridContextMenuCommandButton
                          key={columnItem.kind}
                          icon={<ColumnInsertRightIcon />}
                          item={columnItem}
                          testId="grid-context-menu-insert-table-columns-right"
                          onClose={onClose}
                          dispatchCommand={dispatchCommand}
                        >
                          {t("contextMenu.insertColumnsRight")}
                        </GridContextMenuCommandButton>
                      );
                    case "deleteTableColumns":
                      return (
                        <GridContextMenuCommandButton
                          key={columnItem.kind}
                          icon={<ColumnDeleteIcon />}
                          item={columnItem}
                          testId="grid-context-menu-delete-table-columns"
                          onClose={onClose}
                          dispatchCommand={dispatchCommand}
                        >
                          {t("contextMenu.deleteColumns")}
                        </GridContextMenuCommandButton>
                      );
                    default:
                      return null;
                  }
                })}
              </>
            ) : null}
          </div>
        ) : null}
      </div>
      <GridContextMenuSeparator />
    </>
  );
}

export function GridContextMenuRowStructuralSection({
  onClose,
  section,
  dispatchCommand,
}: {
  onClose: () => void;
  section: GridContextMenuSection;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const tableItem = getTableStructuralItem(section);
  const insertRowsAboveItem = getCommandItem(section, "insertRowsAbove");
  const insertRowsBelowItem = getCommandItem(section, "insertRowsBelow");
  const deleteRowsItem = getCommandItem(section, "deleteRows");

  return (
    <>
      {tableItem ? (
        <GridContextMenuTableStructuralSubmenu
          item={tableItem}
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        />
      ) : null}
      {insertRowsAboveItem ? (
        <GridContextMenuCommandButton
          icon={<RowInsertAboveIcon />}
          item={insertRowsAboveItem}
          testId="grid-context-menu-insert-rows-above"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.insertRowsAbove")}
        </GridContextMenuCommandButton>
      ) : null}
      {insertRowsBelowItem ? (
        <GridContextMenuCommandButton
          icon={<RowInsertBelowIcon />}
          item={insertRowsBelowItem}
          testId="grid-context-menu-insert-rows-below"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.insertRowsBelow")}
        </GridContextMenuCommandButton>
      ) : null}
      {deleteRowsItem ? (
        <GridContextMenuCommandButton
          icon={<RowDeleteIcon />}
          item={deleteRowsItem}
          testId="grid-context-menu-delete-rows"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.deleteRows")}
        </GridContextMenuCommandButton>
      ) : null}
    </>
  );
}

export function GridContextMenuColumnStructuralSection({
  onClose,
  section,
  dispatchCommand,
}: {
  onClose: () => void;
  section: GridContextMenuSection;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const tableItem = getTableStructuralItem(section);
  const insertColumnsLeftItem = getCommandItem(section, "insertColumnsLeft");
  const insertColumnsRightItem = getCommandItem(section, "insertColumnsRight");
  const deleteColumnsItem = getCommandItem(section, "deleteColumns");

  return (
    <>
      {tableItem ? (
        <GridContextMenuTableStructuralSubmenu
          item={tableItem}
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        />
      ) : null}
      {insertColumnsLeftItem ? (
        <GridContextMenuCommandButton
          icon={<ColumnInsertLeftIcon />}
          item={insertColumnsLeftItem}
          testId="grid-context-menu-insert-columns-left"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.insertColumnsLeft")}
        </GridContextMenuCommandButton>
      ) : null}
      {insertColumnsRightItem ? (
        <GridContextMenuCommandButton
          icon={<ColumnInsertRightIcon />}
          item={insertColumnsRightItem}
          testId="grid-context-menu-insert-columns-right"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.insertColumnsRight")}
        </GridContextMenuCommandButton>
      ) : null}
      {deleteColumnsItem ? (
        <GridContextMenuCommandButton
          icon={<ColumnDeleteIcon />}
          item={deleteColumnsItem}
          testId="grid-context-menu-delete-columns"
          onClose={onClose}
          dispatchCommand={dispatchCommand}
        >
          {t("contextMenu.deleteColumns")}
        </GridContextMenuCommandButton>
      ) : null}
    </>
  );
}
