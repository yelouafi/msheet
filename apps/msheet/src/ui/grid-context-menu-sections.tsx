import { useLayoutEffect, useRef, useState } from "react";
import {
  ChevronRightIcon,
  ClearAllIcon,
  ClearContentIcon,
  ClearFormattingIcon,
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
} from "./icons";
import {
  GridContextMenuButton,
  GridContextMenuIcon,
  GridContextMenuSeparator,
} from "./grid-context-menu-primitives";
import { useUiStrings } from "./ui-i18n";
import {
  getGridContextMenuSubmenuPosition,
  getInitialGridContextMenuSubmenuPosition,
} from "./grid-context-menu-layout";
import type {
  GridContextMenuCommand,
  GridContextMenuCommandDispatcher,
  GridContextMenuCommandModel,
} from "./grid-context-menu-types";

const TABLE_CONTEXT_MENU_SUBMENU_WIDTH = 244;

function runContextMenuCommand(
  dispatchCommand: GridContextMenuCommandDispatcher,
  command: GridContextMenuCommand,
  onClose: () => void,
) {
  dispatchCommand(command);
  onClose();
}

export function GridContextMenuClearSection({
  onClose,
  commands,
  dispatchCommand,
}: {
  onClose: () => void;
  commands: GridContextMenuCommandModel;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();

  return (
    <>
      <GridContextMenuButton
        icon={<ClearContentIcon />}
        testId="grid-context-menu-clear-content"
        onClick={() => {
          runContextMenuCommand(dispatchCommand, commands.clearContent, onClose);
        }}
      >
        {t("contextMenu.clearContent")}
      </GridContextMenuButton>
      <GridContextMenuButton
        icon={<ClearFormattingIcon />}
        testId="grid-context-menu-clear-formatting"
        onClick={() => {
          runContextMenuCommand(dispatchCommand, commands.clearFormatting, onClose);
        }}
      >
        {t("contextMenu.clearFormatting")}
      </GridContextMenuButton>
      <GridContextMenuButton
        icon={<ClearAllIcon />}
        testId="grid-context-menu-clear-all"
        onClick={() => {
          runContextMenuCommand(dispatchCommand, commands.clearAll, onClose);
        }}
      >
        {t("contextMenu.clearAll")}
      </GridContextMenuButton>
    </>
  );
}

export function GridContextMenuFilterSection({
  canClearFilter,
  canCreateFilter,
  canFilterByCellValue,
  onClose,
  commands,
  dispatchCommand,
}: {
  canClearFilter: boolean;
  canCreateFilter: boolean;
  canFilterByCellValue: boolean;
  onClose: () => void;
  commands: GridContextMenuCommandModel;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();

  return (
    <>
      {canCreateFilter ? (
        <GridContextMenuButton
          icon={<FilterIcon />}
          testId="grid-context-menu-create-filter"
          onClick={() => {
            runContextMenuCommand(dispatchCommand, commands.createFilter, onClose);
          }}
        >
          {t("contextMenu.createFilter")}
        </GridContextMenuButton>
      ) : null}
      {canFilterByCellValue ? (
        <GridContextMenuButton
          icon={<FilterIcon />}
          testId="grid-context-menu-filter-by-cell-value"
          onClick={() => {
            runContextMenuCommand(dispatchCommand, commands.filterByCellValue, onClose);
          }}
        >
          {t("contextMenu.filterByCellValue")}
        </GridContextMenuButton>
      ) : null}
      {canClearFilter ? (
        <GridContextMenuButton
          icon={<ClearFilterIcon />}
          testId="grid-context-menu-clear-filter"
          onClick={() => {
            runContextMenuCommand(dispatchCommand, commands.clearFilter, onClose);
          }}
        >
          {t("contextMenu.clearFilter")}
        </GridContextMenuButton>
      ) : null}
    </>
  );
}

export function GridContextMenuRowVisibilitySection({
  canHideRows,
  canShowHiddenRows,
  onClose,
  commands,
  dispatchCommand,
}: {
  canHideRows: boolean;
  canShowHiddenRows: boolean;
  onClose: () => void;
  commands: GridContextMenuCommandModel;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();

  return (
    <>
      {canHideRows ? (
        <GridContextMenuButton
          icon={<HideIcon />}
          testId="grid-context-menu-hide-rows"
          onClick={() => {
            runContextMenuCommand(dispatchCommand, commands.hideRows, onClose);
          }}
        >
          {t("contextMenu.hideRows")}
        </GridContextMenuButton>
      ) : null}
      {canShowHiddenRows ? (
        <GridContextMenuButton
          icon={<ShowIcon />}
          testId="grid-context-menu-show-hidden-rows"
          onClick={() => {
            runContextMenuCommand(dispatchCommand, commands.showHiddenRows, onClose);
          }}
        >
          {t("contextMenu.showHiddenRows")}
        </GridContextMenuButton>
      ) : null}
    </>
  );
}

export function GridContextMenuColumnVisibilitySection({
  canHideColumns,
  canShowHiddenColumns,
  onClose,
  commands,
  dispatchCommand,
}: {
  canHideColumns: boolean;
  canShowHiddenColumns: boolean;
  onClose: () => void;
  commands: GridContextMenuCommandModel;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();

  return (
    <>
      {canHideColumns ? (
        <GridContextMenuButton
          icon={<HideIcon />}
          testId="grid-context-menu-hide-columns"
          onClick={() => {
            runContextMenuCommand(dispatchCommand, commands.hideColumns, onClose);
          }}
        >
          {t("contextMenu.hideColumns")}
        </GridContextMenuButton>
      ) : null}
      {canShowHiddenColumns ? (
        <GridContextMenuButton
          icon={<ShowIcon />}
          testId="grid-context-menu-show-hidden-columns"
          onClick={() => {
            runContextMenuCommand(dispatchCommand, commands.showHiddenColumns, onClose);
          }}
        >
          {t("contextMenu.showHiddenColumns")}
        </GridContextMenuButton>
      ) : null}
    </>
  );
}

function GridContextMenuTableStructuralSubmenu({
  canEditTableColumns,
  canEditTableRows,
  onClose,
  commands,
  dispatchCommand,
}: {
  canEditTableColumns: boolean;
  canEditTableRows: boolean;
  onClose: () => void;
  commands: GridContextMenuCommandModel;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const tableTriggerRef = useRef<HTMLDivElement>(null);
  const tableSubmenuRef = useRef<HTMLDivElement>(null);
  const [tableSubmenuOpen, setTableSubmenuOpen] = useState(false);
  const [tableSubmenuPosition, setTableSubmenuPosition] = useState(
    getInitialGridContextMenuSubmenuPosition,
  );

  useLayoutEffect(() => {
    if (!tableSubmenuOpen || typeof window === "undefined") return;

    const trigger = tableTriggerRef.current;
    if (!trigger) return;

    setTableSubmenuPosition(getGridContextMenuSubmenuPosition({
      submenuHeight: tableSubmenuRef.current?.offsetHeight,
      submenuWidth: TABLE_CONTEXT_MENU_SUBMENU_WIDTH,
      triggerRect: trigger.getBoundingClientRect(),
      viewportHeight: window.innerHeight,
      viewportWidth: window.innerWidth,
    }));
  }, [tableSubmenuOpen]);

  if (!canEditTableRows && !canEditTableColumns) return null;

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
              top: `${tableSubmenuPosition.top}px`,
              width: `${TABLE_CONTEXT_MENU_SUBMENU_WIDTH}px`,
            }}
          >
            {canEditTableRows ? (
              <>
                <GridContextMenuButton
                  icon={<RowInsertAboveIcon />}
                  testId="grid-context-menu-insert-table-rows-above"
                  onClick={() => {
                    runContextMenuCommand(
                      dispatchCommand,
                      commands.insertTableRowsAbove,
                      onClose,
                    );
                  }}
                >
                  {t("contextMenu.insertRowsAbove")}
                </GridContextMenuButton>
                <GridContextMenuButton
                  icon={<RowInsertBelowIcon />}
                  testId="grid-context-menu-insert-table-rows-below"
                  onClick={() => {
                    runContextMenuCommand(
                      dispatchCommand,
                      commands.insertTableRowsBelow,
                      onClose,
                    );
                  }}
                >
                  {t("contextMenu.insertRowsBelow")}
                </GridContextMenuButton>
                <GridContextMenuButton
                  icon={<RowDeleteIcon />}
                  testId="grid-context-menu-delete-table-rows"
                  onClick={() => {
                    runContextMenuCommand(
                      dispatchCommand,
                      commands.deleteTableRows,
                      onClose,
                    );
                  }}
                >
                  {t("contextMenu.deleteRows")}
                </GridContextMenuButton>
              </>
            ) : null}
            {canEditTableRows && canEditTableColumns ? <GridContextMenuSeparator /> : null}
            {canEditTableColumns ? (
              <>
                <GridContextMenuButton
                  icon={<ColumnInsertLeftIcon />}
                  testId="grid-context-menu-insert-table-columns-left"
                  onClick={() => {
                    runContextMenuCommand(
                      dispatchCommand,
                      commands.insertTableColumnsLeft,
                      onClose,
                    );
                  }}
                >
                  {t("contextMenu.insertColumnsLeft")}
                </GridContextMenuButton>
                <GridContextMenuButton
                  icon={<ColumnInsertRightIcon />}
                  testId="grid-context-menu-insert-table-columns-right"
                  onClick={() => {
                    runContextMenuCommand(
                      dispatchCommand,
                      commands.insertTableColumnsRight,
                      onClose,
                    );
                  }}
                >
                  {t("contextMenu.insertColumnsRight")}
                </GridContextMenuButton>
                <GridContextMenuButton
                  icon={<ColumnDeleteIcon />}
                  testId="grid-context-menu-delete-table-columns"
                  onClick={() => {
                    runContextMenuCommand(
                      dispatchCommand,
                      commands.deleteTableColumns,
                      onClose,
                    );
                  }}
                >
                  {t("contextMenu.deleteColumns")}
                </GridContextMenuButton>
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
  canEditTableColumns,
  canEditTableRows,
  canStructuralEdit,
  onClose,
  commands,
  dispatchCommand,
}: {
  canEditTableColumns: boolean;
  canEditTableRows: boolean;
  canStructuralEdit: boolean;
  onClose: () => void;
  commands: GridContextMenuCommandModel;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();

  return (
    <>
      <GridContextMenuTableStructuralSubmenu
        canEditTableColumns={canEditTableColumns}
        canEditTableRows={canEditTableRows}
        onClose={onClose}
        commands={commands}
        dispatchCommand={dispatchCommand}
      />
      <GridContextMenuButton
        icon={<RowInsertAboveIcon />}
        testId="grid-context-menu-insert-rows-above"
        disabled={!canStructuralEdit}
        onClick={() => {
          runContextMenuCommand(dispatchCommand, commands.insertRowsAbove, onClose);
        }}
      >
        {t("contextMenu.insertRowsAbove")}
      </GridContextMenuButton>
      <GridContextMenuButton
        icon={<RowInsertBelowIcon />}
        testId="grid-context-menu-insert-rows-below"
        disabled={!canStructuralEdit}
        onClick={() => {
          runContextMenuCommand(dispatchCommand, commands.insertRowsBelow, onClose);
        }}
      >
        {t("contextMenu.insertRowsBelow")}
      </GridContextMenuButton>
      <GridContextMenuButton
        icon={<RowDeleteIcon />}
        testId="grid-context-menu-delete-rows"
        disabled={!canStructuralEdit}
        onClick={() => {
          runContextMenuCommand(dispatchCommand, commands.deleteRows, onClose);
        }}
      >
        {t("contextMenu.deleteRows")}
      </GridContextMenuButton>
    </>
  );
}

export function GridContextMenuColumnStructuralSection({
  canEditTableColumns,
  canStructuralEdit,
  onClose,
  commands,
  dispatchCommand,
}: {
  canEditTableColumns: boolean;
  canStructuralEdit: boolean;
  onClose: () => void;
  commands: GridContextMenuCommandModel;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();

  return (
    <>
      <GridContextMenuTableStructuralSubmenu
        canEditTableColumns={canEditTableColumns}
        canEditTableRows={false}
        onClose={onClose}
        commands={commands}
        dispatchCommand={dispatchCommand}
      />
      <GridContextMenuButton
        icon={<ColumnInsertLeftIcon />}
        testId="grid-context-menu-insert-columns-left"
        disabled={!canStructuralEdit}
        onClick={() => {
          runContextMenuCommand(dispatchCommand, commands.insertColumnsLeft, onClose);
        }}
      >
        {t("contextMenu.insertColumnsLeft")}
      </GridContextMenuButton>
      <GridContextMenuButton
        icon={<ColumnInsertRightIcon />}
        testId="grid-context-menu-insert-columns-right"
        disabled={!canStructuralEdit}
        onClick={() => {
          runContextMenuCommand(dispatchCommand, commands.insertColumnsRight, onClose);
        }}
      >
        {t("contextMenu.insertColumnsRight")}
      </GridContextMenuButton>
      <GridContextMenuButton
        icon={<ColumnDeleteIcon />}
        testId="grid-context-menu-delete-columns"
        disabled={!canStructuralEdit}
        onClick={() => {
          runContextMenuCommand(dispatchCommand, commands.deleteColumns, onClose);
        }}
      >
        {t("contextMenu.deleteColumns")}
      </GridContextMenuButton>
    </>
  );
}
