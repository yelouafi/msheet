import {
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
  ShowIcon,
} from "./icons";
import {
  GridContextMenuButton,
  GridContextMenuSeparator,
} from "./grid-context-menu-primitives";
import { useUiStrings } from "./ui-i18n";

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
      <GridContextMenuButton
        icon={<ClearContentIcon />}
        testId="grid-context-menu-clear-content"
        onClick={() => {
          onClearContent();
          onClose();
        }}
      >
        {t("contextMenu.clearContent")}
      </GridContextMenuButton>
      <GridContextMenuButton
        icon={<ClearFormattingIcon />}
        testId="grid-context-menu-clear-formatting"
        onClick={() => {
          onClearFormatting();
          onClose();
        }}
      >
        {t("contextMenu.clearFormatting")}
      </GridContextMenuButton>
      <GridContextMenuButton
        icon={<ClearAllIcon />}
        testId="grid-context-menu-clear-all"
        onClick={() => {
          onClearAll();
          onClose();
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
        <GridContextMenuButton
          icon={<FilterIcon />}
          testId="grid-context-menu-create-filter"
          onClick={() => {
            onCreateFilter();
            onClose();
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
            onFilterByCellValue();
            onClose();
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
            onClearFilter();
            onClose();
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
        <GridContextMenuButton
          icon={<HideIcon />}
          testId="grid-context-menu-hide-rows"
          onClick={() => {
            onHideRows();
            onClose();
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
            onShowHiddenRows();
            onClose();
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
        <GridContextMenuButton
          icon={<HideIcon />}
          testId="grid-context-menu-hide-columns"
          onClick={() => {
            onHideColumns();
            onClose();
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
            onShowHiddenColumns();
            onClose();
          }}
        >
          {t("contextMenu.showHiddenColumns")}
        </GridContextMenuButton>
      ) : null}
    </>
  );
}

export function GridContextMenuRowStructuralSection({
  canEditTableRows,
  canStructuralEdit,
  onClose,
  onDeleteRows,
  onDeleteTableRows,
  onInsertRowsAbove,
  onInsertRowsBelow,
  onInsertTableRowsAbove,
  onInsertTableRowsBelow,
}: {
  canEditTableRows: boolean;
  canStructuralEdit: boolean;
  onClose: () => void;
  onDeleteRows: () => void;
  onDeleteTableRows: () => void;
  onInsertRowsAbove: () => void;
  onInsertRowsBelow: () => void;
  onInsertTableRowsAbove: () => void;
  onInsertTableRowsBelow: () => void;
}) {
  const { t } = useUiStrings();

  return (
    <>
      {canEditTableRows ? (
        <>
          <GridContextMenuButton
            icon={<RowInsertAboveIcon />}
            testId="grid-context-menu-insert-table-rows-above"
            onClick={() => {
              onInsertTableRowsAbove();
              onClose();
            }}
          >
            {t("contextMenu.insertTableRowsAbove")}
          </GridContextMenuButton>
          <GridContextMenuButton
            icon={<RowInsertBelowIcon />}
            testId="grid-context-menu-insert-table-rows-below"
            onClick={() => {
              onInsertTableRowsBelow();
              onClose();
            }}
          >
            {t("contextMenu.insertTableRowsBelow")}
          </GridContextMenuButton>
          <GridContextMenuButton
            icon={<RowDeleteIcon />}
            testId="grid-context-menu-delete-table-rows"
            onClick={() => {
              onDeleteTableRows();
              onClose();
            }}
          >
            {t("contextMenu.deleteTableRows")}
          </GridContextMenuButton>
          <GridContextMenuSeparator />
        </>
      ) : null}
      <GridContextMenuButton
        icon={<RowInsertAboveIcon />}
        testId="grid-context-menu-insert-rows-above"
        disabled={!canStructuralEdit}
        onClick={() => {
          onInsertRowsAbove();
          onClose();
        }}
      >
        {t("contextMenu.insertRowsAbove")}
      </GridContextMenuButton>
      <GridContextMenuButton
        icon={<RowInsertBelowIcon />}
        testId="grid-context-menu-insert-rows-below"
        disabled={!canStructuralEdit}
        onClick={() => {
          onInsertRowsBelow();
          onClose();
        }}
      >
        {t("contextMenu.insertRowsBelow")}
      </GridContextMenuButton>
      <GridContextMenuButton
        icon={<RowDeleteIcon />}
        testId="grid-context-menu-delete-rows"
        disabled={!canStructuralEdit}
        onClick={() => {
          onDeleteRows();
          onClose();
        }}
      >
        {t("contextMenu.deleteRows")}
      </GridContextMenuButton>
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
      <GridContextMenuButton
        icon={<ColumnInsertLeftIcon />}
        testId="grid-context-menu-insert-columns-left"
        disabled={!canStructuralEdit}
        onClick={() => {
          onInsertColumnsLeft();
          onClose();
        }}
      >
        {t("contextMenu.insertColumnsLeft")}
      </GridContextMenuButton>
      <GridContextMenuButton
        icon={<ColumnInsertRightIcon />}
        testId="grid-context-menu-insert-columns-right"
        disabled={!canStructuralEdit}
        onClick={() => {
          onInsertColumnsRight();
          onClose();
        }}
      >
        {t("contextMenu.insertColumnsRight")}
      </GridContextMenuButton>
      <GridContextMenuButton
        icon={<ColumnDeleteIcon />}
        testId="grid-context-menu-delete-columns"
        disabled={!canStructuralEdit}
        onClick={() => {
          onDeleteColumns();
          onClose();
        }}
      >
        {t("contextMenu.deleteColumns")}
      </GridContextMenuButton>
    </>
  );
}
