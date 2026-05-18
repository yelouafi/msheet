import {
  useCallback,
  useEffect,
  useId,
  useState,
  type KeyboardEvent as ReactKeyboardEvent,
} from "react";
import { DeleteIcon, SortAscendingIcon } from "./icons";
import {
  normalizeSpreadsheetTableStyleOptions,
  type SpreadsheetTable,
  type SpreadsheetTableRemoveDuplicatesResult,
  type SpreadsheetTableSortKey,
  type SpreadsheetTableSortResult,
} from "./spreadsheet-ui-session";
import { useUiStrings } from "./ui-i18n";
import { useGridFocusReturn } from "./use-grid-focus-return";
import type { ToolbarTableStoreBridge } from "./use-toolbar-actions-store-bridge";

interface ToolbarTableSectionProps {
  disabled: boolean;
  table: ToolbarTableStoreBridge;
}

export function ToolbarTableSection({ disabled, table }: ToolbarTableSectionProps) {
  const { t } = useUiStrings();
  const activeTable = table.activeTable;
  const [draftName, setDraftName] = useState(activeTable?.name ?? "");
  const [invalid, setInvalid] = useState(false);
  const [removeDuplicatesOpen, setRemoveDuplicatesOpen] = useState(false);
  const [sortOpen, setSortOpen] = useState(false);
  const returnFocusToGrid = useGridFocusReturn();

  const closeRemoveDuplicatesDialog = useCallback(() => {
    setRemoveDuplicatesOpen(false);
    returnFocusToGrid();
  }, [returnFocusToGrid]);

  const closeSortDialog = useCallback(() => {
    setSortOpen(false);
    returnFocusToGrid();
  }, [returnFocusToGrid]);

  useEffect(() => {
    setDraftName(activeTable?.name ?? "");
    setInvalid(false);
    setRemoveDuplicatesOpen(false);
    setSortOpen(false);
  }, [activeTable?.id, activeTable?.name]);

  if (!activeTable) return null;

  const commitRename = () => {
    const nextName = draftName.trim();
    if (nextName === activeTable.name) {
      setDraftName(activeTable.name);
      setInvalid(false);
      return;
    }

    const renamed = table.renameTable(activeTable.id, nextName);
    setInvalid(!renamed);
  };

  const resetDraft = () => {
    setDraftName(activeTable.name);
    setInvalid(false);
  };

  const handleKeyDown = (event: ReactKeyboardEvent<HTMLInputElement>) => {
    if (event.key === "Enter") {
      event.preventDefault();
      event.currentTarget.blur();
      returnFocusToGrid();
      return;
    }

    if (event.key === "Escape") {
      event.preventDefault();
      resetDraft();
      event.currentTarget.blur();
      returnFocusToGrid();
    }
  };

  const style = normalizeSpreadsheetTableStyleOptions(undefined, activeTable.style);
  const toggleStyle = (key: keyof typeof style, value: boolean) => {
    table.setTableStyleOptions(activeTable.id, { [key]: value });
  };
  const styleToggleClass =
    "flex h-[28px] items-center gap-2 whitespace-nowrap rounded px-1 text-[12px] text-gray-700 hover:bg-green-50";

  return (
    <form
      className="flex flex-col gap-2"
      onSubmit={(event) => {
        event.preventDefault();
        commitRename();
      }}
    >
      <label className="flex flex-col gap-1 text-[11px] font-semibold text-green-800">
        {t("toolbar.tableName")}
        <input
          aria-label={t("toolbar.tableName")}
          className={`h-[28px] w-full rounded-md border bg-white px-2 text-[12px] font-normal text-gray-800 outline-none focus:ring-2 ${
            invalid
              ? "border-red-400 focus:ring-red-500/20"
              : "border-gray-300 focus:border-green-700 focus:ring-green-700/20"
          } disabled:cursor-not-allowed disabled:bg-gray-100 disabled:text-gray-400`}
          data-testid="toolbar-table-name-input"
          disabled={disabled}
          title={invalid ? t("toolbar.invalidTableName") : t("toolbar.renameTable")}
          value={draftName}
          onBlur={commitRename}
          onChange={(event) => {
            setDraftName(event.target.value);
            setInvalid(false);
          }}
          onKeyDown={handleKeyDown}
        />
      </label>
      <div className="grid grid-cols-2 gap-x-3 gap-y-1" aria-label={t("toolbar.tableStyleOptions")}>
        <TableStyleCheckbox
          checked={style.showHeaderRow}
          disabled={disabled || !activeTable.hasHeaders}
          label={t("toolbar.tableHeaderRow")}
          className={styleToggleClass}
          onChange={(checked) => toggleStyle("showHeaderRow", checked)}
        />
        <TableStyleCheckbox
          checked={!!activeTable.showTotals}
          disabled={disabled}
          label={t("toolbar.tableTotalRow")}
          className={styleToggleClass}
          onChange={(checked) => table.setTableTotalRow(activeTable.id, checked)}
        />
        <TableStyleCheckbox
          checked={style.bandedRows}
          disabled={disabled}
          label={t("toolbar.tableBandedRows")}
          className={styleToggleClass}
          onChange={(checked) => toggleStyle("bandedRows", checked)}
        />
        <TableStyleCheckbox
          checked={style.bandedColumns}
          disabled={disabled}
          label={t("toolbar.tableBandedColumns")}
          className={styleToggleClass}
          onChange={(checked) => toggleStyle("bandedColumns", checked)}
        />
        <TableStyleCheckbox
          checked={style.firstColumn}
          disabled={disabled}
          label={t("toolbar.tableFirstColumn")}
          className={styleToggleClass}
          onChange={(checked) => toggleStyle("firstColumn", checked)}
        />
        <TableStyleCheckbox
          checked={style.lastColumn}
          disabled={disabled}
          label={t("toolbar.tableLastColumn")}
          className={styleToggleClass}
          onChange={(checked) => toggleStyle("lastColumn", checked)}
        />
        <TableStyleCheckbox
          checked={style.showFilterButtons}
          disabled={disabled || !style.showHeaderRow}
          label={t("toolbar.tableFilterButton")}
          className={`${styleToggleClass} col-span-2`}
          onChange={(checked) => toggleStyle("showFilterButtons", checked)}
        />
      </div>
      <button
        type="button"
        className="mt-1 flex h-[28px] w-full items-center justify-center gap-2 rounded-md border border-gray-200 px-2 text-[12px] font-medium text-gray-700 hover:bg-green-50 active:bg-green-100 disabled:cursor-not-allowed disabled:text-gray-400"
        title={t("toolbar.sortTable")}
        aria-label={t("toolbar.sortTable")}
        onClick={() => setSortOpen(true)}
        disabled={disabled}
      >
        <SortAscendingIcon />
        {t("toolbar.sortTable")}
      </button>
      <button
        type="button"
        className="mt-1 flex h-[28px] w-full items-center justify-center gap-2 rounded-md border border-gray-200 px-2 text-[12px] font-medium text-gray-700 hover:bg-green-50 active:bg-green-100 disabled:cursor-not-allowed disabled:text-gray-400"
        title={t("toolbar.removeDuplicates")}
        aria-label={t("toolbar.removeDuplicates")}
        onClick={() => setRemoveDuplicatesOpen(true)}
        disabled={disabled}
      >
        <DeleteIcon />
        {t("toolbar.removeDuplicates")}
      </button>
      <button
        type="button"
        className="mt-1 flex h-[28px] w-full items-center justify-center gap-2 rounded-md border border-red-200 px-2 text-[12px] font-medium text-red-600 hover:bg-red-50 active:bg-red-100 disabled:cursor-not-allowed disabled:border-gray-200 disabled:text-gray-400"
        title={t("toolbar.convertTableToRange")}
        aria-label={t("toolbar.convertTableToRange")}
        onClick={() => table.removeTable(activeTable.id)}
        disabled={disabled}
      >
        <DeleteIcon />
        {t("toolbar.convertTableToRange")}
      </button>
      {removeDuplicatesOpen ? (
        <RemoveDuplicatesDialog
          table={activeTable}
          onCancel={closeRemoveDuplicatesDialog}
          onSubmit={(columnIndexes) => {
            const result = table.removeTableDuplicates(activeTable.id, columnIndexes);
            if (result) {
              setRemoveDuplicatesOpen(false);
            }
            return result;
          }}
        />
      ) : null}
      {sortOpen ? (
        <SortTableDialog
          table={activeTable}
          onCancel={closeSortDialog}
          onSubmit={(sortKeys) => {
            table.sortTableByColumns(activeTable.id, sortKeys);
            setSortOpen(false);
          }}
        />
      ) : null}
    </form>
  );
}

interface SortLevel extends SpreadsheetTableSortKey {
  id: number;
}

interface SortTableDialogProps {
  table: SpreadsheetTable;
  onCancel: () => void;
  onSubmit: (sortKeys: readonly SpreadsheetTableSortKey[]) => SpreadsheetTableSortResult | null | void;
}

function getInitialSortLevels(table: SpreadsheetTable): SortLevel[] {
  const leftCol = Math.min(table.range.start.col, table.range.end.col);
  const sort = table.filter?.sort?.kind === "value" ? table.filter.sort : null;
  const columnIndex = sort
    ? Math.max(0, Math.min(table.columns.length - 1, sort.col - leftCol))
    : 0;
  return [{
    id: 1,
    columnIndex,
    order: sort?.order ?? "asc",
  }];
}

function SortTableDialog({
  table,
  onCancel,
  onSubmit,
}: SortTableDialogProps) {
  const { t } = useUiStrings();
  const titleId = useId();
  const [levels, setLevels] = useState<SortLevel[]>(() => getInitialSortLevels(table));
  const selectedColumns = new Set(levels.map((level) => level.columnIndex));
  const canAddLevel = levels.length < table.columns.length;

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      onCancel();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => document.removeEventListener("keydown", handleKeyDown);
  }, [onCancel]);

  const updateLevel = (id: number, patch: Partial<SpreadsheetTableSortKey>) => {
    setLevels((current) =>
      current.map((level) => level.id === id ? { ...level, ...patch } : level)
    );
  };

  const deleteLevel = (id: number) => {
    setLevels((current) => current.length <= 1
      ? current
      : current.filter((level) => level.id !== id));
  };

  const addLevel = () => {
    setLevels((current) => {
      const used = new Set(current.map((level) => level.columnIndex));
      const columnIndex = table.columns.findIndex((_, index) => !used.has(index));
      if (columnIndex < 0) return current;
      const nextId = Math.max(0, ...current.map((level) => level.id)) + 1;
      return [...current, { id: nextId, columnIndex, order: "asc" }];
    });
  };

  return (
    <div
      className="fixed inset-0 z-[60] flex items-center justify-center bg-black/20 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onCancel();
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
        className="w-full max-w-[560px] rounded-xl border border-gray-200 bg-white shadow-[0_18px_48px_rgba(15,23,42,0.22)]"
        data-testid="sort-table-dialog"
      >
        <div className="border-b border-gray-200 px-4 py-3">
          <h2 id={titleId} className="text-[17px] font-semibold text-gray-900">
            {t("toolbar.sortTable.title")}
          </h2>
        </div>

        <div className="px-4 py-4">
          <button
            type="button"
            className="mb-3 rounded bg-gray-100 px-3 py-1.5 text-[12px] font-medium text-gray-800 hover:bg-gray-200 disabled:cursor-not-allowed disabled:text-gray-400"
            disabled={!canAddLevel}
            onClick={addLevel}
          >
            {t("toolbar.sortTable.addLevel")}
          </button>

          <div className="grid gap-2">
            {levels.map((level, index) => {
              const availableColumns = table.columns
                .map((column, columnIndex) => ({ column, columnIndex }))
                .filter(({ columnIndex }) =>
                  columnIndex === level.columnIndex || !selectedColumns.has(columnIndex)
                );
              return (
                <div
                  key={level.id}
                  className="grid grid-cols-[72px_minmax(0,1fr)_120px_32px] items-center gap-2"
                >
                  <label
                    htmlFor={`sort-table-column-${level.id}`}
                    className="text-[12px] font-medium text-gray-700"
                  >
                    {index === 0 ? t("toolbar.sortTable.sortBy") : t("toolbar.sortTable.thenBy")}
                  </label>
                  <select
                    id={`sort-table-column-${level.id}`}
                    className="h-8 min-w-0 rounded-md border border-gray-300 bg-white px-2 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/20"
                    value={level.columnIndex}
                    onChange={(event) => updateLevel(level.id, {
                      columnIndex: Number.parseInt(event.target.value, 10),
                    })}
                  >
                    {availableColumns.map(({ column, columnIndex }) => (
                      <option key={column.id} value={columnIndex}>
                        {column.name}
                      </option>
                    ))}
                  </select>
                  <select
                    aria-label={t("toolbar.sortTable.order")}
                    className="h-8 rounded-md border border-gray-300 bg-white px-2 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/20"
                    value={level.order}
                    onChange={(event) => updateLevel(level.id, {
                      order: event.target.value === "desc" ? "desc" : "asc",
                    })}
                  >
                    <option value="asc">{t("toolbar.sortTable.ascending")}</option>
                    <option value="desc">{t("toolbar.sortTable.descending")}</option>
                  </select>
                  <button
                    type="button"
                    className="flex h-8 w-8 items-center justify-center rounded-md text-gray-500 hover:bg-red-50 hover:text-red-600 disabled:cursor-not-allowed disabled:text-gray-300"
                    title={t("toolbar.sortTable.deleteLevel")}
                    aria-label={t("toolbar.sortTable.deleteLevel")}
                    disabled={levels.length <= 1}
                    onClick={() => deleteLevel(level.id)}
                  >
                    <DeleteIcon />
                  </button>
                </div>
              );
            })}
          </div>
        </div>

        <div className="flex justify-end gap-2 px-4 pb-4">
          <button
            type="button"
            className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
            onClick={onCancel}
          >
            {t("toolbar.sortTable.cancel")}
          </button>
          <button
            type="button"
            className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800"
            onClick={() => onSubmit(levels.map(({ columnIndex, order }) => ({ columnIndex, order })))}
          >
            {t("toolbar.sortTable.ok")}
          </button>
        </div>
      </div>
    </div>
  );
}

interface RemoveDuplicatesDialogProps {
  table: SpreadsheetTable;
  onCancel: () => void;
  onSubmit: (columnIndexes: readonly number[]) => SpreadsheetTableRemoveDuplicatesResult | null;
}

function RemoveDuplicatesDialog({
  table,
  onCancel,
  onSubmit,
}: RemoveDuplicatesDialogProps) {
  const { t } = useUiStrings();
  const titleId = useId();
  const allColumnIndexes = table.columns.map((_, index) => index);
  const [selectedIndexes, setSelectedIndexes] = useState<number[]>(allColumnIndexes);
  const selectedSet = new Set(selectedIndexes);
  const okDisabled = selectedIndexes.length === 0;

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      onCancel();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => document.removeEventListener("keydown", handleKeyDown);
  }, [onCancel]);

  const toggleColumn = (index: number, checked: boolean) => {
    setSelectedIndexes((current) => {
      const next = checked
        ? [...current, index]
        : current.filter((candidate) => candidate !== index);
      return [...new Set(next)].sort((left, right) => left - right);
    });
  };

  return (
    <div
      className="fixed inset-0 z-[60] flex items-center justify-center bg-black/20 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onCancel();
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
        className="w-full max-w-[360px] rounded-xl border border-gray-200 bg-white shadow-[0_18px_48px_rgba(15,23,42,0.22)]"
        data-testid="remove-duplicates-dialog"
      >
        <div className="border-b border-gray-200 px-4 py-3">
          <h2 id={titleId} className="text-[17px] font-semibold text-gray-900">
            {t("toolbar.removeDuplicates.title")}
          </h2>
        </div>

        <div className="px-4 py-4">
          <div className="mb-2 flex items-center justify-between gap-2">
            <div className="text-[13px] font-semibold text-gray-900">
              {t("toolbar.removeDuplicates.columns")}
            </div>
            <div className="flex gap-1">
              <button
                type="button"
                className="rounded bg-gray-100 px-2 py-1 text-[12px] text-gray-700 hover:bg-gray-200"
                onClick={() => setSelectedIndexes(allColumnIndexes)}
              >
                {t("toolbar.removeDuplicates.selectAll")}
              </button>
              <button
                type="button"
                className="rounded bg-gray-100 px-2 py-1 text-[12px] text-gray-700 hover:bg-gray-200"
                onClick={() => setSelectedIndexes([])}
              >
                {t("toolbar.removeDuplicates.unselectAll")}
              </button>
            </div>
          </div>

          <div className="max-h-[180px] overflow-auto rounded-md border border-gray-200 p-2">
            <div className="grid gap-1">
              {table.columns.map((column, index) => {
                const checkboxId = `remove-duplicates-column-${column.id}`;
                return (
                  <label
                    key={column.id}
                    htmlFor={checkboxId}
                    className="flex h-7 items-center gap-2 text-[13px] text-gray-900"
                  >
                    <input
                      id={checkboxId}
                      type="checkbox"
                      className="h-3.5 w-3.5 accent-green-700"
                      checked={selectedSet.has(index)}
                      onChange={(event) => toggleColumn(index, event.target.checked)}
                    />
                    <span className="min-w-0 truncate">{column.name}</span>
                  </label>
                );
              })}
            </div>
          </div>
        </div>

        <div className="flex justify-end gap-2 px-4 pb-4">
          <button
            type="button"
            className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
            onClick={onCancel}
          >
            {t("toolbar.removeDuplicates.cancel")}
          </button>
          <button
            type="button"
            className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800 disabled:cursor-not-allowed disabled:bg-gray-300"
            disabled={okDisabled}
            onClick={() => onSubmit(selectedIndexes)}
          >
            {t("toolbar.removeDuplicates.ok")}
          </button>
        </div>
      </div>
    </div>
  );
}

interface TableStyleCheckboxProps {
  checked: boolean;
  className: string;
  disabled: boolean;
  label: string;
  onChange: (checked: boolean) => void;
}

function TableStyleCheckbox({
  checked,
  className,
  disabled,
  label,
  onChange,
}: TableStyleCheckboxProps) {
  return (
    <label className={className}>
      <input
        type="checkbox"
        className="h-3.5 w-3.5 accent-green-700 disabled:accent-gray-300"
        checked={checked}
        disabled={disabled}
        onChange={(event) => onChange(event.target.checked)}
      />
      {label}
    </label>
  );
}
