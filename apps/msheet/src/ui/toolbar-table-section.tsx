import {
  useEffect,
  useId,
  useState,
  type KeyboardEvent as ReactKeyboardEvent,
} from "react";
import { DeleteIcon } from "./icons";
import {
  normalizeSpreadsheetTableStyleOptions,
  type SpreadsheetTable,
  type SpreadsheetTableRemoveDuplicatesResult,
} from "./spreadsheet-ui-session";
import { useUiStrings } from "./ui-i18n";
import type { ToolbarTableStoreBridge } from "./use-toolbar-table-store-bridge";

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

  useEffect(() => {
    setDraftName(activeTable?.name ?? "");
    setInvalid(false);
    setRemoveDuplicatesOpen(false);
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
      return;
    }

    if (event.key === "Escape") {
      event.preventDefault();
      resetDraft();
      event.currentTarget.blur();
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
          onCancel={() => setRemoveDuplicatesOpen(false)}
          onSubmit={(columnIndexes) => {
            const result = table.removeTableDuplicates(activeTable.id, columnIndexes);
            if (result) {
              setRemoveDuplicatesOpen(false);
            }
            return result;
          }}
        />
      ) : null}
    </form>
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
