import {
  useEffect,
  useState,
  type KeyboardEvent as ReactKeyboardEvent,
} from "react";
import { DeleteIcon } from "./icons";
import { useUiStrings } from "./ui-i18n";
import type { SpreadsheetTableTotalFunction } from "./spreadsheet-ui-session";
import {
  TABLE_TOTAL_FUNCTION_LABEL_KEYS,
  TABLE_TOTAL_FUNCTION_OPTIONS,
} from "./table-total-functions";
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
  const activeColumn = activeTable?.columns[table.activeTableColumnIndex];
  const totalFunction = activeColumn?.total?.function ?? "none";

  useEffect(() => {
    setDraftName(activeTable?.name ?? "");
    setInvalid(false);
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
      <label className="flex h-[28px] items-center gap-2 whitespace-nowrap rounded px-1 text-[12px] text-gray-700 hover:bg-green-50">
        <input
          type="checkbox"
          className="h-3.5 w-3.5 accent-green-700"
          checked={!!activeTable.showTotals}
          disabled={disabled}
          onChange={(event) => {
            table.setTableTotalRow(activeTable.id, event.target.checked);
          }}
        />
        {t("toolbar.tableTotalRow")}
      </label>
      <label className="flex flex-col gap-1 text-[11px] font-semibold text-gray-600">
        {t("toolbar.tableTotalFunction")}
        <select
          aria-label={t("toolbar.tableTotalFunction")}
          className="h-[28px] w-full rounded-md border border-gray-300 bg-white px-2 text-[12px] font-normal text-gray-800 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/20 disabled:cursor-not-allowed disabled:bg-gray-100 disabled:text-gray-400"
          data-testid="toolbar-table-total-function"
          disabled={disabled || !activeTable.showTotals || !activeColumn}
          title={t("toolbar.tableTotalFunction")}
          value={totalFunction}
          onChange={(event) => {
            table.setTableColumnTotal(
              activeTable.id,
              table.activeTableColumnIndex,
              event.target.value as SpreadsheetTableTotalFunction,
            );
          }}
        >
          {TABLE_TOTAL_FUNCTION_OPTIONS.map((value) => (
            <option key={value} value={value}>
              {t(TABLE_TOTAL_FUNCTION_LABEL_KEYS[value])}
            </option>
          ))}
        </select>
      </label>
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
    </form>
  );
}
