import {
  useEffect,
  useState,
  type KeyboardEvent as ReactKeyboardEvent,
} from "react";
import { DeleteIcon } from "./icons";
import { ToolButton } from "./toolbar-primitives";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";
import type { SpreadsheetTableTotalFunction } from "./spreadsheet-ui-session";
import type { ToolbarTableStoreBridge } from "./use-toolbar-table-store-bridge";

const TABLE_TOTAL_FUNCTION_OPTIONS: SpreadsheetTableTotalFunction[] = [
  "none",
  "sum",
  "average",
  "count",
  "countNums",
  "min",
  "max",
  "stdDev",
  "var",
];

const TABLE_TOTAL_FUNCTION_LABEL_KEYS: Record<SpreadsheetTableTotalFunction, UiMessageKey> = {
  none: "toolbar.tableTotalFunction.none",
  sum: "toolbar.tableTotalFunction.sum",
  average: "toolbar.tableTotalFunction.average",
  count: "toolbar.tableTotalFunction.count",
  countNums: "toolbar.tableTotalFunction.countNums",
  min: "toolbar.tableTotalFunction.min",
  max: "toolbar.tableTotalFunction.max",
  stdDev: "toolbar.tableTotalFunction.stdDev",
  var: "toolbar.tableTotalFunction.var",
};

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
      className="flex items-center gap-1"
      onSubmit={(event) => {
        event.preventDefault();
        commitRename();
      }}
    >
      <span className="text-[11px] font-medium text-gray-500">
        {t("toolbar.tableLabel")}
      </span>
      <input
        aria-label={t("toolbar.tableName")}
        className={`h-[26px] w-[112px] rounded-md border bg-white px-2 text-[12px] text-gray-800 outline-none focus:ring-2 ${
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
      <label className="flex h-[26px] items-center gap-1 rounded px-1 text-[12px] text-gray-700 hover:bg-gray-100">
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
      <select
        aria-label={t("toolbar.tableTotalFunction")}
        className="h-[26px] rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-800 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/20 disabled:cursor-not-allowed disabled:bg-gray-100 disabled:text-gray-400"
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
      <ToolButton
        title={t("toolbar.convertTableToRange")}
        onClick={() => table.removeTable(activeTable.id)}
        disabled={disabled}
        className="text-red-600 hover:text-red-700"
      >
        <DeleteIcon />
      </ToolButton>
    </form>
  );
}
