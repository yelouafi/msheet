import {
  useEffect,
  useState,
  type KeyboardEvent as ReactKeyboardEvent,
} from "react";
import { DeleteIcon } from "./icons";
import { ToolButton } from "./toolbar-primitives";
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
