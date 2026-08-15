import {
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import { ChevronDownIcon, TableCreateIcon } from "./icons";
import { ToolbarTableSection } from "./toolbar-table-section";
import { useDismissibleMenu } from "./toolbar-primitives";
import { useUiStrings } from "./ui-i18n";
import type { ToolbarTableModel } from "./use-toolbar-actions-model";

interface ToolbarTablePickerProps {
  disabled: boolean;
  onCreateTable: () => void;
  table: ToolbarTableModel;
}

export function ToolbarTablePicker({
  disabled,
  onCreateTable,
  table,
}: ToolbarTablePickerProps) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const panelId = useId();
  const canOpenOptions = !disabled && !!table.activeTable;
  useDismissibleMenu(open, rootRef, setOpen);

  useEffect(() => {
    if (canOpenOptions) return;
    setOpen(false);
  }, [canOpenOptions]);

  return (
    <div
      ref={rootRef}
      className={`relative flex rounded-md border bg-white ${
        table.activeTable ? "border-green-300" : "border-gray-300"
      }`}
      data-testid="toolbar-table-picker"
    >
      <button
        type="button"
        data-command-id="create-table"
        className={`flex h-[26px] min-w-[32px] items-center justify-center px-2 py-1 text-[13px] ${
          disabled
            ? "cursor-not-allowed text-gray-400"
            : table.activeTable
              ? "text-green-800 hover:bg-green-50 active:bg-green-100"
              : "text-gray-700 hover:bg-gray-100 active:bg-gray-200"
        }`}
        data-testid="toolbar-create-table"
        onClick={onCreateTable}
        title={t("toolbar.createTable")}
        aria-label={t("toolbar.createTable")}
        disabled={disabled}
      >
        <TableCreateIcon />
      </button>
      <button
        type="button"
        className={`flex h-[26px] items-center justify-center border-l px-2 py-1 text-[13px] ${
          table.activeTable ? "border-green-300" : "border-gray-300"
        } ${
          canOpenOptions
            ? "text-green-800 hover:bg-green-50 active:bg-green-100"
            : "cursor-not-allowed text-gray-400"
        }`}
        data-testid="toolbar-table-options"
        onClick={() => {
          if (!canOpenOptions) return;
          setOpen((value) => !value);
        }}
        title={t("contextMenu.tableOptions")}
        aria-label={t("contextMenu.tableOptions")}
        aria-haspopup="dialog"
        aria-expanded={open}
        aria-controls={panelId}
        disabled={!canOpenOptions}
      >
        <ChevronDownIcon />
      </button>
      {open && table.activeTable ? (
        <div
          id={panelId}
          role="dialog"
          aria-label={t("contextMenu.tableOptions")}
          className="absolute right-0 top-full z-40 mt-1 w-[360px] max-w-[calc(100vw-16px)] rounded-md border border-gray-300 bg-white p-2 shadow-lg"
          data-testid="toolbar-table-menu"
        >
          <ToolbarTableSection disabled={disabled} table={table} />
        </div>
      ) : null}
    </div>
  );
}
