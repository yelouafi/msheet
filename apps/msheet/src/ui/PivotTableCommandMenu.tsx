import { useEffect } from "react";
import { createPortal } from "react-dom";
import type {
  SpreadsheetPivotTableCommand,
  SpreadsheetPivotTableRefreshPolicyReadModel,
} from "./spreadsheet-ui-session";
import {
  CopyIcon,
  DeleteIcon,
  MoveIcon,
  RefreshIcon,
  SourceIcon,
} from "./icons";
import { useUiStrings } from "./ui-i18n";

interface PivotTableCommandMenuProps {
  anchorRect: DOMRect;
  deleteCommand: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "deletePivotTable" }
  >;
  name: string;
  refreshCommand: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "refreshPivotTable" }
  >;
  refreshAllCommand: Extract<
    SpreadsheetPivotTableCommand,
    { kind: "refreshAllPivotTables" }
  >;
  refreshPolicy: SpreadsheetPivotTableRefreshPolicyReadModel;
  onClose(): void;
  onChangeSource(): void;
  onCommand(command: SpreadsheetPivotTableCommand): void;
  onDuplicate(): void;
  onMove(): void;
}

export function PivotTableCommandMenu({
  anchorRect,
  deleteCommand,
  name,
  refreshCommand,
  refreshAllCommand,
  refreshPolicy,
  onClose,
  onChangeSource,
  onCommand,
  onDuplicate,
  onMove,
}: PivotTableCommandMenuProps) {
  const { t } = useUiStrings();

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      onClose();
    };
    window.addEventListener("keydown", handleKeyDown);
    return () => window.removeEventListener("keydown", handleKeyDown);
  }, [onClose]);

  const menuWidth = 208;
  const left = Math.max(
    8,
    Math.min(anchorRect.right - menuWidth, window.innerWidth - menuWidth - 8),
  );
  const top = Math.max(
    8,
    Math.min(anchorRect.bottom + 4, window.innerHeight - 272),
  );

  return createPortal(
    <div
      className="fixed inset-0 z-40"
      onPointerDown={onClose}
    >
      <div
        role="menu"
        aria-label={t("pivotTable.commands")}
        data-testid="pivot-table-command-menu"
        style={{ left, top, width: menuWidth }}
        className="fixed z-50 overflow-hidden rounded-lg border border-gray-200 bg-white p-1 shadow-xl"
        onPointerDown={(event) => event.stopPropagation()}
      >
        <button
          type="button"
          role="menuitem"
          data-testid="pivot-table-refresh"
          className="flex h-8 w-full items-center gap-2 rounded-md px-2.5 text-left text-[12px] text-gray-700 hover:bg-gray-100"
          onClick={() => {
            onCommand(refreshCommand);
            onClose();
          }}
        >
          <RefreshIcon className="text-gray-500" />
          <span>{t("pivotTable.refresh")}</span>
        </button>
        <button
          type="button"
          role="menuitem"
          data-testid="pivot-table-refresh-all"
          className="flex h-8 w-full items-center gap-2 rounded-md px-2.5 text-left text-[12px] text-gray-700 hover:bg-gray-100"
          onClick={() => {
            onCommand(refreshAllCommand);
            onClose();
          }}
        >
          <RefreshIcon className="text-gray-500" />
          <span>{t("pivotTable.refreshAll")}</span>
        </button>
        <div className="my-1 border-t border-gray-100" />
        <button
          type="button"
          role="menuitemcheckbox"
          aria-checked={refreshPolicy.policy === "onSourceChange"}
          data-testid="pivot-table-auto-refresh"
          className="flex min-h-8 w-full items-center gap-2 rounded-md px-2.5 py-1.5 text-left text-[12px] text-gray-700 hover:bg-gray-100"
          onClick={() => {
            onCommand(
              refreshPolicy.policy === "onSourceChange"
                ? refreshPolicy.setManualCommand
                : refreshPolicy.setOnSourceChangeCommand,
            );
            onClose();
          }}
        >
          <span
            aria-hidden="true"
            className="flex h-4 w-4 shrink-0 items-center justify-center rounded border border-gray-300 text-[11px] text-blue-700"
          >
            {refreshPolicy.policy === "onSourceChange" ? "✓" : ""}
          </span>
          <span>{t("pivotTable.refreshAutomatically")}</span>
        </button>
        <div className="my-1 border-t border-gray-100" />
        <button
          type="button"
          role="menuitem"
          data-testid="pivot-table-change-source"
          className="flex h-8 w-full items-center gap-2 rounded-md px-2.5 text-left text-[12px] text-gray-700 hover:bg-gray-100"
          onClick={() => {
            onChangeSource();
            onClose();
          }}
        >
          <SourceIcon className="text-gray-500" />
          <span>{t("pivotTable.changeSource")}</span>
        </button>
        <button
          type="button"
          role="menuitem"
          data-testid="pivot-table-duplicate"
          className="flex h-8 w-full items-center gap-2 rounded-md px-2.5 text-left text-[12px] text-gray-700 hover:bg-gray-100"
          onClick={() => {
            onDuplicate();
            onClose();
          }}
        >
          <CopyIcon />
          <span>{t("pivotTable.duplicatePivotTable")}</span>
        </button>
        <button
          type="button"
          role="menuitem"
          data-testid="pivot-table-move"
          className="flex h-8 w-full items-center gap-2 rounded-md px-2.5 text-left text-[12px] text-gray-700 hover:bg-gray-100"
          onClick={() => {
            onMove();
            onClose();
          }}
        >
          <MoveIcon className="text-gray-500" />
          <span>{t("pivotTable.movePivotTable")}</span>
        </button>
        <button
          type="button"
          role="menuitem"
          data-testid="pivot-table-delete"
          className="flex h-8 w-full items-center gap-2 rounded-md px-2.5 text-left text-[12px] text-red-700 hover:bg-red-50"
          onClick={() => {
            if (window.confirm(t("pivotTable.deleteConfirm", { name }))) {
              onCommand(deleteCommand);
            }
            onClose();
          }}
        >
          <DeleteIcon />
          <span>{t("pivotTable.delete")}</span>
        </button>
      </div>
    </div>,
    document.body,
  );
}
