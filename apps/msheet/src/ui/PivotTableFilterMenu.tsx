import {
  useEffect,
  useMemo,
  useState,
} from "react";
import { createPortal } from "react-dom";
import type {
  SpreadsheetPivotTableFieldCommand,
  SpreadsheetPivotTableFieldCommandErrorCode,
  SpreadsheetPivotTableFieldCommandResult,
  SpreadsheetPivotTableFilterReadModel,
} from "./spreadsheet-ui-session";
import {
  FilterValueChecklist,
  filterValueChecklistOptions,
} from "./filter-value-checklist";
import { setsEqual } from "./filter-header-menu-utils";
import { getPivotTableCommandErrorMessage } from "./pivot-table-error-message";
import type { MaybePromise } from "./maybe-promise";
import { useUiStrings } from "./ui-i18n";

interface PivotTableFilterMenuProps {
  anchorRect: DOMRect;
  fieldLabel: string;
  filter: SpreadsheetPivotTableFilterReadModel;
  onClose(): void;
  onCommand(
    command: SpreadsheetPivotTableFieldCommand,
  ): MaybePromise<SpreadsheetPivotTableFieldCommandResult>;
}

export function PivotTableFilterMenu({
  anchorRect,
  fieldLabel,
  filter,
  onClose,
  onCommand,
}: PivotTableFilterMenuProps) {
  const { t } = useUiStrings();
  const [search, setSearch] = useState("");
  const [errorCode, setErrorCode] =
    useState<SpreadsheetPivotTableFieldCommandErrorCode | null>(null);
  const [selectedKeys, setSelectedKeys] = useState(
    () => new Set(filter.selectedMemberKeys),
  );
  const memberOptions = useMemo(
    () => filter.members.map((member) => ({
      key: member.key,
      label: member.isBlank
        ? t("pivotTable.filterBlank")
        : member.label || t("pivotTable.filterEmptyString"),
      count: member.count,
    })),
    [filter.members, t],
  );
  const filteredMembers = useMemo(
    () => filterValueChecklistOptions(memberOptions, search),
    [memberOptions, search],
  );
  const selectionChanged = !setsEqual(
    selectedKeys,
    new Set(filter.selectedMemberKeys),
  );
  const runCommand = async (command: SpreadsheetPivotTableFieldCommand) => {
    const result = await onCommand(command);
    if (result.ok) {
      onClose();
      return;
    }
    setErrorCode(result.code);
  };

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      onClose();
    };
    window.addEventListener("keydown", handleKeyDown);
    return () => window.removeEventListener("keydown", handleKeyDown);
  }, [onClose]);

  const menuWidth = 292;
  const menuHeight = 390;
  const left = Math.max(
    8,
    Math.min(anchorRect.left - menuWidth - 8, window.innerWidth - menuWidth - 8),
  );
  const top = Math.max(
    8,
    Math.min(anchorRect.top, window.innerHeight - menuHeight - 8),
  );

  const menu = (
    <div
      className="fixed inset-0 z-50"
      onPointerDown={onClose}
    >
      <div
        role="dialog"
        aria-label={t("pivotTable.filterTitle", { label: fieldLabel })}
        data-testid="pivot-table-filter-menu"
        style={{ left, top, width: menuWidth }}
        className="fixed overflow-hidden rounded-lg border border-gray-200 bg-white shadow-xl"
        onKeyDown={(event) => event.stopPropagation()}
        onPointerDown={(event) => event.stopPropagation()}
      >
        <div className="border-b border-gray-200 px-3 py-2.5">
          <h3 className="truncate text-[13px] font-semibold text-gray-900">
            {t("pivotTable.filterTitle", { label: fieldLabel })}
          </h3>
          <p className="mt-0.5 text-[10px] text-gray-500">
            {t("pivotTable.filterSelected", {
              selected: selectedKeys.size,
              total: filter.members.length,
            })}
          </p>
        </div>

        <div className="space-y-2 p-3">
          <FilterValueChecklist
            ariaLabel={t("pivotTable.filterSearch", { label: fieldLabel })}
            filteredOptions={filteredMembers}
            maxListHeight={230}
            noMatchesLabel={t("pivotTable.filterNoMatches")}
            search={search}
            searchPlaceholder={t("pivotTable.filterSearchPlaceholder")}
            selectAllLabel={t("pivotTable.filterSelectAll")}
            selectedKeys={selectedKeys}
            testIds={{
              search: "pivot-table-filter-search",
              selectAll: "pivot-table-filter-select-all",
              option: (index) => `pivot-table-filter-member-${index}`,
            }}
            onSearchChange={setSearch}
            onToggleAllVisible={(checked) => {
              setSelectedKeys((current) => {
                const next = new Set(current);
                for (const member of filteredMembers) {
                  if (checked) next.add(member.key);
                  else next.delete(member.key);
                }
                return next;
              });
            }}
            onToggleOption={(key, checked) => {
              setSelectedKeys((current) => {
                const next = new Set(current);
                if (checked) next.add(key);
                else next.delete(key);
                return next;
              });
            }}
          />
        </div>

        {errorCode ? (
          <p
            role="alert"
            className="mx-3 mb-2 rounded-md border border-red-200 bg-red-50 px-2.5 py-2 text-[11px] text-red-700"
          >
            {getPivotTableCommandErrorMessage(errorCode, t)}
          </p>
        ) : null}

        <div className="flex items-center justify-between border-t border-gray-200 px-3 py-2">
          <button
            type="button"
            className="rounded px-2 py-1 text-[11px] font-medium text-gray-600 hover:bg-gray-100"
            onClick={() => {
              runCommand(filter.clearCommand);
            }}
          >
            {t("pivotTable.filterClear")}
          </button>
          <div className="flex items-center gap-1.5">
            <button
              type="button"
              className="rounded px-2.5 py-1 text-[11px] text-gray-600 hover:bg-gray-100"
              onClick={onClose}
            >
              {t("pivotTable.filterCancel")}
            </button>
            <button
              type="button"
              disabled={selectedKeys.size === 0 || !selectionChanged}
              data-testid="pivot-table-filter-apply"
              className="rounded bg-blue-600 px-3 py-1 text-[11px] font-medium text-white hover:bg-blue-700 disabled:cursor-default disabled:bg-blue-200"
              onClick={() => {
                runCommand({
                  ...filter.applyCommand,
                  selectedMemberKeys: [...selectedKeys],
                });
              }}
            >
              {t("pivotTable.filterApply")}
            </button>
          </div>
        </div>
      </div>
    </div>
  );

  return createPortal(menu, document.body);
}
