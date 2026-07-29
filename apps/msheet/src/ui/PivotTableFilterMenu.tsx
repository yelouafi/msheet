import {
  useEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import { createPortal } from "react-dom";
import type {
  SpreadsheetPivotTableFieldCommand,
  SpreadsheetPivotTableFieldCommandErrorCode,
  SpreadsheetPivotTableFieldCommandResult,
  SpreadsheetPivotTableFilterReadModel,
} from "./spreadsheet-ui-session";
import { SearchIcon } from "./icons";
import { getPivotTableCommandErrorMessage } from "./pivot-table-error-message";
import { useUiStrings } from "./ui-i18n";

interface PivotTableFilterMenuProps {
  anchorRect: DOMRect;
  fieldLabel: string;
  filter: SpreadsheetPivotTableFilterReadModel;
  onClose(): void;
  onCommand(
    command: SpreadsheetPivotTableFieldCommand,
  ): SpreadsheetPivotTableFieldCommandResult;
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
  const searchRef = useRef<HTMLInputElement>(null);
  const selectAllRef = useRef<HTMLInputElement>(null);
  const normalizedSearch = search.trim().toLocaleLowerCase();
  const filteredMembers = useMemo(
    () => normalizedSearch
      ? filter.members.filter((member) => (
          (member.isBlank
            ? t("pivotTable.filterBlank")
            : member.label
          ).toLocaleLowerCase().includes(normalizedSearch)
        ))
      : filter.members,
    [filter.members, normalizedSearch, t],
  );
  const allVisibleSelected = filteredMembers.length > 0
    && filteredMembers.every((member) => selectedKeys.has(member.key));
  const someVisibleSelected = filteredMembers.some(
    (member) => selectedKeys.has(member.key),
  );
  const selectionChanged = !setsEqual(
    selectedKeys,
    new Set(filter.selectedMemberKeys),
  );
  const runCommand = (command: SpreadsheetPivotTableFieldCommand) => {
    const result = onCommand(command);
    if (result.ok) {
      onClose();
      return;
    }
    setErrorCode(result.code);
  };

  useEffect(() => {
    searchRef.current?.focus();
  }, []);

  useEffect(() => {
    if (!selectAllRef.current) return;
    selectAllRef.current.indeterminate =
      someVisibleSelected && !allVisibleSelected;
  }, [allVisibleSelected, someVisibleSelected]);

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
          <div className="relative">
            <span className="pointer-events-none absolute inset-y-0 left-2 flex items-center text-gray-400">
              <SearchIcon />
            </span>
            <input
              ref={searchRef}
              type="search"
              value={search}
              data-testid="pivot-table-filter-search"
              aria-label={t("pivotTable.filterSearch", { label: fieldLabel })}
              placeholder={t("pivotTable.filterSearchPlaceholder")}
              className="h-8 w-full rounded-md border border-gray-200 bg-white pl-7 pr-2 text-[12px] text-gray-800 outline-none focus:border-blue-400"
              onChange={(event) => setSearch(event.target.value)}
            />
          </div>

          <div className="rounded-md border border-gray-200 bg-white">
            <div className="max-h-[230px] overflow-y-auto px-1.5 py-1">
              <label className="flex cursor-pointer items-center gap-2 rounded px-1.5 py-1 text-[12px] font-medium text-gray-700 hover:bg-gray-50">
                <input
                  ref={selectAllRef}
                  type="checkbox"
                  checked={allVisibleSelected}
                  data-testid="pivot-table-filter-select-all"
                  className="h-3.5 w-3.5 rounded border-gray-300 accent-blue-600"
                  onChange={(event) => {
                    const checked = event.target.checked;
                    setSelectedKeys((current) => {
                      const next = new Set(current);
                      for (const member of filteredMembers) {
                        if (checked) next.add(member.key);
                        else next.delete(member.key);
                      }
                      return next;
                    });
                  }}
                />
                <span>{t("pivotTable.filterSelectAll")}</span>
              </label>

              {filteredMembers.length > 0 ? (
                filteredMembers.map((member, index) => {
                  const inputId = `pivot-table-filter-member-${index}`;
                  return (
                    <div
                      key={member.key}
                      data-testid={`pivot-table-filter-member-${index}`}
                      className="flex items-center gap-2 rounded px-1.5 py-1 hover:bg-gray-50"
                    >
                      <input
                        id={inputId}
                        type="checkbox"
                        checked={selectedKeys.has(member.key)}
                        className="h-3.5 w-3.5 rounded border-gray-300 accent-blue-600"
                        onChange={(event) => {
                          const checked = event.target.checked;
                          setSelectedKeys((current) => {
                            const next = new Set(current);
                            if (checked) next.add(member.key);
                            else next.delete(member.key);
                            return next;
                          });
                        }}
                      />
                      <label
                        htmlFor={inputId}
                        className="min-w-0 flex-1 cursor-pointer truncate text-[12px] text-gray-800"
                      >
                        {member.isBlank
                          ? t("pivotTable.filterBlank")
                          : member.label || t("pivotTable.filterEmptyString")}
                      </label>
                      <span className="shrink-0 text-[10px] text-gray-400">
                        {member.count}
                      </span>
                    </div>
                  );
                })
              ) : (
                <p className="px-2 py-6 text-center text-[12px] text-gray-400">
                  {t("pivotTable.filterNoMatches")}
                </p>
              )}
            </div>
          </div>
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

function setsEqual(
  left: ReadonlySet<string>,
  right: ReadonlySet<string>,
): boolean {
  return left.size === right.size
    && [...left].every((value) => right.has(value));
}
