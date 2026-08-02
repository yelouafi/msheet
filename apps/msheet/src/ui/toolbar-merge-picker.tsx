import {
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import { ChevronDownIcon } from "./icons";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";
import { useDismissibleMenu } from "./toolbar-primitives";
import type { ToolbarMergeModel } from "./use-toolbar-actions-model";
import { getSpreadsheetSemanticCommandId } from "./spreadsheet-command-ids";

function MergeSplitIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true" className="shrink-0">
      <path
        d="M4.75 2.5H2.5v2.25M11.25 2.5h2.25v2.25M4.75 13.5H2.5v-2.25M11.25 13.5h2.25v-2.25"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.5"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
      <path
        d="M3.75 8h8.5M6 5.75 3.75 8 6 10.25M10 5.75 12.25 8 10 10.25"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.5"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  );
}

const MERGE_OPTION_LABEL_KEYS: Record<ToolbarMergeModel["options"][number]["mode"], UiMessageKey> = {
  all: "toolbar.merge.all",
  horizontal: "toolbar.merge.horizontal",
  vertical: "toolbar.merge.vertical",
};

const MERGE_PRIMARY_TITLE_KEYS: Record<ToolbarMergeModel["primary"]["state"], UiMessageKey> = {
  allUnavailable: "toolbar.merge.allUnavailable",
  editingUnavailable: "toolbar.merge.editingUnavailable",
  selectedCells: "toolbar.merge.selectedCells",
  singleRangeUnavailable: "toolbar.merge.singleRangeUnavailable",
  splitSelection: "toolbar.merge.splitSelection",
};

const MERGE_MENU_TITLE_KEYS: Record<ToolbarMergeModel["menu"]["state"], UiMessageKey> = {
  available: "toolbar.merge.options",
  editingUnavailable: "toolbar.merge.editingUnavailable",
  noOptions: "toolbar.merge.noOptions",
  singleRangeUnavailable: "toolbar.merge.optionsSingleRangeUnavailable",
};

interface MergePickerProps {
  merge: ToolbarMergeModel;
}

export function MergePicker({
  merge,
}: MergePickerProps) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const primaryTitle = t(MERGE_PRIMARY_TITLE_KEYS[merge.primary.state]);
  const menuTitle = t(MERGE_MENU_TITLE_KEYS[merge.menu.state]);
  useDismissibleMenu(open, rootRef, setOpen);

  useEffect(() => {
    if (merge.menu.enabled) return;
    setOpen(false);
  }, [merge.menu.enabled]);

  return (
    <div ref={rootRef} className="relative flex rounded-md border border-gray-300 bg-white">
      <button
        type="button"
        data-command-id={getSpreadsheetSemanticCommandId(merge.primary.command)}
        className={`px-2 py-1 text-[13px] min-w-[28px] h-[26px] flex items-center justify-center ${
          !merge.primary.enabled
            ? "text-gray-400 cursor-not-allowed"
            : merge.primary.active
              ? "bg-blue-100 text-blue-900 hover:bg-blue-200 active:bg-blue-300"
              : "text-gray-700 hover:bg-gray-100 active:bg-gray-200"
        }`}
        onClick={() => merge.dispatchCommand(merge.primary.command)}
        title={primaryTitle}
        aria-label={primaryTitle}
        disabled={!merge.primary.enabled}
      >
        <MergeSplitIcon />
      </button>
      <button
        type="button"
        className={`px-2 py-1 text-[13px] h-[26px] flex items-center justify-center border-l border-gray-300 ${
          merge.menu.enabled
            ? merge.primary.active
              ? "bg-blue-100 text-blue-900 hover:bg-blue-200 active:bg-blue-300"
              : "text-gray-700 hover:bg-gray-100 active:bg-gray-200"
            : "text-gray-400 cursor-not-allowed"
        }`}
        onClick={() => {
          if (!merge.menu.enabled) return;
          setOpen((value) => !value);
        }}
        title={menuTitle}
        aria-label={menuTitle}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
        disabled={!merge.menu.enabled}
      >
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.merge.options")}
          className="absolute left-0 top-full z-40 mt-1 w-[188px] rounded-md border border-gray-300 bg-white p-1 shadow-lg"
        >
          {merge.options.map((option) => {
            const label = t(MERGE_OPTION_LABEL_KEYS[option.mode]);
            return (
              <button
                key={option.mode}
                type="button"
                data-command-id={getSpreadsheetSemanticCommandId(option.command)}
                role="menuitem"
                aria-label={label}
                className={`flex w-full items-center rounded px-2 py-1.5 text-left text-[12px] ${
                  option.enabled
                    ? "text-gray-700 hover:bg-gray-100"
                    : "text-gray-400 cursor-not-allowed"
                }`}
                onClick={() => {
                  if (!option.enabled) return;
                  merge.dispatchCommand(option.command);
                  setOpen(false);
                }}
                disabled={!option.enabled}
              >
                {label}
              </button>
            );
          })}
        </div>
      ) : null}
    </div>
  );
}
