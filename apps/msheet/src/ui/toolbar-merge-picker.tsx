import {
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import type { MergeSelectionMode } from "./spreadsheet-ui-session";
import { ChevronDownIcon } from "./icons";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";
import { useDismissibleMenu } from "./toolbar-primitives";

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

const MERGE_OPTION_LABEL_KEYS: Record<MergeSelectionMode, UiMessageKey> = {
  all: "toolbar.merge.all",
  horizontal: "toolbar.merge.horizontal",
  vertical: "toolbar.merge.vertical",
};

interface MergePickerProps {
  hasMerge: boolean;
  hasSingleSelectionRange: boolean;
  canMergeAll: boolean;
  canMergeHorizontally: boolean;
  canMergeVertically: boolean;
  onMergeAll: () => void;
  onMergeHorizontally: () => void;
  onMergeVertically: () => void;
  onSplit: () => void;
}

export function MergePicker({
  hasMerge,
  hasSingleSelectionRange,
  canMergeAll,
  canMergeHorizontally,
  canMergeVertically,
  onMergeAll,
  onMergeHorizontally,
  onMergeVertically,
  onSplit,
}: MergePickerProps) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const canOpenMenu =
    hasSingleSelectionRange &&
    (canMergeAll || canMergeHorizontally || canMergeVertically);
  const primaryDisabled = hasMerge ? false : !canMergeAll;
  const primaryTitle = hasMerge
    ? t("toolbar.merge.splitSelection")
    : !hasSingleSelectionRange
      ? t("toolbar.merge.singleRangeUnavailable")
      : canMergeAll
        ? t("toolbar.merge.selectedCells")
        : t("toolbar.merge.allUnavailable");
  const menuTitle = !hasSingleSelectionRange
    ? t("toolbar.merge.optionsSingleRangeUnavailable")
    : canOpenMenu
      ? t("toolbar.merge.options")
      : t("toolbar.merge.noOptions");
  const options: Array<{
    mode: MergeSelectionMode;
    enabled: boolean;
    onSelect: () => void;
  }> = [
    { mode: "all", enabled: canMergeAll, onSelect: onMergeAll },
    { mode: "horizontal", enabled: canMergeHorizontally, onSelect: onMergeHorizontally },
    { mode: "vertical", enabled: canMergeVertically, onSelect: onMergeVertically },
  ];
  useDismissibleMenu(open, rootRef, setOpen);

  useEffect(() => {
    if (canOpenMenu) return;
    setOpen(false);
  }, [canOpenMenu]);

  return (
    <div ref={rootRef} className="relative flex rounded-md border border-gray-300 bg-white">
      <button
        type="button"
        className={`px-2 py-1 text-[13px] min-w-[28px] h-[26px] flex items-center justify-center ${
          primaryDisabled
            ? "text-gray-400 cursor-not-allowed"
            : hasMerge
              ? "bg-blue-100 text-blue-900 hover:bg-blue-200 active:bg-blue-300"
              : "text-gray-700 hover:bg-gray-100 active:bg-gray-200"
        }`}
        onClick={hasMerge ? onSplit : onMergeAll}
        title={primaryTitle}
        aria-label={primaryTitle}
        disabled={primaryDisabled}
      >
        <MergeSplitIcon />
      </button>
      <button
        type="button"
        className={`px-2 py-1 text-[13px] h-[26px] flex items-center justify-center border-l border-gray-300 ${
          canOpenMenu
            ? hasMerge
              ? "bg-blue-100 text-blue-900 hover:bg-blue-200 active:bg-blue-300"
              : "text-gray-700 hover:bg-gray-100 active:bg-gray-200"
            : "text-gray-400 cursor-not-allowed"
        }`}
        onClick={() => {
          if (!canOpenMenu) return;
          setOpen((value) => !value);
        }}
        title={menuTitle}
        aria-label={menuTitle}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
        disabled={!canOpenMenu}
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
          {options.map((option) => {
            const label = t(MERGE_OPTION_LABEL_KEYS[option.mode]);
            return (
              <button
                key={option.mode}
                type="button"
                role="menuitem"
                aria-label={label}
                className={`flex w-full items-center rounded px-2 py-1.5 text-left text-[12px] ${
                  option.enabled
                    ? "text-gray-700 hover:bg-gray-100"
                    : "text-gray-400 cursor-not-allowed"
                }`}
                onClick={() => {
                  if (!option.enabled) return;
                  option.onSelect();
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
