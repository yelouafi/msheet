import {
  useEffect,
  useId,
  useRef,
  useState,
  type ReactNode,
} from "react";
import type {
  MergeSelectionMode,
  SpreadsheetPasteSpecialMode,
} from "./spreadsheet-ui-session";
import {
  ChevronDownIcon,
  ClearAllIcon,
  ClearContentIcon,
  ClearFilterIcon,
  ClearFormattingIcon,
  FilterIcon,
  PasteIcon,
} from "./icons";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";
import { useDismissibleMenu } from "./toolbar-primitives";

const PASTE_SPECIAL_OPTIONS: Array<{
  value: SpreadsheetPasteSpecialMode;
}> = [
  { value: "values" },
  { value: "formats" },
  { value: "formula" },
  { value: "column-width" },
];

export function PasteSpecialPicker({
  disabled,
  canPasteSpecial,
  onPaste,
  onPasteSpecial,
}: {
  disabled: boolean;
  canPasteSpecial: boolean;
  onPaste: () => void;
  onPasteSpecial: (mode: SpreadsheetPasteSpecialMode) => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const getPasteSpecialLabel = (mode: SpreadsheetPasteSpecialMode) => {
    switch (mode) {
      case "values":
        return t("toolbar.pasteSpecial.values");
      case "formats":
        return t("toolbar.pasteSpecial.formats");
      case "formula":
        return t("toolbar.pasteSpecial.formulas");
      case "column-width":
        return t("toolbar.pasteSpecial.columnWidths");
    }
  };
  const pasteTitle = disabled
    ? t("toolbar.pasteUnavailableWhileEditing")
    : t("toolbar.paste");
  const specialTitle = disabled
    ? t("toolbar.pasteSpecialUnavailableWhileEditing")
    : canPasteSpecial
      ? t("toolbar.pasteSpecial")
      : t("toolbar.pasteSpecialRequiresCopiedSelection");
  useDismissibleMenu(open, rootRef, setOpen);

  useEffect(() => {
    if (!canPasteSpecial || disabled) {
      setOpen(false);
    }
  }, [canPasteSpecial, disabled]);

  return (
    <div ref={rootRef} className="relative flex rounded-md border border-gray-300 bg-white">
      <button
        type="button"
        className={`px-2 py-1 h-[26px] min-w-[32px] flex items-center justify-center ${
          disabled
            ? "text-gray-400 cursor-not-allowed"
            : "text-gray-700 hover:bg-gray-100 active:bg-gray-200"
        }`}
        onClick={onPaste}
        title={pasteTitle}
        aria-label={pasteTitle}
        disabled={disabled}
      >
        <PasteIcon />
      </button>
      <button
        type="button"
        className={`px-2 py-1 text-[13px] h-[26px] flex items-center justify-center border-l border-gray-300 ${
          disabled || !canPasteSpecial
            ? "text-gray-400 cursor-not-allowed"
            : "text-gray-700 hover:bg-gray-100 active:bg-gray-200"
        }`}
        onClick={() => {
          if (disabled || !canPasteSpecial) return;
          setOpen((value) => !value);
        }}
        title={specialTitle}
        aria-label={specialTitle}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
        disabled={disabled || !canPasteSpecial}
      >
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.pasteSpecialOptions")}
          className="absolute left-0 top-full z-40 mt-1 w-[164px] rounded-md border border-gray-300 bg-white p-1 shadow-lg"
        >
          {PASTE_SPECIAL_OPTIONS.map((option) => (
            <button
              key={option.value}
              type="button"
              role="menuitem"
              aria-label={getPasteSpecialLabel(option.value)}
              className="flex w-full items-center rounded px-2 py-1.5 text-left text-[12px] text-gray-700 hover:bg-gray-100"
              onClick={() => {
                onPasteSpecial(option.value);
                setOpen(false);
              }}
            >
              {getPasteSpecialLabel(option.value)}
            </button>
          ))}
        </div>
      ) : null}
    </div>
  );
}

const CLEAR_OPTIONS: Array<{
  key: "content" | "formatting" | "all";
  labelKey: UiMessageKey;
  icon: ReactNode;
}> = [
  { key: "content", labelKey: "toolbar.clearContent", icon: <ClearContentIcon /> },
  { key: "formatting", labelKey: "toolbar.clearFormatting", icon: <ClearFormattingIcon /> },
  { key: "all", labelKey: "toolbar.clearAll", icon: <ClearAllIcon /> },
];

export function ClearPicker({
  onClearContent,
  onClearFormatting,
  onClearAll,
}: {
  onClearContent: () => void;
  onClearFormatting: () => void;
  onClearAll: () => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  useDismissibleMenu(open, rootRef, setOpen);

  const runAction = (key: (typeof CLEAR_OPTIONS)[number]["key"]) => {
    switch (key) {
      case "content":
        onClearContent();
        break;
      case "formatting":
        onClearFormatting();
        break;
      case "all":
        onClearAll();
        break;
    }
    setOpen(false);
  };

  return (
    <div ref={rootRef} className="relative flex rounded-md border border-gray-300 bg-white">
      <button
        type="button"
        data-testid="toolbar-clear-formatting"
        className="flex h-[26px] min-w-[32px] items-center justify-center px-2 py-1 text-gray-700 hover:bg-gray-100 active:bg-gray-200"
        onClick={onClearFormatting}
        title={t("toolbar.clearFormatting")}
        aria-label={t("toolbar.clearFormatting")}
      >
        <ClearFormattingIcon />
      </button>
      <button
        type="button"
        data-testid="toolbar-clear-options"
        className="flex h-[26px] items-center justify-center border-l border-gray-300 px-2 py-1 text-[13px] text-gray-700 hover:bg-gray-100 active:bg-gray-200"
        onClick={() => setOpen((value) => !value)}
        title={t("toolbar.clearOptions")}
        aria-label={t("toolbar.clearOptions")}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.clearOptions")}
          className="absolute left-0 top-full z-40 mt-1 w-[168px] rounded-md border border-gray-300 bg-white p-1 shadow-lg"
        >
          {CLEAR_OPTIONS.map((option) => (
            <button
              key={option.key}
              type="button"
              data-testid={`toolbar-clear-${option.key}`}
              role="menuitem"
              aria-label={t(option.labelKey)}
              className="flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-[12px] text-gray-700 hover:bg-gray-100"
              onClick={() => runAction(option.key)}
            >
              <span className="flex h-5 w-5 shrink-0 items-center justify-center text-gray-500">
                {option.icon}
              </span>
              <span className="min-w-0 flex-1">{t(option.labelKey)}</span>
            </button>
          ))}
        </div>
      ) : null}
    </div>
  );
}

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
}: {
  hasMerge: boolean;
  hasSingleSelectionRange: boolean;
  canMergeAll: boolean;
  canMergeHorizontally: boolean;
  canMergeVertically: boolean;
  onMergeAll: () => void;
  onMergeHorizontally: () => void;
  onMergeVertically: () => void;
  onSplit: () => void;
}) {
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

export function FilterToolbarButton({
  disabled,
  active,
  canCreateFilter,
  canClearFilters,
  onCreateFilter,
  onClearFilters,
}: {
  disabled: boolean;
  active: boolean;
  canCreateFilter: boolean;
  canClearFilters: boolean;
  onCreateFilter: () => boolean;
  onClearFilters: () => boolean;
}) {
  const { t } = useUiStrings();
  const canToggle = !disabled && (canClearFilters || canCreateFilter);
  const title = canClearFilters ? t("contextMenu.clearFilter") : t("contextMenu.createFilter");

  return (
    <button
      type="button"
      data-testid="toolbar-filter-toggle"
      className={`flex h-[28px] min-w-[30px] items-center justify-center rounded-md px-2 text-[13px] transition-colors ${
        canToggle
          ? active
            ? "bg-blue-100 text-blue-900 hover:bg-blue-200 active:bg-blue-300"
            : "text-gray-700 hover:bg-gray-200 active:bg-gray-300"
          : "cursor-not-allowed text-gray-400"
      }`}
      onClick={() => {
        if (!canToggle) return;
        if (canClearFilters) {
          onClearFilters();
          return;
        }
        onCreateFilter();
      }}
      title={title}
      aria-label={title}
      disabled={!canToggle}
    >
      {canClearFilters ? <ClearFilterIcon /> : <FilterIcon />}
    </button>
  );
}
