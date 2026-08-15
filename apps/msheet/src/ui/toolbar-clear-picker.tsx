import {
  useId,
  useRef,
  useState,
  type ReactNode,
} from "react";
import {
  ChevronDownIcon,
  ClearAllIcon,
  ClearContentIcon,
  ClearFormattingIcon,
} from "./icons";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";
import { useDismissibleMenu } from "./toolbar-primitives";
import type { ToolbarClearModel } from "./use-toolbar-actions-model";
import { getSpreadsheetSemanticCommandId } from "./spreadsheet-command-ids";

const CLEAR_OPTION_LABEL_KEYS: Record<ToolbarClearModel["options"][number]["id"], UiMessageKey> = {
  all: "toolbar.clearAll",
  content: "toolbar.clearContent",
  formatting: "toolbar.clearFormatting",
};

const CLEAR_OPTION_ICONS: Record<ToolbarClearModel["options"][number]["id"], ReactNode> = {
  all: <ClearAllIcon />,
  content: <ClearContentIcon />,
  formatting: <ClearFormattingIcon />,
};

const CLEAR_OPTION_TEST_IDS: Record<ToolbarClearModel["options"][number]["id"], string> = {
  all: "toolbar-clear-all",
  content: "toolbar-clear-content",
  formatting: "toolbar-clear-formatting",
};

const CLEAR_OPTION_PRIMARY_TEST_IDS: Record<ToolbarClearModel["options"][number]["id"], string> = {
  all: "toolbar-clear-all",
  content: "toolbar-clear-content",
  formatting: "toolbar-clear-formatting",
};

interface ClearPickerProps {
  clear: ToolbarClearModel;
}

export function ClearPicker({
  clear,
}: ClearPickerProps) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  useDismissibleMenu(open, rootRef, setOpen);

  const runCommand = (option: ToolbarClearModel["options"][number]) => {
    if (!option.enabled) return;
    clear.dispatchCommand(option.command);
    setOpen(false);
  };

  const primaryLabel = t(CLEAR_OPTION_LABEL_KEYS[clear.primary.id]);

  return (
    <div ref={rootRef} className="relative flex rounded-md border border-gray-300 bg-white">
      <button
        type="button"
        data-command-id={getSpreadsheetSemanticCommandId(clear.primary.command)}
        data-testid={CLEAR_OPTION_PRIMARY_TEST_IDS[clear.primary.id]}
        className={`flex h-[26px] min-w-[32px] items-center justify-center px-2 py-1 ${
          clear.primary.enabled
            ? "text-gray-700 hover:bg-gray-100 active:bg-gray-200"
            : "cursor-not-allowed text-gray-400"
        }`}
        onClick={() => runCommand(clear.primary)}
        title={primaryLabel}
        aria-label={primaryLabel}
        disabled={!clear.primary.enabled}
      >
        {CLEAR_OPTION_ICONS[clear.primary.id]}
      </button>
      <button
        type="button"
        data-testid="toolbar-clear-options"
        className={`flex h-[26px] items-center justify-center border-l border-gray-300 px-2 py-1 text-[13px] ${
          clear.enabled
            ? "text-gray-700 hover:bg-gray-100 active:bg-gray-200"
            : "cursor-not-allowed text-gray-400"
        }`}
        onClick={() => {
          if (!clear.enabled) return;
          setOpen((value) => !value);
        }}
        title={t("toolbar.clearOptions")}
        aria-label={t("toolbar.clearOptions")}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
        disabled={!clear.enabled}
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
          {clear.options.map((option) => {
            const label = t(CLEAR_OPTION_LABEL_KEYS[option.id]);
            return (
              <button
                key={option.id}
                type="button"
                data-command-id={getSpreadsheetSemanticCommandId(option.command)}
                data-testid={CLEAR_OPTION_TEST_IDS[option.id]}
                role="menuitem"
                aria-label={label}
                disabled={!option.enabled}
                className={`flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-[12px] ${
                  option.enabled
                    ? "text-gray-700 hover:bg-gray-100"
                    : "cursor-not-allowed text-gray-400"
                }`}
                onClick={() => runCommand(option)}
              >
                <span className="flex h-5 w-5 shrink-0 items-center justify-center text-gray-500">
                  {CLEAR_OPTION_ICONS[option.id]}
                </span>
                <span className="min-w-0 flex-1">{label}</span>
              </button>
            );
          })}
        </div>
      ) : null}
    </div>
  );
}
