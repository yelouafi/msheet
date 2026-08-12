import { useId, useRef, useState } from "react";
import { ChevronDownIcon } from "./icons";
import { ToolButton, useDismissibleMenu } from "./toolbar-primitives";
import type { SpreadsheetCommandRegistryItem } from "./use-spreadsheet-command-registry";
import { useUiStrings } from "./ui-i18n";

const FORMULA_SUGGESTION_COMMAND_IDS = [
  "formula-suggestion-sum",
  "formula-suggestion-average",
  "formula-suggestion-count",
  "formula-suggestion-min",
  "formula-suggestion-max",
] as const;

export function FormulaSuggestionPicker({
  commands,
}: {
  commands: readonly SpreadsheetCommandRegistryItem[];
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  useDismissibleMenu(open, rootRef, setOpen);

  const options = FORMULA_SUGGESTION_COMMAND_IDS.flatMap((id) => {
    const command = commands.find((candidate) => candidate.id === id);
    return command ? [command] : [];
  });
  const primary = options[0];
  if (!primary) return null;

  const select = (command: SpreadsheetCommandRegistryItem) => {
    if (!command.enabled) return;
    setOpen(false);
    command.run();
  };

  return (
    <div ref={rootRef} className="relative inline-flex">
      <ToolButton
        commandId={primary.id}
        disabled={!primary.enabled}
        title={`${primary.label} (Alt+=)`}
        onClick={() => select(primary)}
        className="rounded-r-none px-1.5"
      >
        <span aria-hidden className="select-none text-[17px] leading-none">∑</span>
      </ToolButton>
      <button
        type="button"
        aria-controls={menuId}
        aria-expanded={open}
        aria-haspopup="menu"
        aria-label={t("formulaSuggestions.options")}
        className="flex h-[26px] w-4 items-center justify-center rounded-r border-l border-gray-300 text-gray-600 hover:bg-gray-200 disabled:cursor-not-allowed disabled:text-gray-400"
        disabled={!primary.enabled}
        title={t("formulaSuggestions.options")}
        onClick={() => setOpen((value) => !value)}
      >
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("formulaSuggestions.options")}
          className="absolute left-0 top-[30px] z-50 min-w-[176px] overflow-hidden rounded-md border border-gray-300 bg-white py-1 text-[12px] text-gray-800 shadow-[0_10px_24px_rgba(15,23,42,0.18)]"
          data-testid="toolbar-formula-suggestion-menu"
        >
          {options.map((option) => (
            <button
              key={option.id}
              type="button"
              data-command-id={option.id}
              role="menuitem"
              disabled={!option.enabled}
              className={`flex h-8 w-full items-center justify-between gap-4 px-3 text-left ${
                option.enabled
                  ? "hover:bg-blue-50 focus:bg-blue-50 focus:outline-none"
                  : "cursor-not-allowed text-gray-400"
              }`}
              onClick={() => select(option)}
            >
              <span>{option.label}</span>
              {option.shortcut ? <span className="text-[10px] text-gray-400">{option.shortcut}</span> : null}
            </button>
          ))}
        </div>
      ) : null}
    </div>
  );
}
