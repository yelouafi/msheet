import { useRef, useState } from "react";
import { ChevronDownIcon } from "./icons";
import { ToolButton } from "./toolbar-primitives";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import { MenuItem } from "./kit/Menu";
import { PopoverMenu } from "./kit/PopoverMenu";

interface FormulaSuggestionOption<T> {id: string; label: string; enabled: boolean; shortcut?: string; command: T;}

const FORMULA_SUGGESTION_COMMAND_IDS = [
  "formula-suggestion-sum",
  "formula-suggestion-average",
  "formula-suggestion-count",
  "formula-suggestion-min",
  "formula-suggestion-max",
] as const;

/**
 * The toolbar AutoSum button and its options: a kit PopoverMenu below the chevron, right-aligned with it. ArrowDown
 * opens it on the first option and ArrowUp on the last. Choosing an option starts its formula preview, whose editor
 * takes focus, so focus does not return to the chevron.
 */
export function FormulaSuggestionPicker<T>({commands, displayLanguage, onCommand}: {
  commands: readonly FormulaSuggestionOption<T>[]; displayLanguage?: DisplayLanguageSetting; onCommand: (command: T) => void;
}) {
  const {t} = getUiStrings(displayLanguage);
  const [open, setOpen] = useState<false | "first" | "last">(false);
  const triggerRef = useRef<HTMLButtonElement>(null);

  const options = FORMULA_SUGGESTION_COMMAND_IDS.flatMap((id) => {
    const command = commands.find((candidate) => candidate.id === id);
    return command ? [command] : [];
  });
  const primary = options[0];
  if (!primary) return null;

  const select = (command: FormulaSuggestionOption<T>) => {
    if (!command.enabled) return;
    setOpen(false);
    onCommand(command.command);
  };

  return (
    <div className="relative inline-flex">
      <ToolButton
        commandId={primary.id}
        disabled={!primary.enabled}
        title={primary.shortcut ? `${primary.label} (${primary.shortcut})` : primary.label}
        onClick={() => select(primary)}
        className="rounded-r-none px-1.5"
      >
        <span aria-hidden className="select-none text-[17px] leading-none">∑</span>
      </ToolButton>
      <button
        ref={triggerRef}
        type="button"
        aria-expanded={Boolean(open)}
        aria-haspopup="menu"
        aria-label={t("formulaSuggestions.options")}
        className="flex h-[26px] w-4 items-center justify-center rounded-r border-l border-gray-300 text-gray-600 hover:bg-gray-200 disabled:cursor-not-allowed disabled:text-gray-400"
        disabled={!primary.enabled}
        title={t("formulaSuggestions.options")}
        onClick={() => setOpen((value) => value ? false : "first")}
        onKeyDown={(event) => {
          if (event.key !== "ArrowDown" && event.key !== "ArrowUp") return;
          event.preventDefault();
          setOpen(event.key === "ArrowUp" ? "last" : "first");
        }}
      >
        <ChevronDownIcon />
      </button>
      <PopoverMenu open={Boolean(open)} anchorRef={triggerRef} onClose={() => setOpen(false)} align="end" initialFocus={open || "first"}
        label={t("formulaSuggestions.options")} testId="toolbar-formula-suggestion-menu" popoverClassName="min-w-44">
        {options.map((option) => (
          <MenuItem
            key={option.id}
            data-command-id={option.id}
            aria-label={option.label}
            disabled={!option.enabled}
            shortcut={option.shortcut}
            // The formula preview's editor takes focus: close here instead of returning focus to the chevron.
            onClick={(event) => {event.preventDefault(); select(option);}}
          >
            <span>{option.label}</span>
          </MenuItem>
        ))}
      </PopoverMenu>
    </div>
  );
}
