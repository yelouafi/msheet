import { useEffect, useId, useMemo, useRef, useState } from "react";
import { SearchIcon } from "./icons";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

/** Localized presentation only; command ownership stays with the supplying catalog. */
export interface CommandFinderItem {
  readonly id: string;
  readonly label: string;
  readonly categoryLabel: string;
  readonly keywords?: string;
  readonly shortcut?: string;
  readonly enabled: boolean;
  readonly disabledReason?: string;
}

interface CommandFinderProps {
  commands: readonly CommandFinderItem[];
  displayLanguage?: DisplayLanguageSetting;
  onExecute: (id: string) => void;
  onClose: () => void;
  open: boolean;
}

function normalizeSearch(value: string): string {
  return value.trim().toLocaleLowerCase();
}

export function CommandFinder({ commands, displayLanguage, onExecute, onClose, open }: CommandFinderProps) {
  const { t } = getUiStrings(displayLanguage);
  const listId = useId();
  const inputRef = useRef<HTMLInputElement>(null);
  const [query, setQuery] = useState("");
  const [activeIndex, setActiveIndex] = useState(0);

  const filteredCommands = useMemo(() => {
    const normalized = normalizeSearch(query);
    if (!normalized) return commands.slice(0, 12);
    return commands
      .filter((command) => normalizeSearch(
        `${command.label} ${command.categoryLabel} ${command.keywords ?? ""}`,
      ).includes(normalized))
      .slice(0, 12);
  }, [commands, query]);

  useEffect(() => {
    if (!open) return;
    setQuery("");
    setActiveIndex(0);
    const frame = requestAnimationFrame(() => inputRef.current?.focus());
    return () => cancelAnimationFrame(frame);
  }, [open]);

  const visibleIndex = Math.min(activeIndex, Math.max(0, filteredCommands.length - 1));
  const execute = (command: CommandFinderItem | undefined) => {
    if (!command?.enabled) return;
    onClose();
    onExecute(command.id);
  };

  if (!open) return null;
  return (
    <div
      className="fixed inset-0 z-[120] flex items-start justify-center bg-black/20 px-4 pt-[12vh]"
      data-testid="command-finder-layer"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onClose();
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-label={t("commandFinder.title")}
        onKeyDown={event => {
          if (event.nativeEvent.isComposing || event.keyCode === 229) return;
          if (event.key === "Escape") {event.preventDefault(); event.stopPropagation(); onClose();}
          if (event.key === "Tab") {
            const elements = Array.from(event.currentTarget.querySelectorAll<HTMLElement>('input,button:not(:disabled)'));
            const first = elements[0], last = elements[elements.length - 1];
            if (event.shiftKey && document.activeElement === first) {event.preventDefault(); last?.focus();}
            else if (!event.shiftKey && document.activeElement === last) {event.preventDefault(); first?.focus();}
          }
        }}
        className="w-full max-w-[620px] overflow-hidden rounded-xl border border-gray-200 bg-white shadow-[0_24px_70px_rgba(15,23,42,0.28)]"
      >
        <div className="flex items-center gap-2 border-b border-gray-200 px-3">
          <SearchIcon />
          <input
            ref={inputRef}
            type="text"
            role="combobox"
            aria-label={t("commandFinder.title")}
            aria-expanded={true}
            aria-controls={listId}
            aria-activedescendant={filteredCommands[visibleIndex] ? `${listId}-${visibleIndex}` : undefined}
            data-testid="command-finder-input"
            className="h-12 min-w-0 flex-1 bg-transparent text-[15px] text-gray-900 outline-none placeholder:text-gray-400"
            placeholder={t("commandFinder.placeholder")}
            value={query}
            onChange={(event) => {
              setQuery(event.target.value);
              setActiveIndex(0);
            }}
            onKeyDown={(event) => {
              if (event.nativeEvent.isComposing || event.keyCode === 229) return;
              if (event.key === "ArrowDown") {
                event.preventDefault();
                setActiveIndex(Math.max(0, Math.min(filteredCommands.length - 1, visibleIndex + 1)));
              } else if (event.key === "ArrowUp") {
                event.preventDefault();
                setActiveIndex(Math.max(0, visibleIndex - 1));
              } else if (event.key === "Enter") {
                event.preventDefault();
                execute(filteredCommands[visibleIndex]);
              }
            }}
          />
          <kbd className="rounded border border-gray-200 bg-gray-50 px-1.5 py-0.5 text-[10px] text-gray-500">Esc</kbd>
        </div>
        <div className="max-h-[420px] overflow-y-auto p-1.5" role="listbox" id={listId}>
          {filteredCommands.length > 0 ? filteredCommands.map((command, index) => (
            <button
              key={command.id}
              id={`${listId}-${index}`}
              type="button"
              role="option"
              aria-selected={index === visibleIndex}
              data-command-id={command.id}
              disabled={!command.enabled}
              title={command.disabledReason}
              className={`flex min-h-11 w-full items-center gap-3 rounded-lg px-3 text-left ${
                index === visibleIndex ? "bg-blue-50" : "hover:bg-gray-50"
              } disabled:cursor-not-allowed disabled:opacity-40`}
              onMouseEnter={() => setActiveIndex(index)}
              onClick={() => execute(command)}
            >
              <span className="min-w-0 flex-1">
                <span className="block truncate text-[13px] font-medium text-gray-900">{command.label}</span>
                <span className="block text-[11px] text-gray-500">{command.disabledReason ?? command.categoryLabel}</span>
              </span>
              {command.shortcut ? (
                <kbd className="shrink-0 rounded border border-gray-200 bg-white px-1.5 py-0.5 text-[10px] text-gray-500">
                  {command.shortcut}
                </kbd>
              ) : null}
            </button>
          )) : (
            <div className="px-4 py-10 text-center text-[13px] text-gray-500">
              {t("commandFinder.noResults")}
            </div>
          )}
        </div>
        <div className="flex items-center justify-between border-t border-gray-100 bg-gray-50 px-3 py-2 text-[10px] text-gray-500">
          <span>{t("commandFinder.hintNavigate")}</span>
          <span>{t("commandFinder.hintOpen")}</span>
        </div>
      </div>
    </div>
  );
}
