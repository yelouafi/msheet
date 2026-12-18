import { useId, useMemo, useRef, useState } from "react";
import { SearchIcon } from "./icons";
import { useFocusScope } from "./kit/use-focus-scope";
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
  /** What the command acts on, when that varies (File > Save names its linked file): its tooltip. */
  readonly hint?: string;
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

/** The finder layers above every modal (docs/ui-shell.md, "Layers"); each opening starts from an empty query. */
export function CommandFinder({ open, ...props }: CommandFinderProps) {
  return open ? <CommandFinderDialog {...props} /> : null;
}

function CommandFinderDialog({ commands, displayLanguage, onExecute, onClose }: Omit<CommandFinderProps, "open">) {
  const { t } = getUiStrings(displayLanguage);
  const listId = useId();
  const inputRef = useRef<HTMLInputElement>(null), dialogRef = useRef<HTMLDivElement>(null);
  const [query, setQuery] = useState("");
  const [activeIndex, setActiveIndex] = useState(0);
  // The host returns focus to the sheet when the finder closes, so the scope has no opener to restore.
  const scope = useFocusScope({mode: "modal", containerRef: dialogRef, initialFocusRef: inputRef, onClose, onReturnFocus: () => {}});

  const filteredCommands = useMemo(() => {
    const normalized = normalizeSearch(query);
    if (!normalized) return commands.slice(0, 12);
    return commands
      .filter((command) => normalizeSearch(
        `${command.label} ${command.categoryLabel} ${command.keywords ?? ""}`,
      ).includes(normalized))
      .slice(0, 12);
  }, [commands, query]);


  const visibleIndex = Math.min(activeIndex, Math.max(0, filteredCommands.length - 1));
  const execute = (command: CommandFinderItem | undefined) => {
    if (!command?.enabled) return;
    onClose();
    onExecute(command.id);
  };

  return (
    <div
      className="fixed inset-0 z-(--layer-finder) flex items-start justify-center bg-backdrop px-4 pt-[12vh]"
      data-testid="command-finder-layer"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) scope.close();
      }}
    >
      <div
        ref={dialogRef}
        role="dialog"
        aria-modal="true"
        aria-label={t("commandFinder.title")}
        className="w-full max-w-[620px] overflow-hidden rounded-dialog border border-border bg-surface shadow-dialog"
      >
        <div className="flex items-center gap-2 border-b border-border px-3">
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
            className="h-12 min-w-0 flex-1 bg-transparent text-heading text-fg outline-none placeholder:text-fg-muted"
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
          <kbd className="rounded border border-border bg-surface-muted px-1.5 py-0.5 text-caption text-fg-muted">Esc</kbd>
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
              title={command.disabledReason ?? command.hint}
              className={`flex min-h-11 w-full items-center gap-3 rounded-lg px-3 text-left ${
                index === visibleIndex ? "bg-accent-subtle" : "hover:bg-surface-muted"
              } disabled:cursor-not-allowed disabled:opacity-40`}
              onMouseEnter={() => setActiveIndex(index)}
              onClick={() => execute(command)}
            >
              <span className="min-w-0 flex-1">
                <span className="block truncate text-body font-medium text-fg">{command.label}</span>
                <span className="block text-caption text-fg-muted">{command.disabledReason ?? command.categoryLabel}</span>
              </span>
              {command.shortcut ? (
                <kbd className="shrink-0 rounded border border-border bg-surface px-1.5 py-0.5 text-caption text-fg-muted">
                  {command.shortcut}
                </kbd>
              ) : null}
            </button>
          )) : (
            <div className="px-4 py-10 text-center text-body text-fg-muted">
              {t("commandFinder.noResults")}
            </div>
          )}
        </div>
        <div className="flex items-center justify-between border-t border-border bg-surface-muted px-3 py-2 text-caption text-fg-muted">
          <span>{t("commandFinder.hintNavigate")}</span>
          <span>{t("commandFinder.hintOpen")}</span>
        </div>
      </div>
    </div>
  );
}
