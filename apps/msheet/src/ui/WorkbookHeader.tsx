import { useEffect, useRef, useState, useSyncExternalStore } from "react";
import {
  getWorkbookSaveState,
  subscribeWorkbookSaveState,
} from "../ui-feedback";
import { useUiStrings } from "./ui-i18n";

const WORKBOOK_NAME_STORAGE_KEY = "msheet-workbook-name";

function getInitialWorkbookName(fallback: string): string {
  if (typeof window === "undefined") return fallback;
  try {
    return window.localStorage.getItem(WORKBOOK_NAME_STORAGE_KEY)?.trim() || fallback;
  } catch {
    return fallback;
  }
}

export function WorkbookHeader() {
  const { t } = useUiStrings();
  const [name, setName] = useState(() => getInitialWorkbookName(t("workbook.untitled")));
  const [draft, setDraft] = useState(name);
  const [editing, setEditing] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);
  const saveState = useSyncExternalStore(
    subscribeWorkbookSaveState,
    getWorkbookSaveState,
    getWorkbookSaveState,
  );

  useEffect(() => {
    if (!editing) return;
    inputRef.current?.focus();
    inputRef.current?.select();
  }, [editing]);

  const commitName = () => {
    const nextName = draft.trim() || t("workbook.untitled");
    setName(nextName);
    setDraft(nextName);
    setEditing(false);
    try {
      window.localStorage.setItem(WORKBOOK_NAME_STORAGE_KEY, nextName);
    } catch {
      // Naming remains available for the current session when storage is unavailable.
    }
  };

  const saveLabel = saveState === "saving"
    ? t("workbook.saving")
    : saveState === "error"
      ? t("workbook.saveError")
      : t("workbook.savedLocally");

  return (
    <header className="flex h-9 shrink-0 items-center gap-2 border-b border-gray-200 bg-white px-2.5">
      <div
        className="flex h-6 w-6 shrink-0 items-center justify-center rounded-md bg-green-700 text-[12px] font-bold text-white"
        aria-hidden
      >
        M
      </div>
      {editing ? (
        <input
          ref={inputRef}
          value={draft}
          data-testid="workbook-name-input"
          aria-label={t("workbook.name")}
          className="h-7 min-w-0 max-w-[360px] flex-1 rounded-md border border-green-600 bg-white px-2 text-[13px] font-medium text-gray-900 outline-none ring-2 ring-green-600/15 sm:flex-none sm:w-[280px]"
          onChange={(event) => setDraft(event.target.value)}
          onBlur={commitName}
          onKeyDown={(event) => {
            if (event.key === "Enter") commitName();
            if (event.key === "Escape") {
              setDraft(name);
              setEditing(false);
            }
          }}
        />
      ) : (
        <button
          type="button"
          data-testid="workbook-name"
          className="min-w-0 max-w-[360px] truncate rounded-md px-2 py-1 text-left text-[13px] font-medium text-gray-900 hover:bg-gray-100"
          aria-label={t("workbook.rename", { name })}
          title={t("workbook.rename", { name })}
          onClick={() => setEditing(true)}
        >
          {name}
        </button>
      )}
      <span
        className={`ml-auto flex shrink-0 items-center gap-1.5 text-[11px] ${
          saveState === "error" ? "text-red-700" : "text-gray-500"
        }`}
        data-testid="workbook-save-state"
        role="status"
        aria-live="polite"
      >
        <span
          aria-hidden
          className={`h-1.5 w-1.5 rounded-full ${
            saveState === "saving"
              ? "animate-pulse bg-amber-500"
              : saveState === "error"
                ? "bg-red-500"
                : "bg-green-600"
          }`}
        />
        {saveLabel}
      </span>
    </header>
  );
}
