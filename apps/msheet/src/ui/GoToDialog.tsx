import {
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import type {
  SpreadsheetGoToErrorCode,
  SpreadsheetGoToResult,
  SpreadsheetGoToSpecialKind,
} from "./spreadsheet-ui-session";
import { useGoToDialogStoreBridge } from "./use-go-to-dialog-store-bridge";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

interface GoToDialogProps {
  onClose: () => void;
}

function errorCodeToMessageKey(code: SpreadsheetGoToErrorCode): UiMessageKey {
  switch (code) {
    case "empty":
      return "goTo.empty";
    case "invalidReference":
      return "goTo.invalidReference";
    case "unknownName":
      return "goTo.unknownName";
    case "unknownSheet":
      return "goTo.unknownSheet";
    case "noCurrentRegion":
      return "goTo.noCurrentRegion";
    case "noUsedCell":
      return "goTo.noUsedCell";
    case "noMatchingCells":
      return "goTo.noMatchingCells";
  }
}

const SPECIAL_ACTIONS: Array<{ kind: SpreadsheetGoToSpecialKind; labelKey: UiMessageKey }> = [
  { kind: "currentRegion", labelKey: "goTo.currentRegion" },
  { kind: "lastCell", labelKey: "goTo.lastCell" },
  { kind: "blanks", labelKey: "goTo.blanks" },
  { kind: "constants", labelKey: "goTo.constants" },
  { kind: "formulas", labelKey: "goTo.formulas" },
  { kind: "errors", labelKey: "goTo.errors" },
];

export function GoToDialog({ onClose }: GoToDialogProps) {
  const { t } = useUiStrings();
  const {
    goTo,
    goToSpecial,
    namedRangeNames,
    recentTargets,
  } = useGoToDialogStoreBridge();
  const dialogId = useId();
  const inputId = useId();
  const errorId = useId();
  const inputRef = useRef<HTMLInputElement>(null);
  const [draft, setDraft] = useState(recentTargets[0] ?? "");
  const [errorCode, setErrorCode] = useState<SpreadsheetGoToErrorCode | null>(null);
  const [errorSource, setErrorSource] = useState<"input" | "special" | null>(null);

  useEffect(() => {
    inputRef.current?.focus();
    inputRef.current?.select();
  }, []);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") onClose();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [onClose]);

  const handleResult = (
    result: SpreadsheetGoToResult,
    source: "input" | "special" = "input",
  ) => {
    if (result.ok) {
      onClose();
      return;
    }

    setErrorCode(result.code);
    setErrorSource(source);
    if (source === "input") {
      requestAnimationFrame(() => inputRef.current?.select());
    }
  };

  const submitTarget = (target: string) => {
    handleResult(goTo(target), "input");
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/30 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onClose();
      }}
    >
      <form
        id={dialogId}
        role="dialog"
        aria-modal="true"
        aria-label={t("goTo.dialogLabel")}
        className="w-full max-w-[420px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          submitTarget(draft);
        }}
      >
        <div className="flex items-center justify-between">
          <h2 className="text-[18px] font-semibold text-gray-900">{t("goTo.title")}</h2>
          <button
            type="button"
            className="rounded-md px-2 py-1 text-[13px] text-gray-500 hover:bg-gray-100"
            onClick={onClose}
            aria-label={t("goTo.close")}
          >
            {t("goTo.close")}
          </button>
        </div>

        <div className="mt-4 space-y-3">
          <label className="block" htmlFor={inputId}>
            <span className="mb-1 block text-[13px] font-medium text-gray-700">
              {t("goTo.referenceLabel")}
            </span>
            <input
              id={inputId}
              ref={inputRef}
              type="text"
              className={`h-[38px] w-full rounded-lg border px-3 text-[14px] text-gray-800 outline-none focus:ring-2 focus:ring-blue-500/30 ${
                errorCode && errorSource === "input" ? "border-red-400" : "border-gray-300"
              }`}
              value={draft}
              placeholder={t("goTo.placeholder")}
              aria-invalid={errorCode && errorSource === "input" ? "true" : undefined}
              aria-describedby={errorCode ? errorId : undefined}
              onChange={(event) => {
                setDraft(event.target.value);
                setErrorCode(null);
                setErrorSource(null);
              }}
            />
          </label>

          {errorCode ? (
            <p id={errorId} className="text-[12px] text-red-600">
              {t(errorCodeToMessageKey(errorCode))}
            </p>
          ) : null}

          <div>
            <div className="mb-1 text-[11px] font-semibold uppercase tracking-[0.08em] text-gray-500">
              {t("goTo.special")}
            </div>
            <div className="grid grid-cols-2 gap-2">
              {SPECIAL_ACTIONS.map((action) => (
                <button
                  key={action.kind}
                  type="button"
                  className="rounded-lg border border-gray-200 bg-white px-3 py-2 text-left text-[13px] text-gray-700 hover:bg-blue-50 hover:text-blue-700"
                  onClick={() => handleResult(goToSpecial(action.kind), "special")}
                >
                  {t(action.labelKey)}
                </button>
              ))}
            </div>
          </div>

          {recentTargets.length > 0 ? (
            <div>
              <div className="mb-1 text-[11px] font-semibold uppercase tracking-[0.08em] text-gray-500">
                {t("goTo.recent")}
              </div>
              <div className="flex flex-wrap gap-1.5">
                {recentTargets.map((target) => (
                  <button
                    key={target}
                    type="button"
                    className="max-w-full rounded-md border border-gray-200 bg-gray-50 px-2 py-1 text-[12px] text-gray-700 hover:bg-blue-50 hover:text-blue-700"
                    onClick={() => {
                      setDraft(target);
                      submitTarget(target);
                    }}
                  >
                    <span className="block max-w-[180px] truncate">{target}</span>
                  </button>
                ))}
              </div>
            </div>
          ) : null}

          {namedRangeNames.length > 0 ? (
            <div>
              <div className="mb-1 text-[11px] font-semibold uppercase tracking-[0.08em] text-gray-500">
                {t("goTo.namedRanges")}
              </div>
              <div className="flex flex-wrap gap-1.5">
                {namedRangeNames.map((name) => (
                  <button
                    key={name}
                    type="button"
                    className="max-w-full rounded-md border border-gray-200 bg-white px-2 py-1 text-[12px] text-gray-700 hover:bg-blue-50 hover:text-blue-700"
                    onClick={() => {
                      setDraft(name);
                      submitTarget(name);
                    }}
                  >
                    <span className="block max-w-[180px] truncate">{name}</span>
                  </button>
                ))}
              </div>
            </div>
          ) : null}
        </div>

        <div className="mt-5 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg border border-gray-300 px-3 py-2 text-[13px] text-gray-700 hover:bg-gray-50"
            onClick={onClose}
          >
            {t("goTo.cancel")}
          </button>
          <button
            type="submit"
            className="rounded-lg bg-blue-600 px-3 py-2 text-[13px] font-medium text-white hover:bg-blue-700"
          >
            {t("goTo.submit")}
          </button>
        </div>
      </form>
    </div>
  );
}
