import {
  useCallback,
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import type {
  SpreadsheetFindLookIn,
  SpreadsheetFindMatch,
  SpreadsheetFindMutationErrorCode,
  SpreadsheetFindSearchBy,
  SpreadsheetFindSessionOptions,
  SpreadsheetFindWithin,
  SpreadsheetReplaceSessionOptions,
} from "./spreadsheet-ui-session";
import { useFindDialogModel } from "./use-find-dialog-model";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

interface FindDialogProps {
  onClose: () => void;
  initialMode?: FindDialogMode;
}

type FindDialogMode = "find" | "replace";

export function errorCodeToMessageKey(code: SpreadsheetFindMutationErrorCode): UiMessageKey {
  switch (code) {
    case "empty":
      return "find.empty";
    case "noMatch":
      return "find.noMatch";
    case "dataValidation":
      return "find.dataValidation";
    case "protectedPivotTableRegion":
    case "spillChildDestination":
      return "find.writeRejected";
  }
}

export function FindDialog({ onClose, initialMode = "find" }: FindDialogProps) {
  const { t } = useUiStrings();
  const {
    actions,
  } = useFindDialogModel();
  const {
    dispatchCommand,
  } = actions;
  const returnFocusToGrid = useGridFocusReturn();
  const dialogId = useId();
  const inputId = useId();
  const replacementInputId = useId();
  const errorId = useId();
  const optionsId = useId();
  const inputRef = useRef<HTMLInputElement>(null);
  const [mode, setMode] = useState<FindDialogMode>(initialMode);
  const [query, setQuery] = useState("");
  const [replacement, setReplacement] = useState("");
  const [optionsExpanded, setOptionsExpanded] = useState(false);
  const [within, setWithin] = useState<SpreadsheetFindWithin>("sheet");
  const [searchBy, setSearchBy] = useState<SpreadsheetFindSearchBy>("rows");
  const [lookIn, setLookIn] = useState<SpreadsheetFindLookIn>("formulas");
  const [matchCase, setMatchCase] = useState(false);
  const [matchEntireCell, setMatchEntireCell] = useState(false);
  const [errorCode, setErrorCode] = useState<SpreadsheetFindMutationErrorCode | null>(null);
  const [matches, setMatches] = useState<SpreadsheetFindMatch[] | null>(null);
  const [currentMatch, setCurrentMatch] = useState<SpreadsheetFindMatch | null>(null);
  const [replacementCount, setReplacementCount] = useState<number | null>(null);

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    inputRef.current?.focus();
    inputRef.current?.select();
  }, []);

  useEffect(() => {
    setMode(initialMode);
  }, [initialMode]);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      closeDialog();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [closeDialog]);

  const buildOptions = (): SpreadsheetFindSessionOptions => ({
    query,
    within,
    searchBy,
    lookIn,
    matchCase,
    matchEntireCell,
  });

  const buildReplaceOptions = (): SpreadsheetReplaceSessionOptions => ({
    query,
    replacement,
    within,
    searchBy,
    matchCase,
    matchEntireCell,
  });

  const buildReplaceFindOptions = (): SpreadsheetFindSessionOptions => ({
    query,
    within,
    searchBy,
    lookIn: "formulas",
    matchCase,
    matchEntireCell,
  });

  const clearFeedback = (options: { keepCurrentMatch?: boolean } = {}) => {
    setErrorCode(null);
    setMatches(null);
    setReplacementCount(null);
    if (!options.keepCurrentMatch) {
      setCurrentMatch(null);
    }
  };

  const runFindNext = () => {
    const result = dispatchCommand({
      kind: "findNext",
      options: buildOptions(),
    });
    if (result.ok) {
      setErrorCode(null);
      setMatches(null);
      setCurrentMatch(result.match);
      setReplacementCount(null);
      inputRef.current?.focus();
      return;
    }

    setErrorCode(result.code);
    setMatches(null);
    setCurrentMatch(null);
    setReplacementCount(null);
    requestAnimationFrame(() => inputRef.current?.select());
  };

  const runFindAll = () => {
    if (query === "") {
      setErrorCode("empty");
      setMatches(null);
      setCurrentMatch(null);
      setReplacementCount(null);
      requestAnimationFrame(() => inputRef.current?.select());
      return;
    }

    const nextMatches = dispatchCommand({
      kind: "findAll",
      options: buildOptions(),
    });
    if (nextMatches.length === 0) {
      setErrorCode("noMatch");
      setMatches(null);
      setCurrentMatch(null);
      return;
    }

    setErrorCode(null);
    setMatches(nextMatches);
    setCurrentMatch(null);
    setReplacementCount(null);
  };

  const runReplaceNext = () => {
    const result = currentMatch
      ? dispatchCommand({
          kind: "replaceMatch",
          match: currentMatch,
          options: buildReplaceOptions(),
        })
      : dispatchCommand({
          kind: "replaceNext",
          options: buildReplaceOptions(),
        });
    if (result.ok) {
      const nextResult = dispatchCommand({
        kind: "findNext",
        options: buildReplaceFindOptions(),
      });
      setErrorCode(null);
      setMatches(null);
      setReplacementCount(result.replacementCount);
      setCurrentMatch(nextResult.ok ? nextResult.match : null);
      inputRef.current?.focus();
      return;
    }

    setErrorCode(result.code);
    setMatches(null);
    setCurrentMatch(null);
    setReplacementCount(null);
    requestAnimationFrame(() => inputRef.current?.select());
  };

  const runReplaceAll = () => {
    const result = dispatchCommand({
      kind: "replaceAll",
      options: buildReplaceOptions(),
    });
    if (result.ok) {
      setErrorCode(null);
      setMatches(null);
      setCurrentMatch(null);
      setReplacementCount(result.replacementCount);
      inputRef.current?.focus();
      return;
    }

    setErrorCode(result.code);
    setMatches(null);
    setCurrentMatch(null);
    setReplacementCount(null);
    requestAnimationFrame(() => inputRef.current?.select());
  };

  return (
    <div
      className="pointer-events-none fixed inset-0 z-50 flex items-start justify-end p-3 pt-[74px] sm:p-4 sm:pt-[78px]"
      data-testid="find-panel-layer"
    >
      <form
        id={dialogId}
        role="dialog"
        aria-modal="false"
        aria-label={mode === "find" ? t("find.dialogLabel") : t("find.replaceDialogLabel")}
        className="pointer-events-auto flex max-h-[calc(100vh-96px)] w-full max-w-[400px] flex-col overflow-y-auto rounded-xl border border-gray-200 bg-white p-3 shadow-[0_18px_48px_rgba(15,23,42,0.22)]"
        onSubmit={(event) => {
          event.preventDefault();
          if (mode === "replace") {
            runReplaceNext();
          } else {
            runFindNext();
          }
        }}
      >
        <div className="flex items-center gap-2">
          <div className="inline-flex flex-1 rounded-lg bg-gray-100 p-0.5 text-[13px]">
            {(["find", "replace"] as const).map((nextMode) => (
              <button
                key={nextMode}
                type="button"
                className={`flex-1 rounded-md px-3 py-1.5 ${
                  mode === nextMode
                    ? "bg-white font-medium text-gray-900 shadow-sm"
                    : "text-gray-600 hover:text-gray-900"
                }`}
                aria-pressed={mode === nextMode}
                onClick={() => {
                  setMode(nextMode);
                  clearFeedback({ keepCurrentMatch: true });
                  requestAnimationFrame(() => inputRef.current?.focus());
                }}
              >
                {nextMode === "find" ? t("find.tabFind") : t("find.tabReplace")}
              </button>
            ))}
          </div>
          <button
            type="button"
            className="flex h-7 w-7 items-center justify-center rounded-md text-[18px] text-gray-500 hover:bg-gray-100 hover:text-gray-900"
            aria-label={t("find.close")}
            title={t("find.close")}
            onClick={closeDialog}
          >
            ×
          </button>
        </div>

        <label htmlFor={inputId} className="mt-3 block">
          <span className="mb-1 block text-[13px] font-medium text-gray-700">
            {t("find.findWhat")}
          </span>
          <input
            id={inputId}
            ref={inputRef}
            type="text"
            className={`h-[34px] w-full rounded-lg border bg-white px-3 text-[14px] text-gray-900 outline-none ${
              errorCode ? "border-red-400" : "border-gray-300 focus:border-green-700"
            } focus:ring-2 focus:ring-green-700/20`}
            data-testid="find-query-input"
            value={query}
            placeholder={t("find.placeholder")}
            aria-invalid={errorCode ? "true" : undefined}
            aria-describedby={errorCode ? errorId : undefined}
            onChange={(event) => {
              setQuery(event.target.value);
              clearFeedback();
            }}
          />
        </label>

        {mode === "replace" ? (
          <label htmlFor={replacementInputId} className="mt-2 block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">
              {t("find.replaceWith")}
            </span>
            <input
              id={replacementInputId}
              type="text"
              className="h-[34px] w-full rounded-lg border border-gray-300 bg-white px-3 text-[14px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/20"
              data-testid="find-replacement-input"
              value={replacement}
              placeholder={t("find.replacePlaceholder")}
              onChange={(event) => {
                setReplacement(event.target.value);
                clearFeedback({ keepCurrentMatch: true });
              }}
            />
          </label>
        ) : null}

        {optionsExpanded ? (
          <div id={optionsId} className="mt-3">
          <div className="text-[13px] font-medium text-gray-700">
            {t("find.options")}
          </div>
          <div className="mt-2 grid grid-cols-2 gap-2">
            <label className="block text-[12px] font-medium text-gray-600">
              {t("find.within")}
              <select
                className="mt-1 h-[30px] w-full rounded-md border border-gray-300 bg-white px-2 text-[13px] text-gray-900"
                value={within}
                onChange={(event) => {
                  setWithin(event.target.value as SpreadsheetFindWithin);
                  clearFeedback();
                }}
              >
                <option value="sheet">{t("find.sheet")}</option>
                <option value="workbook">{t("find.workbook")}</option>
              </select>
            </label>
            <label className="block text-[12px] font-medium text-gray-600">
              {t("find.search")}
              <select
                className="mt-1 h-[30px] w-full rounded-md border border-gray-300 bg-white px-2 text-[13px] text-gray-900"
                value={searchBy}
                onChange={(event) => {
                  setSearchBy(event.target.value as SpreadsheetFindSearchBy);
                  clearFeedback();
                }}
              >
                <option value="rows">{t("find.byRows")}</option>
                <option value="columns">{t("find.byColumns")}</option>
              </select>
            </label>
            <label className="block text-[12px] font-medium text-gray-600">
              {t("find.lookIn")}
              {mode === "replace" ? (
                <div className="mt-1 flex h-[30px] items-center rounded-md border border-gray-200 bg-gray-50 px-2 text-[13px] text-gray-500">
                  {t("find.formulas")}
                </div>
              ) : (
                <select
                  className="mt-1 h-[30px] w-full rounded-md border border-gray-300 bg-white px-2 text-[13px] text-gray-900"
                  value={lookIn}
                  onChange={(event) => {
                    setLookIn(event.target.value as SpreadsheetFindLookIn);
                    clearFeedback();
                  }}
                >
                  <option value="formulas">{t("find.formulas")}</option>
                  <option value="values">{t("find.values")}</option>
                </select>
              )}
            </label>
            <div className="flex flex-col justify-end gap-1.5 pb-0.5">
              <label className="flex items-center gap-2 text-[12px] text-gray-700">
                <input
                  type="checkbox"
                  className="h-3.5 w-3.5 rounded accent-green-700"
                  checked={matchCase}
                  onChange={(event) => {
                    setMatchCase(event.target.checked);
                    clearFeedback();
                  }}
                />
                {t("find.matchCase")}
              </label>
              <label className="flex items-center gap-2 text-[12px] text-gray-700">
                <input
                  type="checkbox"
                  className="h-3.5 w-3.5 rounded accent-green-700"
                  checked={matchEntireCell}
                  onChange={(event) => {
                    setMatchEntireCell(event.target.checked);
                    clearFeedback();
                  }}
                />
                {t("find.matchEntireCell")}
              </label>
            </div>
          </div>
          </div>
        ) : null}

        {errorCode ? (
          <p id={errorId} className="mt-2 text-[12px] text-red-600">
            {t(errorCodeToMessageKey(errorCode))}
          </p>
        ) : null}

        {replacementCount !== null ? (
          <p className="mt-2 text-[12px] text-green-700">
            {t("find.replacedCount", { count: replacementCount })}
          </p>
        ) : null}

        {matches && mode === "find" ? (
          <div className="mt-3">
            <div className="mb-1 flex items-center justify-between text-[12px] text-gray-600">
              <span className="font-medium text-gray-700">{t("find.results")}</span>
              <span>{t("find.resultCount", { count: matches.length })}</span>
            </div>
            <div
              className="max-h-[132px] overflow-auto rounded-md border border-gray-200"
              data-testid="find-results"
            >
              {matches.map((match) => (
                <button
                  key={`${match.sheetId}:${match.row}:${match.col}`}
                  type="button"
                  className="grid w-full grid-cols-[92px_1fr] gap-2 border-b border-gray-100 px-2 py-1.5 text-left text-[12px] last:border-b-0 hover:bg-green-50"
                  onClick={() => {
                    if (dispatchCommand({
                      kind: "selectFindMatch",
                      match,
                    })) {
                      setCurrentMatch(match);
                      requestAnimationFrame(() => inputRef.current?.focus());
                    }
                  }}
                >
                  <span className="truncate font-medium text-gray-900">{match.label}</span>
                  <span className="truncate text-gray-600">{match.text}</span>
                </button>
              ))}
            </div>
          </div>
        ) : null}

        <div className="mt-auto flex flex-col gap-2 pt-3">
          <button
            type="button"
            className="self-start rounded-lg bg-gray-100 px-3 py-1.5 text-[13px] text-gray-800 hover:bg-gray-200"
            aria-controls={optionsId}
            aria-expanded={optionsExpanded}
            onClick={() => {
              setOptionsExpanded((expanded) => !expanded);
              requestAnimationFrame(() => inputRef.current?.focus());
            }}
          >
            {optionsExpanded ? t("find.hideOptions") : t("find.showOptions")}
          </button>
          <div className="flex justify-end gap-2">
            {mode === "find" ? (
              <button
                type="button"
                className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
                onClick={runFindAll}
              >
                {t("find.findAll")}
              </button>
            ) : (
              <button
                type="button"
                className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
                onClick={runReplaceAll}
              >
                {t("find.replaceAll")}
              </button>
            )}
            <button
              type="submit"
              className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800"
            >
              {mode === "find" ? t("find.findNext") : t("find.replace")}
            </button>
          </div>
        </div>
      </form>
    </div>
  );
}
