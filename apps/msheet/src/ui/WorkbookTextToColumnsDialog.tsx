import {useCallback, useEffect, useId, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookTextToColumnsReadModel, type WorkbookSession, type WorkbookTextToColumnsInput, type WorkbookTextToColumnsError,
  type SpreadsheetTextToColumnsQuote} from "./spreadsheet-ui-session";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

interface TextToColumnsDialogProps {
  session: WorkbookSession;
  displayLanguage?: DisplayLanguageSetting;
  onClose: () => void;
  returnFocusToGrid: () => void;
}

type DelimiterPreset = "comma" | "tab" | "semicolon" | "space" | "custom";

const DELIMITER_VALUES = {
  comma: ",",
  tab: "\t",
  semicolon: ";",
  space: " ",
} as const satisfies Record<Exclude<DelimiterPreset, "custom">, string>;

const QUOTE_LABEL_KEYS = {
  double: "textToColumns.quote.double",
  single: "textToColumns.quote.single",
  none: "textToColumns.quote.none",
} as const satisfies Record<SpreadsheetTextToColumnsQuote, UiMessageKey>;

function getDelimiterPreset(delimiter: string): DelimiterPreset {
  const match = Object.entries(DELIMITER_VALUES).find(([, value]) => value === delimiter);
  return (match?.[0] as DelimiterPreset | undefined) ?? "custom";
}

function errorCodeToMessageKey(code: WorkbookTextToColumnsError | "writeRejected"): UiMessageKey {
  switch (code) {
    case "editing":
      return "textToColumns.error.editing";
    case "invalidSelection":
      return "textToColumns.error.invalidSelection";
    case "multipleColumns":
      return "textToColumns.error.multipleColumns";
    case "sourceTooLarge":
      return "textToColumns.error.sourceTooLarge";
    case "emptySource":
      return "textToColumns.error.emptySource";
    case "invalidDelimiter":
      return "textToColumns.error.invalidDelimiter";
    case "delimiterMatchesQuote":
      return "textToColumns.error.delimiterMatchesQuote";
    case "unterminatedQuote":
      return "textToColumns.error.unterminatedQuote";
    case "invalidDestination":
      return "textToColumns.error.invalidDestination";
    case "destinationTooLarge":
      return "textToColumns.error.destinationTooLarge";
    case "mergedCells":
      return "textToColumns.error.mergedCells";
    case "spillChildDestination":
      return "textToColumns.error.spillChildDestination";
    case "overwriteRequired":
      return "textToColumns.error.overwriteRequired";
    case "writeRejected":
      return "textToColumns.error.writeRejected";
  }
}

export function WorkbookTextToColumnsDialog({ session, displayLanguage, onClose, returnFocusToGrid }: TextToColumnsDialogProps) {
  const {t} = getUiStrings(displayLanguage);
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const alive = useRef(true), pending = useRef(false);
  const [busy, setBusy] = useState(false);
  useEffect(() => {alive.current = true; return () => {alive.current = false;};}, []);
  const titleId = useId();
  const delimiterRef = useRef<HTMLSelectElement>(null);
  const [initial] = useState(() => getWorkbookTextToColumnsReadModel(snapshot));
  const [draft, setDraft] = useState<WorkbookTextToColumnsInput>(initial.input);
  const [delimiterPreset, setDelimiterPreset] = useState<DelimiterPreset>(
    getDelimiterPreset(initial.input.delimiter),
  );
  const [executionError, setExecutionError] = useState<string | null>(null);
  const viewModel = getWorkbookTextToColumnsReadModel(snapshot, draft);

  const closeDialog = useCallback(() => {
    if (!alive.current) return;
    alive.current = false;
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    delimiterRef.current?.focus();
  }, []);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      closeDialog();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => document.removeEventListener("keydown", handleKeyDown);
  }, [closeDialog]);

  const updateDraft = (patch: Partial<WorkbookTextToColumnsInput>) => {
    setExecutionError(null);
    setDraft((current) => ({
      ...current,
      ...patch,
      ...(patch.destination
        ? { destination: { ...current.destination, ...patch.destination } }
        : {}),
      ...(patch.allowOverwrite === undefined ? { allowOverwrite: false } : {}),
    }));
  };

  const submit = async () => {
    if (pending.current || !viewModel.canApply || !viewModel.command) return;
    pending.current = true; setBusy(true); setExecutionError(null);
    try {
      const result = await session.execute(viewModel.command);
      if (!alive.current) return;
      if (result.status !== "rejected") closeDialog();
      else setExecutionError(t(errorCodeToMessageKey("writeRejected")));
    } catch {
      if (alive.current) setExecutionError(t(errorCodeToMessageKey("writeRejected")));
    } finally {pending.current = false; if (alive.current) setBusy(false);}
  };

  const visibleColumnCount = viewModel.preview.rows.reduce(
    (count, row) => Math.max(count, row.length),
    0,
  );

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/25 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) closeDialog();
      }}
    >
      <form
        data-testid="text-to-columns-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
        className="w-full max-w-[720px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          void submit();
        }}
      >
        <h2 id={titleId} className="text-[18px] font-semibold text-gray-900">
          {t("textToColumns.title")}
        </h2>
        <p className="mt-1 text-[12px] text-gray-500">
          {t("textToColumns.description", { range: viewModel.sourceRangeLabel })}
        </p>

        <div className="mt-4 grid gap-3 sm:grid-cols-[1fr_1fr]">
          <section className="rounded-xl border border-gray-200 p-3">
            <h3 className="text-[12px] font-semibold uppercase tracking-wide text-gray-500">
              {t("textToColumns.splitOptions")}
            </h3>
            <div className="mt-2 grid grid-cols-2 gap-3">
              <label className="text-[12px] font-medium text-gray-700">
                {t("textToColumns.delimiter")}
                <select
                  ref={delimiterRef}
                  data-testid="text-to-columns-delimiter"
                  className="mt-1 h-9 w-full rounded-lg border border-gray-300 bg-white px-2 text-[13px] outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/20"
                  value={delimiterPreset}
                  onChange={(event) => {
                    const preset = event.target.value as DelimiterPreset;
                    setDelimiterPreset(preset);
                    updateDraft({
                      delimiter: preset === "custom"
                        ? (getDelimiterPreset(draft.delimiter) === "custom" ? draft.delimiter : "")
                        : DELIMITER_VALUES[preset],
                    });
                  }}
                >
                  <option value="comma">{t("textToColumns.delimiter.comma")}</option>
                  <option value="tab">{t("textToColumns.delimiter.tab")}</option>
                  <option value="semicolon">{t("textToColumns.delimiter.semicolon")}</option>
                  <option value="space">{t("textToColumns.delimiter.space")}</option>
                  <option value="custom">{t("textToColumns.delimiter.custom")}</option>
                </select>
              </label>

              <label className="text-[12px] font-medium text-gray-700">
                {t("textToColumns.quote")}
                <select
                  data-testid="text-to-columns-quote"
                  className="mt-1 h-9 w-full rounded-lg border border-gray-300 bg-white px-2 text-[13px] outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/20"
                  value={draft.quote}
                  onChange={(event) => updateDraft({
                    quote: event.target.value as SpreadsheetTextToColumnsQuote,
                  })}
                >
                  {(Object.keys(QUOTE_LABEL_KEYS) as SpreadsheetTextToColumnsQuote[]).map((quote) => (
                    <option key={quote} value={quote}>{t(QUOTE_LABEL_KEYS[quote])}</option>
                  ))}
                </select>
              </label>
            </div>
            {delimiterPreset === "custom" ? (
              <label className="mt-3 block text-[12px] font-medium text-gray-700">
                {t("textToColumns.customDelimiter")}
                <input
                  data-testid="text-to-columns-custom-delimiter"
                  className="mt-1 h-9 w-full rounded-lg border border-gray-300 px-2 text-[13px] outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/20"
                  value={draft.delimiter}
                  maxLength={2}
                  onChange={(event) => updateDraft({ delimiter: event.target.value })}
                />
              </label>
            ) : null}
          </section>

          <section className="rounded-xl border border-gray-200 p-3">
            <h3 className="text-[12px] font-semibold uppercase tracking-wide text-gray-500">
              {t("textToColumns.destination")}
            </h3>
            <div className="mt-2 grid grid-cols-[1fr_110px] gap-3">
              <label className="text-[12px] font-medium text-gray-700">
                {t("textToColumns.worksheet")}
                <select
                  data-testid="text-to-columns-destination-sheet"
                  className="mt-1 h-9 w-full rounded-lg border border-gray-300 bg-white px-2 text-[13px] outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/20"
                  value={draft.destination.sheetId}
                  onChange={(event) => updateDraft({
                    destination: { ...draft.destination, sheetId: event.target.value },
                  })}
                >
                  {viewModel.destinationSheets.map((sheet) => (
                    <option key={sheet.id} value={sheet.id}>{sheet.name}</option>
                  ))}
                </select>
              </label>
              <label className="text-[12px] font-medium text-gray-700">
                {t("textToColumns.startingCell")}
                <input
                  data-testid="text-to-columns-destination-anchor"
                  className="mt-1 h-9 w-full rounded-lg border border-gray-300 px-2 text-[13px] uppercase outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/20"
                  value={draft.destination.anchor}
                  onChange={(event) => updateDraft({
                    destination: { ...draft.destination, anchor: event.target.value },
                  })}
                />
              </label>
            </div>
            <div className="mt-3 rounded-lg bg-gray-50 px-3 py-2 text-[12px] text-gray-600">
              <span className="font-medium text-gray-700">{t("textToColumns.outputRange")}:</span>{" "}
              <span data-testid="text-to-columns-output-range">
                {viewModel.destinationRangeLabel || t("textToColumns.outputUnavailable")}
              </span>
            </div>
          </section>
        </div>

        <section className="mt-3 overflow-hidden rounded-xl border border-gray-200">
          <div className="flex items-center justify-between border-b border-gray-200 bg-gray-50 px-3 py-2">
            <h3 className="text-[12px] font-semibold uppercase tracking-wide text-gray-500">
              {t("textToColumns.preview")}
            </h3>
            <span className="text-[11px] text-gray-500">
              {t("textToColumns.previewSummary", {
                columns: viewModel.preview.columnCount,
                rows: viewModel.preview.rowCount,
              })}
            </span>
          </div>
          <div className="max-h-[210px] overflow-auto" data-testid="text-to-columns-preview">
            {viewModel.preview.rows.length > 0 ? (
              <table className="min-w-full border-collapse text-[12px]">
                <thead>
                  <tr>
                    {Array.from({ length: visibleColumnCount }, (_, index) => (
                      <th
                        key={index}
                        scope="col"
                        className="min-w-[120px] border-b border-r border-gray-200 bg-white px-2 py-1.5 text-left font-medium text-gray-500"
                      >
                        {t("textToColumns.previewColumn", { column: index + 1 })}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {viewModel.preview.rows.map((row, rowIndex) => (
                    <tr key={rowIndex}>
                      {Array.from({ length: visibleColumnCount }, (_, colIndex) => (
                        <td
                          key={colIndex}
                          className="max-w-[220px] truncate border-b border-r border-gray-100 px-2 py-1.5 text-gray-800"
                          title={row[colIndex] ?? ""}
                        >
                          {row[colIndex] ?? ""}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            ) : (
              <p className="px-3 py-6 text-center text-[12px] text-gray-500">
                {t("textToColumns.previewUnavailable")}
              </p>
            )}
          </div>
          {viewModel.preview.rowsTruncated || viewModel.preview.columnsTruncated ? (
            <p className="border-t border-gray-100 bg-gray-50 px-3 py-1.5 text-[11px] text-gray-500">
              {t("textToColumns.previewTruncated", {
                columns: visibleColumnCount,
                rows: viewModel.preview.rows.length,
              })}
            </p>
          ) : null}
        </section>

        {viewModel.overwriteCount > 0 ? (
          <label className="mt-3 flex cursor-pointer items-start gap-2 rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-[12px] text-amber-900">
            <input
              data-testid="text-to-columns-allow-overwrite"
              className="mt-0.5"
              type="checkbox"
              checked={draft.allowOverwrite}
              onChange={(event) => updateDraft({ allowOverwrite: event.target.checked })}
            />
            <span>
              {t("textToColumns.overwriteConfirmation", {
                cell: viewModel.overwriteFirstCellLabel ?? "",
                count: viewModel.overwriteCount,
              })}
            </span>
          </label>
        ) : null}

        {viewModel.errorCode && viewModel.errorCode !== "overwriteRequired" ? (
          <p role="alert" className="mt-3 rounded-lg bg-red-50 px-3 py-2 text-[12px] text-red-700">
            {t(errorCodeToMessageKey(viewModel.errorCode), {
              cell: viewModel.errorRowLabel ?? "",
            })}
          </p>
        ) : null}
        {executionError ? (
          <p role="alert" className="mt-3 rounded-lg bg-red-50 px-3 py-2 text-[12px] text-red-700">
            {executionError}
          </p>
        ) : null}

        <div className="mt-5 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
            onClick={closeDialog}
          >
            {t("textToColumns.cancel")}
          </button>
          <button
            data-testid="text-to-columns-apply"
            type="submit"
            disabled={busy || !viewModel.canApply}
            className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800 disabled:cursor-not-allowed disabled:bg-gray-300"
          >
            {t("textToColumns.apply")}
          </button>
        </div>
      </form>
    </div>
  );
}
