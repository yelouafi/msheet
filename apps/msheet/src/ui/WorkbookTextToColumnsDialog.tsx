import {useRef, useState, useSyncExternalStore} from "react";
import {formatCellRange, getWorkbookTextToColumnsReadModel, type WorkbookSession, type WorkbookTextToColumnsInput, type WorkbookTextToColumnsError,
  type SpreadsheetTextToColumnsQuote} from "./spreadsheet-ui-session";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {Checkbox} from "./kit/Checkbox";
import {Field} from "./kit/Field";
import {Select, TextInput} from "./kit/inputs";
import {InlineError} from "./kit/InlineError";
import {useSessionSubmit} from "./kit/use-session-submit";
import {ReferenceField} from "./controls/ReferenceField";
import {useReferencePickField} from "./controls/use-reference-pick-field";
import {useModalPickCollapse} from "./surface-modal-host";

interface TextToColumnsDialogProps {
  session: WorkbookSession;
  displayLanguage?: DisplayLanguageSetting;
  onClose: () => void;
  returnFocusToGrid: () => void;
}

type DelimiterPreset = "comma" | "tab" | "semicolon" | "pipe" | "space" | "custom";

const DELIMITER_VALUES = {
  comma: ",",
  tab: "\t",
  semicolon: ";",
  pipe: "|",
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

const sectionHeading = "text-caption font-semibold uppercase tracking-wide text-fg-muted";

export function WorkbookTextToColumnsDialog({ session, displayLanguage, onClose, returnFocusToGrid }: TextToColumnsDialogProps) {
  const {t} = getUiStrings(displayLanguage);
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const dialog = useRef<ModalDialogHandle>(null), closed = useRef(false);
  const delimiterRef = useRef<HTMLSelectElement>(null);
  const [initial] = useState(() => getWorkbookTextToColumnsReadModel(snapshot));
  const [draft, setDraft] = useState<WorkbookTextToColumnsInput>(initial.input);
  const [delimiterPreset, setDelimiterPreset] = useState<DelimiterPreset>(
    getDelimiterPreset(initial.input.delimiter),
  );
  const submission = useSessionSubmit({toError: () => t(errorCodeToMessageKey("writeRejected"))});
  const {busy, error: executionError, setError: setExecutionError} = submission;
  // The destination picks on its own sheet only (owner sheet until Excel is probed); a dragged range gives its top-left
  // starting cell (Excel). The source follows the selection,
  // which the pick moves until it restores it: while picking the model computed before the pick stands.
  const pick = useReferencePickField({picker: session, targetId: "textToColumns:destination", mode: "range", allowMultiple: false,
    sheetPolicy: "owner", ownerSheetId: draft.destination.sheetId, isTopmost: () => dialog.current?.isTopmost() ?? true,
    onCommit: (result) => updateDraft({destination: {...draft.destination, anchor: formatCellRange({start: result.ranges[0].start, end: result.ranges[0].start})}})});
  const collapsed = useModalPickCollapse("textToColumns", pick.picking);
  const lastViewModel = useRef<ReturnType<typeof getWorkbookTextToColumnsReadModel> | null>(null);
  const viewModel = pick.picking && lastViewModel.current ? lastViewModel.current : getWorkbookTextToColumnsReadModel(snapshot, draft);
  lastViewModel.current = viewModel;

  const updateDraft = (patch: Partial<WorkbookTextToColumnsInput>) => {
    setExecutionError(undefined);
    setDraft((current) => ({
      ...current,
      ...patch,
      ...(patch.destination
        ? { destination: { ...current.destination, ...patch.destination } }
        : {}),
      ...(patch.allowOverwrite === undefined ? { allowOverwrite: false } : {}),
    }));
  };

  // Cancel and Escape close at any time; a split still running then has no visible result here.
  const submit = async () => {
    if (closed.current || !viewModel.canApply || !viewModel.command) return;
    const command = viewModel.command;
    const result = await submission.run(() => session.execute(command));
    if (!result || closed.current) return;
    if (result.status !== "rejected") dialog.current?.close();
    else setExecutionError(t(errorCodeToMessageKey("writeRejected")));
  };

  const anchorField = (
    <ReferenceField
      pick={pick}
      label={t("textToColumns.startingCell")}
      inputTestId="text-to-columns-destination-anchor"
      inputClassName="uppercase"
      value={draft.destination.anchor}
      readOnly={pick.picking}
      pickLabel={t("referenceField.pick")}
      doneLabel={t("referenceField.done")}
      size="sm"
      onValueChange={(value) => updateDraft({destination: {...draft.destination, anchor: value}})}
    />
  );

  const visibleColumnCount = viewModel.preview.rows.reduce(
    (count, row) => Math.max(count, row.length),
    0,
  );

  return (
    <ModalDialog
      ref={dialog}
      testId="text-to-columns-dialog"
      size="xl"
      title={t("textToColumns.title")}
      description={collapsed ? undefined : t("textToColumns.description", { range: viewModel.sourceRangeLabel })}
      collapsed={collapsed}
      initialFocusRef={delimiterRef}
      onClose={() => {closed.current = true; onClose();}}
      onReturnFocus={returnFocusToGrid}
      onSubmit={() => {if (!pick.picking) void submit();}}
      footer={<>
        <Button onClick={() => dialog.current?.close()}>{t("textToColumns.cancel")}</Button>
        <Button data-testid="text-to-columns-apply" type="submit" variant="primary" disabled={busy || !viewModel.canApply}>
          {t("textToColumns.apply")}
        </Button>
      </>}
    >
      {collapsed ? <div className="mt-3">{anchorField}</div> : <>
      <div className="mt-4 grid gap-3 sm:grid-cols-[1fr_1fr]">
        <section className="rounded-dialog border border-border p-3">
          <h3 className={sectionHeading}>{t("textToColumns.splitOptions")}</h3>
          <div className="mt-2 grid grid-cols-2 gap-3">
            <Field label={t("textToColumns.delimiter")}>
              <Select
                ref={delimiterRef}
                data-testid="text-to-columns-delimiter"
                className="w-full"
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
                <option value="pipe">{t("textToColumns.delimiter.pipe")}</option>
                <option value="space">{t("textToColumns.delimiter.space")}</option>
                <option value="custom">{t("textToColumns.delimiter.custom")}</option>
              </Select>
            </Field>

            <Field label={t("textToColumns.quote")}>
              <Select
                data-testid="text-to-columns-quote"
                className="w-full"
                value={draft.quote}
                onChange={(event) => updateDraft({
                  quote: event.target.value as SpreadsheetTextToColumnsQuote,
                })}
              >
                {(Object.keys(QUOTE_LABEL_KEYS) as SpreadsheetTextToColumnsQuote[]).map((quote) => (
                  <option key={quote} value={quote}>{t(QUOTE_LABEL_KEYS[quote])}</option>
                ))}
              </Select>
            </Field>
          </div>
          {delimiterPreset === "custom" ? (
            <Field className="mt-3" label={t("textToColumns.customDelimiter")}>
              <TextInput
                data-testid="text-to-columns-custom-delimiter"
                className="w-full"
                value={draft.delimiter}
                maxLength={2}
                onChange={(event) => updateDraft({ delimiter: event.target.value })}
              />
            </Field>
          ) : null}
        </section>

        <section className="rounded-dialog border border-border p-3">
          <h3 className={sectionHeading}>{t("textToColumns.destination")}</h3>
          <div className="mt-2 grid grid-cols-[1fr_150px] gap-3">
            <Field label={t("textToColumns.worksheet")}>
              <Select
                data-testid="text-to-columns-destination-sheet"
                className="w-full"
                value={draft.destination.sheetId}
                onChange={(event) => updateDraft({
                  destination: { ...draft.destination, sheetId: event.target.value },
                })}
              >
                {viewModel.destinationSheets.map((sheet) => (
                  <option key={sheet.id} value={sheet.id}>{sheet.name}</option>
                ))}
              </Select>
            </Field>
            {anchorField}
          </div>
          <div className="mt-3 rounded-control bg-surface-muted px-3 py-2 text-control text-fg-muted">
            <span className="font-medium text-fg-secondary">{t("textToColumns.outputRange")}:</span>{" "}
            <span data-testid="text-to-columns-output-range">
              {viewModel.destinationRangeLabel || t("textToColumns.outputUnavailable")}
            </span>
          </div>
        </section>
      </div>

      <section className="mt-3 overflow-hidden rounded-dialog border border-border">
        <div className="flex items-center justify-between border-b border-border bg-surface-muted px-3 py-2">
          <h3 className={sectionHeading}>{t("textToColumns.preview")}</h3>
          <span className="text-caption text-fg-muted">
            {t("textToColumns.previewSummary", {
              columns: viewModel.preview.columnCount,
              rows: viewModel.preview.rowCount,
            })}
          </span>
        </div>
        <div className="max-h-[210px] overflow-auto" data-testid="text-to-columns-preview">
          {viewModel.preview.rows.length > 0 ? (
            <table className="min-w-full border-collapse text-control">
              <thead>
                <tr>
                  {Array.from({ length: visibleColumnCount }, (_, index) => (
                    <th
                      key={index}
                      scope="col"
                      className="min-w-[120px] border-b border-r border-border bg-surface px-2 py-1.5 text-left font-medium text-fg-muted"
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
                        className="max-w-[220px] truncate border-b border-r border-border px-2 py-1.5 text-fg"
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
            <p className="px-3 py-6 text-center text-control text-fg-muted">
              {t("textToColumns.previewUnavailable")}
            </p>
          )}
        </div>
        {viewModel.preview.rowsTruncated || viewModel.preview.columnsTruncated ? (
          <p className="border-t border-border bg-surface-muted px-3 py-1.5 text-caption text-fg-muted">
            {t("textToColumns.previewTruncated", {
              columns: visibleColumnCount,
              rows: viewModel.preview.rows.length,
            })}
          </p>
        ) : null}
      </section>

      {viewModel.overwriteCount > 0 ? (
        <div className="mt-3 rounded-control border border-warning/30 bg-warning-subtle px-3 py-2">
          <Checkbox
            data-testid="text-to-columns-allow-overwrite"
            className="items-start"
            checked={draft.allowOverwrite}
            onChange={(event) => updateDraft({ allowOverwrite: event.target.checked })}
            label={t("textToColumns.overwriteConfirmation", {
              cell: viewModel.overwriteFirstCellLabel ?? "",
              count: viewModel.overwriteCount,
            })}
          />
        </div>
      ) : null}

      {viewModel.errorCode && viewModel.errorCode !== "overwriteRequired" ? (
        <InlineError className="mt-3 rounded-control bg-danger-subtle px-3 py-2 text-control">
          {t(errorCodeToMessageKey(viewModel.errorCode), {
            cell: viewModel.errorRowLabel ?? "",
          })}
        </InlineError>
      ) : null}
      {executionError ? (
        <InlineError className="mt-3 rounded-control bg-danger-subtle px-3 py-2 text-control">
          {executionError}
        </InlineError>
      ) : null}
      </>}
    </ModalDialog>
  );
}
