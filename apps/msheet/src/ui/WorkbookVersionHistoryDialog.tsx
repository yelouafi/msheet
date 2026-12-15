import {Fragment, useEffect, useMemo, useRef, useState, type KeyboardEvent} from "react";
import {WorkbookLibraryConflict, type WorkbookVersionKey, type WorkbookVersionKind, type WorkbookVersionRecord} from "../browser-persistence/workbook-library";
import {WorkbookRestoreError} from "../browser-persistence/workbook-library-host";
import {getUiStrings} from "./ui-messages";
import {workbookLibraryProblem} from "./workbook-library-problem";
import {formatStoredSize, libraryTimeFormat} from "./workbook-library-rows";
import type {DisplayLanguageSetting} from "./display-language";
import {useMountedRef} from "./use-mounted-ref";
import {DeleteIcon} from "./icons";
import {getWorkbookShortcutLabel} from "./workbook-shortcuts";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Badge} from "./kit/Badge";
import {Button, IconButton} from "./kit/Button";
import {DataTable, DataTableCell, DataTableHead, DataTableHeaderCell, DataTableRow} from "./kit/DataTable";
import {OWN_ESCAPE_ATTRIBUTE} from "./kit/Popover";
import {useSessionSubmit} from "./kit/use-session-submit";

/** The current workbook's version history, as the host provides it. */
export interface WorkbookVersionHistoryControls {
  /** The current workbook's stored version: the snapshot holding it reads "Current" and cannot be restored. */
  readonly currentVersion: number;
  /** The current workbook's name, for "Open as copy". */
  readonly workbookName: string;
  list(): Promise<readonly WorkbookVersionRecord[]>;
  /** `savedAt` is the version's time as the dialog shows it, for the confirmation that follows. */
  restore(key: WorkbookVersionKey, savedAt: string): Promise<void>;
  openAsCopy(key: WorkbookVersionKey, name: string): Promise<void>;
  remove(key: WorkbookVersionKey): Promise<void>;
}

type Translate = ReturnType<typeof getUiStrings>["t"];
const kindLabels: Record<WorkbookVersionKind, "versionHistory.kindManual" | "versionHistory.kindAuto" | "versionHistory.kindBeforeRestore"> =
  {manual: "versionHistory.kindManual", auto: "versionHistory.kindAuto", "before-restore": "versionHistory.kindBeforeRestore"};
const ownEscape = {[OWN_ESCAPE_ATTRIBUTE]: ""};
const keyId = (key: WorkbookVersionKey) => key.join(":");
/** Thrown when the list cannot be read again after an action: the rows shown may be stale. */
const REFRESH_FAILED = Symbol("refreshFailed");
/** Why a version action failed, worded for this dialog: nothing changed in each case. */
function versionProblem(failure: unknown, t: Translate): string {
  if (failure === REFRESH_FAILED) return t("versionHistory.refreshFailed");
  if (failure instanceof WorkbookRestoreError) return failure.reason === "nameConflict" ? t("versionHistory.nameConflict", {sheet: failure.sheetName ?? ""})
    : t(failure.reason === "unopenable" ? "versionHistory.unopenable" : "versionHistory.keepFailed");
  return failure instanceof WorkbookLibraryConflict ? t("versionHistory.conflict") : workbookLibraryProblem(failure, t);
}

/**
 * The current workbook's versions kept in this browser, newest first: restore one or delete one (each after an inline
 * confirmation under its row), or open one as a new workbook. Restoring or opening a copy switches the workspace to the
 * result.
 */
export function WorkbookVersionHistoryDialog({history, displayLanguage, onClose}: {
  history: WorkbookVersionHistoryControls; displayLanguage?: DisplayLanguageSetting; onClose(): void;
}) {
  const {t, language} = getUiStrings(displayLanguage);
  const [versions, setVersions] = useState<readonly WorkbookVersionRecord[]>(), [confirming, setConfirming] = useState<{id: string; action: "restore" | "delete"}>();
  // Once the list cannot be read again, its rows may be stale: they stay shown without actions.
  const [stale, setStale] = useState(false);
  const mounted = useMountedRef(), dialog = useRef<ModalDialogHandle>(null), close = useRef<HTMLButtonElement>(null);
  const submission = useSessionSubmit({toError: (failure: unknown) => versionProblem(failure, t)}), {busy, error, setError} = submission;
  const formatTime = useMemo(() => libraryTimeFormat(language, {seconds: true}), [language]);
  const formatName = useMemo(() => libraryTimeFormat(language), [language]);
  const refresh = () => history.list().then(next => {if (mounted.current) setVersions(next);});
  useEffect(() => {void refresh().catch(failure => {if (mounted.current) {setVersions([]); setError(versionProblem(failure, t));}});}, []);
  // The list is read again after every action, failed or not; a failed read is reported unless the action failed.
  const run = (handler: () => Promise<void>) => void submission.run(async () => {
    let done = false;
    try {await handler(); done = true;}
    finally {
      if (mounted.current) {
        setConfirming(undefined);
        await refresh().catch(() => {if (mounted.current) setStale(true); if (done) throw REFRESH_FAILED;});
      }
    }
  });
  // A confirmation's Cancel takes focus once when it opens; cancelling returns focus to the button that opened it.
  const focusCancel = useRef(false), opener = useRef<HTMLElement | null>(null);
  const confirm = (id: string, action: "restore" | "delete", from: HTMLElement) => {
    setError(undefined); focusCancel.current = true; opener.current = from; setConfirming({id, action});
  };
  const cancel = () => {setConfirming(undefined); opener.current?.focus();};
  const cancelOnEscape = (event: KeyboardEvent<HTMLElement>) => {
    if (event.key === "Escape" && !event.nativeEvent.isComposing) {event.preventDefault(); cancel();}
  };
  const undoShortcut = getWorkbookShortcutLabel("undo") ?? "Ctrl+Z", idle = !busy && !stale;
  return <ModalDialog ref={dialog} testId="workbook-version-history" size="xl" busy={busy} title={t("versionHistory.title")}
    description={t("versionHistory.description")} initialFocusRef={close} canClose={() => !submission.isBusy()} onClose={onClose}
    footer={<Button ref={close} disabled={busy} onClick={() => dialog.current?.close()}>{t("library.close")}</Button>}>
    {error ? <p role="alert" className="my-3 rounded-control bg-danger-subtle p-3 text-control text-danger">{error}</p> : null}
    {!versions ? <p className="my-4 text-control text-fg-muted">{t("versionHistory.loading")}</p>
      : !versions.length ? <p data-testid="version-history-empty" className="my-4 text-control text-fg-muted">{t("versionHistory.empty")}</p>
      : <DataTable label={t("versionHistory.title")} testId="version-history-table" className="my-4">
        <DataTableHead>
          <DataTableHeaderCell>{t("versionHistory.columnSaved")}</DataTableHeaderCell>
          <DataTableHeaderCell>{t("versionHistory.columnKind")}</DataTableHeaderCell>
          <DataTableHeaderCell className="w-px" numeric>{t("library.columnSize")}</DataTableHeaderCell>
          <DataTableHeaderCell className="w-px" hideLabel>{t("library.columnActions")}</DataTableHeaderCell>
        </DataTableHead>
        <tbody>{versions.map(record => {
          const id = keyId(record.key), date = formatTime(record.savedAt), current = record.version === history.currentVersion;
          const action = confirming?.id === id ? confirming.action : undefined;
          return <Fragment key={id}>
            <DataTableRow data-testid="version-history-row" data-confirming={action ? "true" : undefined} className={action ? "bg-accent-subtle" : undefined}>
              <DataTableCell className="whitespace-nowrap"><div className="flex items-center gap-2">
                <span data-testid="version-history-saved">{date}</span>{current ? <Badge tone="accent">{t("library.current")}</Badge> : null}
              </div></DataTableCell>
              <DataTableCell data-testid="version-history-kind" className="whitespace-nowrap">{t(kindLabels[record.kind])}</DataTableCell>
              <DataTableCell numeric className="whitespace-nowrap">{formatStoredSize(record.size, language)}</DataTableCell>
              <DataTableCell className="whitespace-nowrap"><div className="flex items-center justify-end gap-1">
                <Button size="sm" disabled={!idle || current} title={current ? t("versionHistory.currentHint") : undefined}
                  onClick={event => confirm(id, "restore", event.currentTarget)}>{t("versionHistory.restore")}</Button>
                <Button size="sm" disabled={!idle}
                  onClick={() => run(() => history.openAsCopy(record.key, t("versionHistory.copyName", {name: history.workbookName, date: formatName(record.savedAt)})))}>
                  {t("versionHistory.openAsCopy")}</Button>
                <IconButton size="sm" label={t("versionHistory.deleteVersion", {date})} disabled={!idle}
                  onClick={event => confirm(id, "delete", event.currentTarget)}><DeleteIcon /></IconButton>
              </div></DataTableCell>
            </DataTableRow>
            {action ? <DataTableRow data-testid="version-history-confirmation" className="bg-accent-subtle"><DataTableCell colSpan={4}>
              <div className="flex flex-wrap items-center gap-2" {...ownEscape} onKeyDown={cancelOnEscape}>
                <p className="mr-auto">{action === "restore" ? t("versionHistory.restoreConfirm", {date, shortcut: undoShortcut}) : t("versionHistory.deleteConfirm", {date})}</p>
                <Button variant={action === "restore" ? "primary" : "danger"} size="sm" disabled={busy}
                  onClick={() => run(() => action === "restore" ? history.restore(record.key, date) : history.remove(record.key))}>
                  {t(action === "restore" ? "versionHistory.restore" : "library.delete")}</Button>
                <Button ref={node => {if (node && focusCancel.current) {focusCancel.current = false; node.focus();}}} size="sm" disabled={busy} onClick={cancel}>{t("library.cancel")}</Button>
              </div>
            </DataTableCell></DataTableRow> : null}
          </Fragment>;
        })}</tbody>
      </DataTable>}
  </ModalDialog>;
}
