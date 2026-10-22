import {useEffect, useMemo, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookSlicerEditorReadModel, type WorkbookSession, type WorkbookSlicerEditorCommand} from "./spreadsheet-ui-session";
import {Button} from "./kit/Button";
import {Checkbox} from "./kit/Checkbox";
import {Field} from "./kit/Field";
import {InlineError} from "./kit/InlineError";
import {TextInput} from "./kit/inputs";
import {PanelSection, PanelShell} from "./kit/PanelShell";
import {UiLanguageProvider, useUiStrings} from "./kit/ui-language";
import {useCommitField, useDraftBase} from "./kit/use-commit-field";
import type {DisplayLanguageSetting} from "./display-language";
import {createPanelCommandQueue} from "./panel-command-queue";

type Model = NonNullable<ReturnType<typeof getWorkbookSlicerEditorReadModel>>;

/** The slicer's name: a live commit field (Enter or blur renames, Escape reverts) against the revision it was edited on. */
function SlicerNameField({model, commit}: {model: Model; commit(command: WorkbookSlicerEditorCommand): Promise<unknown>}) {
  const {t} = useUiStrings();
  const field = useCommitField({value: model.name, format: name => name, parse: name => ({ok: true, value: name}),
    commit: (name: string): unknown => {const target = base ?? model.target; return target ? commit({...target, edit: {kind: "rename", name}}) : false;},
    failureMessage: t("inspector.commitFailed")});
  const base: Model["target"] = useDraftBase(field.dirty, model.target);
  return <Field label={t("inspector.name")} error={field.error}><TextInput {...field.inputProps} data-testid="workbook-slicer-name" /></Field>;
}

/** Live slicer panel (docs/ui-shell.md, "Apply semantics"): each change is one command; there is no Apply. */
export function WorkbookSlicerEditorPanel({session, objectId, displayLanguage, onClose, onTargetLost = onClose, onCollapse = onClose}: {
  session: WorkbookSession; objectId: string; displayLanguage?: DisplayLanguageSetting; onClose(): void;
  /** The slicer is gone (deleted, removed by undo, or its sheet hidden). Defaults to `onClose`. */
  onTargetLost?(): void;
  onCollapse?(): void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const owner = useMemo(() => ({session, objectId}), [session, objectId]), active = useRef<typeof owner | null>(owner); active.current = owner;
  const busy = useRef<typeof owner | null>(null), close = useRef(onClose), lost = useRef(onTargetLost);
  const queue = useMemo(() => createPanelCommandQueue(() => session.snapshot().workbook.revision), [owner]);
  close.current = onClose; lost.current = onTargetLost;
  const [pending, setPending] = useState<typeof owner | null>(null), [failure, setFailure] = useState<{owner: typeof owner; message: string}>();
  useEffect(() => {active.current = owner; return () => {if (active.current === owner) active.current = null;};}, [owner]);
  let model: ReturnType<typeof getWorkbookSlicerEditorReadModel> = null, readError: string | null = null;
  try {model = getWorkbookSlicerEditorReadModel(snapshot, objectId);} catch (error) {readError = error instanceof Error ? error.message : String(error);}
  const gone = !readError && (!model || !snapshot.workbook.sheets.some(sheet => sheet.id === model!.sheetId && sheet.visibility === "visible"));
  // Another sheet became active: the panel closes like a switch (a valid draft commits first; the slicer still exists).
  const offSheet = !gone && !!model && model.sheetId !== snapshot.activeSheetId;
  useEffect(() => {if (gone) lost.current();}, [owner, gone]);
  useEffect(() => {if (offSheet) close.current();}, [owner, offSheet]);
  /**
   * `strict` (commit fields): a rejection throws, so the field keeps its draft and shows the message inline. A field
   * commit (on blur) does not take the busy lock, so the click that blurred the field is not dropped.
   */
  const run = async (command: WorkbookSlicerEditorCommand | null, strict = false) => {
    if (!command || active.current !== owner) return false;
    if (!strict && busy.current === owner) return false;
    if (!strict) {busy.current = owner; setPending(owner);}
    setFailure(undefined);
    try {
      const result = await queue(command, next => session.execute(next));
      if (active.current !== owner) return false;
      if (result.status === "rejected" && result.code !== "canceled") {
        if (strict) throw new Error(result.message);
        setFailure({owner, message: result.message});
        return false;
      }
      if (command.edit.kind === "delete") close.current();
      return result.status === "committed";
    } catch (error) {
      if (strict) throw error;
      if (active.current === owner) setFailure({owner, message: error instanceof Error ? error.message : String(error)});
      return false;
    } finally {if (!strict && active.current === owner) {busy.current = null; setPending(null);}}
  };
  if (gone) return null;
  return <UiLanguageProvider displayLanguage={displayLanguage}><SlicerPanelBody model={model} readError={readError}
    failure={failure?.owner === owner ? failure.message : undefined} pending={pending === owner} sheetName={model
      ? snapshot.workbook.sheets.find(sheet => sheet.id === model!.sheetId)?.name ?? model.sheetId : ""}
    run={run} onClose={onClose} onCollapse={onCollapse} key={objectId} /></UiLanguageProvider>;
}

function SlicerPanelBody({model, readError, failure, pending, sheetName, run, onClose, onCollapse}: {
  model: Model | null; readError: string | null; failure?: string; pending: boolean; sheetName: string;
  run(command: WorkbookSlicerEditorCommand | null, strict?: boolean): Promise<boolean>; onClose(): void; onCollapse(): void;
}) {
  const {t} = useUiStrings(), title = t("slicer.reportConnections");
  return <PanelShell label={title} title={title} testId="workbook-slicer-editor" busy={pending}
    target={model ? t("inspector.target", {name: model.name, sheet: sheetName}) : undefined} onClose={onClose} onCollapse={onCollapse}
    alerts={readError || failure ? <InlineError className="px-3 py-2">{readError ?? failure}</InlineError> : null}>
    {model ? <fieldset disabled={!model.enabled} className="flex min-h-0 flex-1 flex-col gap-4 overflow-y-auto p-3">
      {/* The name field stays enabled while a command runs, so Enter keeps focus in it. */}
      <SlicerNameField model={model} commit={command => run(command, true)} />
      <fieldset disabled={pending} className="flex flex-col gap-4">
      <PanelSection title={title}>
        {model.connections.map(connection => <Checkbox key={connection.id} checked={connection.connected} disabled={!connection.command}
          data-testid={`workbook-slicer-connection-${connection.id}`} onChange={() => {void run(connection.command);}}
          label={<>{connection.name} <span className="text-fg-muted">({connection.sheetName})</span></>} />)}
      </PanelSection>
      <Button variant="danger-subtle" className="self-start" disabled={!model.deleteCommand}
        onClick={() => {void run(model.deleteCommand);}}>{t("menu.delete")}</Button>
      </fieldset>
    </fieldset> : null}
  </PanelShell>;
}
