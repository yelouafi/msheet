import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import type {
  NamedRangeErrorCode,
  NamedRangeItemReadModel,
} from "./spreadsheet-ui-session";
import { ReferenceSelector } from "./ReferenceSelector";
import { useReferencePickerInteractions } from "./use-reference-picker-interactions";
import { ModalDialog, type ModalDialogHandle } from "./kit/ModalDialog";
import { Button, IconButton } from "./kit/Button";
import { Field } from "./kit/Field";
import { Select, TextInput } from "./kit/inputs";
import { useSessionSubmit } from "./kit/use-session-submit";
import type {UiMessageKey} from "./ui-messages";
import type {NamedRangeCommand} from "./spreadsheet-ui-session";

type CommandResult = {readonly ok: true; readonly id?: string; readonly revision?: number} | {readonly ok: false; readonly code: string};
export interface NamedRangeManagerViewProps<TSelection> {
  onClose: () => void;
  returnFocusToGrid: () => void;
  t: (key: UiMessageKey) => string;
  model: {
    actions: {
      captureSelection: () => TSelection;
      restoreSelection: (snapshot: TSelection) => void;
      dispatchCommand: (command: NamedRangeCommand, expectedRevision?: number) => CommandResult | Promise<CommandResult>;
    };
    viewModel: {
      enabled?: boolean;
      revision?: number;
      items: readonly NamedRangeItemReadModel[];
      sheets: readonly {readonly id: string; readonly name: string}[];
      selectionReference: string;
    };
  };
}

type ScopeDraft = "workbook" | `worksheet:${string}`;
type NameFilter = "all" | "errors" | "noErrors" | "worksheet" | "workbook" | "defined" | "tables";
type NameSort = "name" | "value" | "scope" | "reference" | "comment";

const ERROR_KEYS: Record<NamedRangeErrorCode, UiMessageKey> = {
  commentTooLong: "namedRanges.error.commentTooLong",
  duplicateName: "namedRanges.error.duplicateName",
  emptyName: "namedRanges.error.emptyName",
  emptyReference: "namedRanges.error.emptyReference",
  generatedRange: "namedRanges.error.generatedRange",
  invalidName: "namedRanges.error.invalidName",
  invalidReference: "namedRanges.error.invalidReference",
  notFound: "namedRanges.error.notFound",
  scopeChangeNotAllowed: "namedRanges.error.scopeChangeNotAllowed",
  tableNameConflict: "namedRanges.error.tableNameConflict",
  unknownSheet: "namedRanges.error.unknownSheet",
};

function getScopeDraft(item: NamedRangeItemReadModel): ScopeDraft {
  return item.scope.kind === "worksheet"
    ? `worksheet:${item.scope.sheetId}`
    : "workbook";
}

export function NamedRangeManagerView<TSelection>({onClose, returnFocusToGrid, t, model}: NamedRangeManagerViewProps<TSelection>) {
  const {actions, viewModel} = model;
  const [draftRevision, setDraftRevision] = useState(viewModel.revision);
  const dialog = useRef<ModalDialogHandle>(null);
  const submission = useSessionSubmit<string>({toError: () => "operationFailed"});
  const {busy, setError: setSubmissionError} = submission;
  const error = submission.error ?? null;
  const setError = useCallback((code: string | null) => setSubmissionError(code ?? undefined), [setSubmissionError]);
  const dispatch = async (command: NamedRangeCommand, complete: (result: Extract<CommandResult, {ok: true}>) => void) => {
    const result = await submission.run(() => actions.dispatchCommand(command, draftRevision));
    if (!result) return;
    if (!result.ok) setError(result.code);
    else {complete(result); if (result.revision !== undefined) setDraftRevision(result.revision);}
  };
  const [selectedId, setSelectedId] = useState<string | null>(viewModel.items[0]?.id ?? null);
  const [selectedIds, setSelectedIds] = useState<Set<string>>(
    () => new Set(viewModel.items[0] ? [viewModel.items[0].id] : []),
  );
  const [filter, setFilter] = useState<NameFilter>("all");
  const [sort, setSort] = useState<NameSort>("name");
  const [sortAscending, setSortAscending] = useState(true);
  const selected = useMemo(
    () => viewModel.items.find((item) => item.id === selectedId) ?? null,
    [selectedId, viewModel.items],
  );
  const [creating, setCreating] = useState(viewModel.items.length === 0);
  const [name, setName] = useState(selected?.name ?? "");
  const [reference, setReference] = useState(
    selected?.reference ?? viewModel.selectionReference,
  );
  const [comment, setComment] = useState(selected?.comment ?? "");
  const [scope, setScope] = useState<ScopeDraft>(
    selected ? getScopeDraft(selected) : "workbook",
  );

  const [rangePicking, setRangePicking] = useState(false);
  const selectionBeforePickRef = useRef<ReturnType<typeof actions.captureSelection> | null>(null);
  const referenceBeforePickRef = useRef<string | null>(null);
  const selectionBaselineRef = useRef<string | null>(null);
  const selectionChangedDuringPickRef = useRef(false);
  const rangePickingRef = useRef(false);
  const nameInputRef = useRef<HTMLInputElement>(null);
  const definitionEditable = selected ? selected.definitionEditable : true;
  const visibleItems = useMemo(() => viewModel.items
    .filter((item) => {
      switch (filter) {
        case "errors": return item.hasError;
        case "noErrors": return !item.hasError;
        case "worksheet": return item.scope.kind === "worksheet";
        case "workbook": return item.scope.kind === "workbook";
        case "defined": return item.kind === "definedName";
        case "tables": return item.kind === "tableName";
        case "all": return true;
      }
    })
    .sort((left, right) => {
      const leftValue = sort === "scope"
        ? left.scope.kind === "workbook" ? "" : left.scopeSheetName ?? ""
        : sort === "reference" ? left.reference
          : sort === "comment" ? left.comment
            : sort === "value" ? left.value
              : left.name;
      const rightValue = sort === "scope"
        ? right.scope.kind === "workbook" ? "" : right.scopeSheetName ?? ""
        : sort === "reference" ? right.reference
          : sort === "comment" ? right.comment
            : sort === "value" ? right.value
              : right.name;
      const compared = leftValue.localeCompare(rightValue, undefined, {
        numeric: true,
        sensitivity: "base",
      });
      return sortAscending ? compared : -compared;
    }), [filter, sort, sortAscending, viewModel.items]);
  const hasRemovableSelection = [...selectedIds].some((id) => (
    viewModel.items.find((item) => item.id === id)?.removable
  ));

  const setSortColumn = (nextSort: NameSort) => {
    if (sort === nextSort) setSortAscending((current) => !current);
    else {
      setSort(nextSort);
      setSortAscending(true);
    }
  };

  /** Cancel, Escape and a successful Go to close through ModalDialog, which returns focus to the grid afterwards. */
  const close = () => dialog.current?.close();

  const restoreSelectionBeforePick = useCallback(() => {
    const snapshot = selectionBeforePickRef.current;
    selectionBeforePickRef.current = null;
    if (snapshot) actions.restoreSelection(snapshot);
  }, [actions]);

  const stopRangePicking = useCallback(() => {
    rangePickingRef.current = false;
    referenceBeforePickRef.current = null;
    selectionBaselineRef.current = null;
    selectionChangedDuringPickRef.current = false;
    setRangePicking(false);
  }, []);

  const cancelRangePicking = useCallback(() => {
    if (referenceBeforePickRef.current !== null) {
      setReference(referenceBeforePickRef.current);
    }
    stopRangePicking();
    restoreSelectionBeforePick();
  }, [restoreSelectionBeforePick, stopRangePicking]);

  const commitRangePicking = useCallback(() => {
    if (!rangePickingRef.current) return;
    if (
      viewModel.selectionReference
      && selectionChangedDuringPickRef.current
    ) {
      setReference(viewModel.selectionReference);
      setError(null);
    }
    stopRangePicking();
    restoreSelectionBeforePick();
  }, [restoreSelectionBeforePick, setError, stopRangePicking, viewModel.selectionReference]);

  const startRangePicking = useCallback(() => {
    selectionBeforePickRef.current = actions.captureSelection();
    referenceBeforePickRef.current = reference;
    selectionBaselineRef.current = viewModel.selectionReference;
    selectionChangedDuringPickRef.current = false;
    rangePickingRef.current = true;
    setError(null);
    setRangePicking(true);
  }, [actions, reference, setError, viewModel.selectionReference]);

  useReferencePickerInteractions({
    active: rangePicking,
    onCancel: cancelRangePicking,
    isTopmost: () => dialog.current?.isTopmost() ?? true,
  });

  useEffect(() => () => {
    if (!rangePickingRef.current) return;
    rangePickingRef.current = false;
    restoreSelectionBeforePick();
  }, [restoreSelectionBeforePick]);


  useEffect(() => {
    if (
      !rangePicking
      || !viewModel.selectionReference
    ) return;
    if (viewModel.selectionReference !== selectionBaselineRef.current) {
      selectionChangedDuringPickRef.current = true;
    }
    if (!selectionChangedDuringPickRef.current) return;
    setReference(viewModel.selectionReference);
    setError(null);
  }, [rangePicking, setError, viewModel.selectionReference]);

  const loadItem = (item: NamedRangeItemReadModel) => {
    setDraftRevision(viewModel.revision);
    setSelectedId(item.id);
    setCreating(false);
    setName(item.name);
    setReference(item.reference);
    setComment(item.comment);
    setScope(getScopeDraft(item));
    setError(null);
  };

  const startCreate = () => {
    setDraftRevision(viewModel.revision);
    setSelectedId(null);
    setSelectedIds(new Set());
    setCreating(true);
    setName("");
    setReference(viewModel.selectionReference);
    setComment("");
    setScope("workbook");
    setError(null);
    requestAnimationFrame(() => nameInputRef.current?.focus());
  };

  const parseScope = () => scope === "workbook"
    ? { kind: "workbook" as const }
    : { kind: "worksheet" as const, sheetId: scope.slice("worksheet:".length) };

  const save = () => {
    void dispatch(selected?.kind === "tableName"
      ? {
          kind: "renameTableName",
          id: selected.id,
          name,
        }
      : creating || !selected
      ? {
          kind: "createNamedRange",
          name,
          reference,
          scope: parseScope(),
          comment,
        }
      : {
          kind: "updateNamedRange",
          id: selected.id,
          name,
          reference,
          scope: parseScope(),
          comment,
        }, (result) => {
      setCreating(false);
      if (result.id) {setSelectedId(result.id); setSelectedIds(new Set([result.id]));}
    });
  };

  const remove = () => {
    const removableIds = [...selectedIds].filter((id) => (
      viewModel.items.find((item) => item.id === id)?.removable
    ));
    if (removableIds.length === 0) return;
    void dispatch(removableIds.length === 1
      ? { kind: "deleteNamedRange", id: removableIds[0]! }
      : { kind: "deleteNamedRanges", ids: removableIds }, () => {
    const removedIds = new Set(removableIds);
    const remaining = viewModel.items.filter((item) => !removedIds.has(item.id));
    if (remaining[0]) {
      setSelectedIds(new Set([remaining[0].id]));
      loadItem(remaining[0]);
    }
    else startCreate();
    });
  };

  const navigate = () => {
    if (!selected) return;
    void dispatch({kind: "navigateToNamedRange", id: selected.id}, close);
  };

  const referenceField = (
    <ReferenceSelector
      disabled={!definitionEditable}
      cancelLabel={t("namedRanges.cancelPicking")}
      doneLabel={t("namedRanges.donePicking")}
      inputTestId="named-range-reference"
      invalid={error === "emptyReference" || error === "invalidReference" || error === "unknownSheet"}
      label={t("namedRanges.reference")}
      monospace
      pickLabel={t("namedRanges.pickReference")}
      pickTestId="named-range-reference-pick"
      picking={rangePicking}
      readOnly={rangePicking}
      size="md"
      tone="green"
      value={reference}
      onCancelPicking={cancelRangePicking}
      onPick={() => {
        if (rangePicking) commitRangePicking();
        else startRangePicking();
      }}
      onValueChange={(value) => {
        setReference(value);
        setError(null);
      }}
    />
  );

  return (
    <ModalDialog
      ref={dialog}
      testId="named-range-manager-layer"
      size="2xl"
      fillHeight
      label={t("namedRanges.dialogLabel")}
      title={rangePicking ? t("namedRanges.pickReference") : t("namedRanges.title")}
      description={rangePicking ? t("namedRanges.pickingHint") : t("namedRanges.description")}
      headerAction={rangePicking ? undefined : (
        <IconButton label={t("namedRanges.close")} onClick={close}>×</IconButton>
      )}
      picking={rangePicking}
      busy={busy}
      initialFocusRef={nameInputRef}
      onClose={onClose}
      onReturnFocus={returnFocusToGrid}
    >
      {rangePicking ? (
        <div className="mt-3">{referenceField}</div>
      ) : (
        <fieldset disabled={busy || viewModel.enabled === false} className="m-0 mt-4 grid min-h-0 min-w-0 flex-1 border-0 border-t border-border p-0 grid-cols-[minmax(0,1.25fr)_minmax(280px,0.75fr)]">
          <section className="min-h-0 border-r border-border py-4 pr-4">
            <div className="mb-3 flex items-center justify-between">
              <span className="text-body font-semibold text-fg">{t("namedRanges.definedNames")}</span>
              <div className="flex items-center gap-2">
                <Select
                  data-testid="named-range-filter"
                  value={filter}
                  aria-label={t("namedRanges.filter")}
                  onChange={(event) => setFilter(event.target.value as NameFilter)}
                >
                  <option value="all">{t("namedRanges.filter.all")}</option>
                  <option value="errors">{t("namedRanges.filter.errors")}</option>
                  <option value="noErrors">{t("namedRanges.filter.noErrors")}</option>
                  <option value="worksheet">{t("namedRanges.filter.worksheet")}</option>
                  <option value="workbook">{t("namedRanges.filter.workbook")}</option>
                  <option value="defined">{t("namedRanges.filter.defined")}</option>
                  <option value="tables">{t("namedRanges.filter.tables")}</option>
                </Select>
                <Button variant="primary" data-testid="named-range-new" onClick={startCreate}>{t("namedRanges.new")}</Button>
              </div>
            </div>
            <div className="max-h-[430px] overflow-auto rounded-popover border border-border">
              {viewModel.items.length ? (
                <div className="grid grid-cols-[minmax(110px,0.7fr)_minmax(90px,0.55fr)_minmax(90px,0.55fr)_minmax(150px,1fr)_minmax(100px,0.75fr)] gap-3 border-b border-border bg-surface-muted px-3 py-2 text-caption font-semibold text-fg-muted">
                  {([
                    ["name", "namedRanges.name"],
                    ["value", "namedRanges.value"],
                    ["scope", "namedRanges.scope"],
                    ["reference", "namedRanges.reference"],
                    ["comment", "namedRanges.comment"],
                  ] as const).map(([column, label]) => (
                    <button
                      key={column}
                      type="button"
                      className="text-left"
                      onClick={() => setSortColumn(column)}
                    >{t(label)}{sort === column ? (sortAscending ? " ↑" : " ↓") : ""}</button>
                  ))}
                </div>
              ) : null}
              {visibleItems.length ? visibleItems.map((item) => (
                <div
                  key={item.id}
                  className={`flex items-center border-b border-border last:border-b-0 ${
                    selectedIds.has(item.id) ? "bg-accent-subtle" : "hover:bg-surface-muted"
                  }`}
                >
                  <input
                    type="checkbox"
                    data-testid="named-range-select"
                    aria-label={`${t("namedRanges.select")} ${item.name}`}
                    className="ml-3 size-3.5 accent-accent"
                    checked={selectedIds.has(item.id)}
                    onChange={() => {
                      setSelectedIds((current) => {
                        const next = new Set(current);
                        if (next.has(item.id)) next.delete(item.id);
                        else next.add(item.id);
                        return next;
                      });
                      if (!selectedIds.has(item.id)) loadItem(item);
                    }}
                  />
                  <button
                    type="button"
                    data-testid="named-range-row"
                    data-named-range-id={item.id}
                    aria-pressed={selectedIds.has(item.id)}
                    className="grid min-w-0 flex-1 grid-cols-[minmax(110px,0.7fr)_minmax(90px,0.55fr)_minmax(90px,0.55fr)_minmax(150px,1fr)_minmax(100px,0.75fr)] gap-3 px-3 py-2 text-left"
                    onClick={() => {
                      setSelectedIds(new Set([item.id]));
                      loadItem(item);
                    }}
                  >
                    <span className="truncate text-body font-medium text-fg">{item.name}</span>
                    <span className={`truncate font-mono text-caption ${item.hasError ? "text-danger" : "text-fg-muted"}`}>{item.valueUnavailable ? t("namedRanges.valueUnavailable") : item.value}</span>
                    <span className="truncate text-control text-fg-muted">
                      {item.scope.kind === "workbook"
                        ? t("namedRanges.scope.workbook")
                        : item.scopeSheetName}
                    </span>
                    <span className="truncate font-mono text-caption text-fg-muted">{item.reference}</span>
                    <span className="truncate text-caption text-fg-muted">{item.comment}</span>
                  </button>
                </div>
              )) : (
                <div className="px-4 py-10 text-center text-body text-fg-muted">
                  {t("namedRanges.empty")}
                </div>
              )}
            </div>
          </section>

          <form
            className="flex flex-col gap-4 py-4 pl-4"
            onSubmit={(event) => {
              event.preventDefault();
              save();
            }}
          >
            <h3 className="text-heading font-semibold text-fg">
              {creating ? t("namedRanges.createTitle") : t("namedRanges.editTitle")}
            </h3>
            <Field label={t("namedRanges.name")}>
              <TextInput
                ref={nameInputRef}
                data-testid="named-range-name"
                className="w-full"
                value={name}
                disabled={selected ? !selected.editable : false}
                aria-invalid={error === "emptyName" || error === "invalidName" || error === "duplicateName" || error === "tableNameConflict"}
                onChange={(event) => {
                  setName(event.target.value);
                  setError(null);
                }}
              />
            </Field>
            <Field label={t("namedRanges.scope")}>
              <Select
                data-testid="named-range-scope"
                className="w-full"
                value={scope}
                disabled={Boolean(selected)}
                onChange={(event) => {
                  setScope(event.target.value as ScopeDraft);
                  setError(null);
                }}
              >
                <option value="workbook">{t("namedRanges.scope.workbook")}</option>
                {viewModel.sheets.map((sheet) => (
                  <option key={sheet.id} value={`worksheet:${sheet.id}`}>
                    {t("namedRanges.scope.worksheet")}: {sheet.name}
                  </option>
                ))}
              </Select>
            </Field>
            {referenceField}
            <Field label={t("namedRanges.value")}>
              <input
                data-testid="named-range-value"
                className={`h-control w-full rounded-control border border-border-strong bg-surface-muted px-2 font-mono text-control outline-none ${selected?.hasError ? "text-danger" : "text-fg-secondary"}`}
                value={selected?.valueUnavailable ? t("namedRanges.valueUnavailable") : selected?.value ?? ""}
                readOnly
              />
            </Field>
            <Field label={t("namedRanges.comment")}>
              <textarea
                data-testid="named-range-comment"
                className="min-h-16 w-full resize-y rounded-control border border-border-strong bg-surface px-2 py-2 text-control text-fg outline-none focus:border-accent focus:ring-2 focus:ring-focus/20 disabled:bg-surface-muted"
                value={comment}
                disabled={!definitionEditable}
                maxLength={255}
                onChange={(event) => {
                  setComment(event.target.value);
                  setError(null);
                }}
              />
            </Field>
            {selected && (selected.managedBy === "table" || !selected.editable) ? (
              <p className="rounded-control bg-warning-subtle px-3 py-2 text-control text-warning">
                {t(selected.managedBy === "table"
                  ? "namedRanges.tableHint"
                  : "namedRanges.generatedHint")}
              </p>
            ) : null}
            {error ? (
              <p role="alert" data-testid="named-range-error" className="text-control text-danger">
                {t(Object.hasOwn(ERROR_KEYS, error) ? ERROR_KEYS[error as NamedRangeErrorCode] : error === "staleRevision" ? "namedRanges.error.staleRevision" : error === "nameCaptureConflict" ? "namedRanges.error.nameCaptureConflict" : "namedRanges.error.operationFailed")}
              </p>
            ) : null}
            <div className="mt-auto flex flex-wrap justify-end gap-2 pt-2">
              {selected ? (
                <>
                  <Button
                    className="mr-auto"
                    disabled={!hasRemovableSelection}
                    onClick={remove}
                  >{t("namedRanges.delete")}</Button>
                  <Button
                    data-testid="named-range-navigate"
                    disabled={!selected.navigable}
                    onClick={navigate}
                  >{t("namedRanges.goTo")}</Button>
                </>
              ) : null}
              <Button onClick={close}>{t("namedRanges.cancel")}</Button>
              <Button
                type="submit"
                variant="primary"
                data-testid="named-range-save"
                disabled={selected ? !selected.editable : false}
              >{t("namedRanges.save")}</Button>
            </div>
          </form>
        </fieldset>
      )}
    </ModalDialog>
  );
}
