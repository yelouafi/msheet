import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import type {
  SpreadsheetNamedRangeErrorCode,
  SpreadsheetNamedRangeItemReadModel,
} from "./spreadsheet-ui-session";
import { ReferenceSelector } from "./ReferenceSelector";
import { useReferencePickerInteractions } from "./use-reference-picker-interactions";
import type {UiMessageKey} from "./ui-messages";
import type {SpreadsheetNamedRangeCommand} from "./spreadsheet-ui-session";

type CommandResult = {readonly ok: true; readonly id?: string; readonly revision?: number} | {readonly ok: false; readonly code: string};
export interface NamedRangeManagerViewProps<TSelection> {
  onClose: () => void;
  returnFocusToGrid: () => void;
  t: (key: UiMessageKey) => string;
  model: {
    actions: {
      captureSelection: () => TSelection;
      restoreSelection: (snapshot: TSelection) => void;
      dispatchCommand: (command: SpreadsheetNamedRangeCommand, expectedRevision?: number) => CommandResult | Promise<CommandResult>;
    };
    viewModel: {
      enabled?: boolean;
      revision?: number;
      items: readonly (SpreadsheetNamedRangeItemReadModel & {readonly valueUnavailable?: boolean})[];
      sheets: readonly {readonly id: string; readonly name: string}[];
      selectionReference: string;
    };
  };
}

type ScopeDraft = "workbook" | `worksheet:${string}`;
type NameFilter = "all" | "errors" | "noErrors" | "worksheet" | "workbook" | "defined" | "tables";
type NameSort = "name" | "value" | "scope" | "reference" | "comment";

const ERROR_KEYS: Record<SpreadsheetNamedRangeErrorCode, UiMessageKey> = {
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

function getScopeDraft(item: SpreadsheetNamedRangeItemReadModel): ScopeDraft {
  return item.scope.kind === "worksheet"
    ? `worksheet:${item.scope.sheetId}`
    : "workbook";
}

export function NamedRangeManagerView<TSelection>({onClose, returnFocusToGrid, t, model}: NamedRangeManagerViewProps<TSelection>) {
  const {actions, viewModel} = model;
  const [draftRevision, setDraftRevision] = useState(viewModel.revision);
  const [busy, setBusy] = useState(false), busyRef = useRef(false), liveRef = useRef(true);
  useEffect(() => {liveRef.current = true; return () => {liveRef.current = false;};}, []);
  const dispatch = (command: SpreadsheetNamedRangeCommand, complete: (result: Extract<CommandResult, {ok: true}>) => void) => {
    if (busyRef.current) return;
    const finish = (result: CommandResult) => {
      if (!liveRef.current) return;
      if (!result.ok) setError(result.code);
      else {setError(null); complete(result); if (result.revision !== undefined) setDraftRevision(result.revision);}
    };
    try {
      const result = actions.dispatchCommand(command, draftRevision);
      if (result instanceof Promise) {
        busyRef.current = true; setBusy(true);
        void result.then(finish, () => {if (liveRef.current) setError("operationFailed");}).finally(() => {
          busyRef.current = false; if (liveRef.current) setBusy(false);
        });
      } else finish(result);
    } catch {setError("operationFailed");}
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
  const [error, setError] = useState<string | null>(null);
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

  const close = useCallback(() => {
    onClose();
    requestAnimationFrame(() => returnFocusToGrid());
  }, [onClose, returnFocusToGrid]);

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
  }, [restoreSelectionBeforePick, stopRangePicking, viewModel.selectionReference]);

  const startRangePicking = useCallback(() => {
    selectionBeforePickRef.current = actions.captureSelection();
    referenceBeforePickRef.current = reference;
    selectionBaselineRef.current = viewModel.selectionReference;
    selectionChangedDuringPickRef.current = false;
    rangePickingRef.current = true;
    setError(null);
    setRangePicking(true);
  }, [actions, reference, viewModel.selectionReference]);

  useReferencePickerInteractions({
    active: rangePicking,
    onCancel: cancelRangePicking,
  });

  useEffect(() => () => {
    if (!rangePickingRef.current) return;
    rangePickingRef.current = false;
    restoreSelectionBeforePick();
  }, [restoreSelectionBeforePick]);

  useEffect(() => {
    requestAnimationFrame(() => nameInputRef.current?.focus());
  }, []);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      if (rangePicking) return;
      event.preventDefault();
      close();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => document.removeEventListener("keydown", handleKeyDown);
  }, [close, rangePicking]);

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
  }, [rangePicking, viewModel.selectionReference]);

  const loadItem = (item: SpreadsheetNamedRangeItemReadModel) => {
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
    dispatch(selected?.kind === "tableName"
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
    dispatch(removableIds.length === 1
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
    dispatch({kind: "navigateToNamedRange", id: selected.id}, close);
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
    <div
      className={rangePicking
        ? "pointer-events-none fixed inset-0 z-[120]"
        : "fixed inset-0 z-[120] flex items-center justify-center bg-black/20 p-4"}
      data-testid="named-range-manager-layer"
      onMouseDown={(event) => {
        if (!rangePicking && event.target === event.currentTarget) close();
      }}
    >
      <div
        role="dialog"
        aria-modal={!rangePicking}
        aria-label={t("namedRanges.dialogLabel")}
        className={rangePicking
          ? "pointer-events-auto fixed left-4 top-4 w-[min(430px,calc(100vw-32px))] rounded-xl border border-blue-200 bg-white p-3 shadow-[0_12px_32px_rgba(15,23,42,0.18)]"
          : "flex max-h-[82vh] w-full max-w-[1120px] flex-col rounded-xl border border-gray-200 bg-white shadow-[0_24px_70px_rgba(15,23,42,0.28)]"}
      >
        {rangePicking ? (
          <>
            <h2 className="text-[15px] font-semibold text-gray-900">
              {t("namedRanges.pickReference")}
            </h2>
            <p className="mt-1 text-[12px] leading-5 text-gray-600">
              {t("namedRanges.pickingHint")}
            </p>
            <div className="mt-3">{referenceField}</div>
          </>
        ) : (
          <>
        <div className="flex items-center justify-between border-b border-gray-200 px-5 py-3">
          <div>
            <h2 className="text-[17px] font-semibold text-gray-900">{t("namedRanges.title")}</h2>
            <p className="text-[12px] text-gray-500">{t("namedRanges.description")}</p>
          </div>
          <button
            type="button"
            aria-label={t("namedRanges.close")}
            className="rounded-md px-2 py-1 text-lg text-gray-500 hover:bg-gray-100"
            onClick={close}
          >×</button>
        </div>

        <fieldset disabled={busy || viewModel.enabled === false} className="m-0 grid min-h-0 min-w-0 flex-1 border-0 p-0 grid-cols-[minmax(0,1.25fr)_minmax(280px,0.75fr)]">
          <section className="min-h-0 border-r border-gray-200 p-4">
            <div className="mb-3 flex items-center justify-between">
              <span className="text-[13px] font-semibold text-gray-900">{t("namedRanges.definedNames")}</span>
              <div className="flex items-center gap-2">
                <select
                  data-testid="named-range-filter"
                  className="h-8 rounded-md border border-gray-300 bg-white px-2 text-[11px] text-gray-700"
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
                </select>
                <button
                type="button"
                data-testid="named-range-new"
                className="rounded-md bg-green-700 px-3 py-1.5 text-[12px] font-medium text-white hover:bg-green-800"
                onClick={startCreate}
              >{t("namedRanges.new")}</button>
              </div>
            </div>
            <div className="max-h-[430px] overflow-auto rounded-lg border border-gray-200">
              {viewModel.items.length ? (
                <div className="grid grid-cols-[minmax(110px,0.7fr)_minmax(90px,0.55fr)_minmax(90px,0.55fr)_minmax(150px,1fr)_minmax(100px,0.75fr)] gap-3 border-b border-gray-200 bg-gray-50 px-3 py-2 text-[11px] font-semibold text-gray-600">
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
                  className={`flex items-center border-b border-gray-100 last:border-b-0 ${
                    selectedIds.has(item.id) ? "bg-blue-50" : "hover:bg-gray-50"
                  }`}
                >
                  <input
                    type="checkbox"
                    data-testid="named-range-select"
                    aria-label={`${t("namedRanges.select")} ${item.name}`}
                    className="ml-3 h-3.5 w-3.5 accent-green-700"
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
                    <span className="truncate text-[13px] font-medium text-gray-900">{item.name}</span>
                    <span className={`truncate font-mono text-[11px] ${item.hasError ? "text-red-700" : "text-gray-600"}`}>{item.valueUnavailable ? t("namedRanges.valueUnavailable") : item.value}</span>
                    <span className="truncate text-[12px] text-gray-600">
                      {item.scope.kind === "workbook"
                        ? t("namedRanges.scope.workbook")
                        : item.scopeSheetName}
                    </span>
                    <span className="truncate font-mono text-[11px] text-gray-500">{item.reference}</span>
                    <span className="truncate text-[11px] text-gray-500">{item.comment}</span>
                  </button>
                </div>
              )) : (
                <div className="px-4 py-10 text-center text-[13px] text-gray-500">
                  {t("namedRanges.empty")}
                </div>
              )}
            </div>
          </section>

          <form
            className="flex flex-col gap-4 p-4"
            onSubmit={(event) => {
              event.preventDefault();
              save();
            }}
          >
            <h3 className="text-[14px] font-semibold text-gray-900">
              {creating ? t("namedRanges.createTitle") : t("namedRanges.editTitle")}
            </h3>
            <label className="text-[12px] font-medium text-gray-700">
              {t("namedRanges.name")}
              <input
                ref={nameInputRef}
                data-testid="named-range-name"
                className="mt-1 h-9 w-full rounded-md border border-gray-300 px-2.5 text-[13px] outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/15 disabled:bg-gray-100"
                value={name}
                disabled={selected ? !selected.editable : false}
                aria-invalid={error === "emptyName" || error === "invalidName" || error === "duplicateName" || error === "tableNameConflict"}
                onChange={(event) => {
                  setName(event.target.value);
                  setError(null);
                }}
              />
            </label>
            <label className="text-[12px] font-medium text-gray-700">
              {t("namedRanges.scope")}
              <select
                data-testid="named-range-scope"
                className="mt-1 h-9 w-full rounded-md border border-gray-300 bg-white px-2.5 text-[13px] outline-none focus:border-green-700 disabled:bg-gray-100"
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
              </select>
            </label>
            {referenceField}
            <label className="text-[12px] font-medium text-gray-700">
              {t("namedRanges.value")}
              <input
                data-testid="named-range-value"
                className={`mt-1 h-9 w-full rounded-md border border-gray-300 bg-gray-100 px-2.5 font-mono text-[12px] outline-none ${selected?.hasError ? "text-red-700" : "text-gray-700"}`}
                value={selected?.valueUnavailable ? t("namedRanges.valueUnavailable") : selected?.value ?? ""}
                readOnly
              />
            </label>
            <label className="text-[12px] font-medium text-gray-700">
              {t("namedRanges.comment")}
              <textarea
                data-testid="named-range-comment"
                className="mt-1 min-h-16 w-full resize-y rounded-md border border-gray-300 px-2.5 py-2 text-[12px] outline-none focus:border-green-700 disabled:bg-gray-100"
                value={comment}
                disabled={!definitionEditable}
                maxLength={255}
                onChange={(event) => {
                  setComment(event.target.value);
                  setError(null);
                }}
              />
            </label>
            {selected && (selected.managedBy === "table" || !selected.editable) ? (
              <p className="rounded-md bg-amber-50 px-3 py-2 text-[12px] text-amber-800">
                {t(selected.managedBy === "table"
                  ? "namedRanges.tableHint"
                  : "namedRanges.generatedHint")}
              </p>
            ) : null}
            {error ? (
              <p role="alert" data-testid="named-range-error" className="text-[12px] text-red-700">
                {t(Object.hasOwn(ERROR_KEYS, error) ? ERROR_KEYS[error as SpreadsheetNamedRangeErrorCode] : error === "staleRevision" ? "namedRanges.error.staleRevision" : error === "nameCaptureConflict" ? "namedRanges.error.nameCaptureConflict" : "namedRanges.error.operationFailed")}
              </p>
            ) : null}
            <div className="mt-auto flex flex-wrap justify-end gap-2 pt-2">
              {selected ? (
                <>
                  <button
                    type="button"
                    className="mr-auto rounded-md border border-gray-300 px-3 py-1.5 text-[12px] text-gray-700 hover:bg-gray-50 disabled:opacity-40"
                    disabled={!hasRemovableSelection}
                    onClick={remove}
                  >{t("namedRanges.delete")}</button>
                  <button
                    type="button"
                    data-testid="named-range-navigate"
                    className="rounded-md border border-gray-300 px-3 py-1.5 text-[12px] text-gray-700 hover:bg-gray-50"
                    disabled={!selected.navigable}
                    onClick={navigate}
                  >{t("namedRanges.goTo")}</button>
                </>
              ) : null}
              <button
                type="button"
                className="rounded-md bg-gray-100 px-3 py-1.5 text-[12px] text-gray-700 hover:bg-gray-200"
                onClick={close}
              >{t("namedRanges.cancel")}</button>
              <button
                type="submit"
                data-testid="named-range-save"
                className="rounded-md bg-green-700 px-4 py-1.5 text-[12px] font-medium text-white hover:bg-green-800 disabled:bg-gray-300"
                disabled={selected ? !selected.editable : false}
              >{t("namedRanges.save")}</button>
            </div>
          </form>
        </fieldset>
          </>
        )}
      </div>
    </div>
  );
}
