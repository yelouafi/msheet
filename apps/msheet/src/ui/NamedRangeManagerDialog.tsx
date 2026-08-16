import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import type {
  SpreadsheetNamedRangeErrorCode,
  SpreadsheetNamedRangeItemReadModel,
} from "./spreadsheet-ui-session";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { CheckIcon, RangeSelectIcon } from "./icons";
import { useNamedRangeManagerModel } from "./use-named-range-manager-model";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

interface NamedRangeManagerDialogProps {
  onClose: () => void;
}

type ScopeDraft = "workbook" | `worksheet:${string}`;

const ERROR_KEYS: Record<SpreadsheetNamedRangeErrorCode, UiMessageKey> = {
  duplicateName: "namedRanges.error.duplicateName",
  emptyName: "namedRanges.error.emptyName",
  emptyReference: "namedRanges.error.emptyReference",
  generatedRange: "namedRanges.error.generatedRange",
  invalidName: "namedRanges.error.invalidName",
  invalidReference: "namedRanges.error.invalidReference",
  notFound: "namedRanges.error.notFound",
  tableNameConflict: "namedRanges.error.tableNameConflict",
  unknownSheet: "namedRanges.error.unknownSheet",
};

function getScopeDraft(item: SpreadsheetNamedRangeItemReadModel): ScopeDraft {
  return item.scope.kind === "worksheet"
    ? `worksheet:${item.scope.sheetId}`
    : "workbook";
}

export function NamedRangeManagerDialog({ onClose }: NamedRangeManagerDialogProps) {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const { actions, viewModel } = useNamedRangeManagerModel();
  const [selectedId, setSelectedId] = useState<string | null>(viewModel.items[0]?.id ?? null);
  const selected = useMemo(
    () => viewModel.items.find((item) => item.id === selectedId) ?? null,
    [selectedId, viewModel.items],
  );
  const [creating, setCreating] = useState(viewModel.items.length === 0);
  const [name, setName] = useState(selected?.name ?? "");
  const [reference, setReference] = useState(
    selected?.reference ?? viewModel.selectionReference,
  );
  const [scope, setScope] = useState<ScopeDraft>(
    selected ? getScopeDraft(selected) : "workbook",
  );
  const [error, setError] = useState<SpreadsheetNamedRangeErrorCode | null>(null);
  const [rangePicking, setRangePicking] = useState(false);
  const [targetSelection] = useState(() => actions.captureSelection());
  const referenceBeforePickRef = useRef<string | null>(null);
  const selectionBaselineRef = useRef<string | null>(null);
  const rangePickingRef = useRef(false);
  const dialogRef = useRef<HTMLDivElement>(null);
  const nameInputRef = useRef<HTMLInputElement>(null);
  const editable = selected ? selected.editable : true;

  const close = useCallback(() => {
    onClose();
    requestAnimationFrame(() => returnFocusToGrid());
  }, [onClose, returnFocusToGrid]);

  const restoreTargetSelection = useCallback(() => {
    actions.restoreSelection(targetSelection);
  }, [actions, targetSelection]);

  const stopRangePicking = useCallback(() => {
    rangePickingRef.current = false;
    referenceBeforePickRef.current = null;
    selectionBaselineRef.current = null;
    setRangePicking(false);
  }, []);

  const cancelRangePicking = useCallback(() => {
    if (referenceBeforePickRef.current !== null) {
      setReference(referenceBeforePickRef.current);
    }
    stopRangePicking();
    restoreTargetSelection();
  }, [restoreTargetSelection, stopRangePicking]);

  const commitRangePicking = useCallback(() => {
    if (!rangePickingRef.current) return;
    if (
      viewModel.selectionReference
      && viewModel.selectionReference !== selectionBaselineRef.current
    ) {
      setReference(viewModel.selectionReference);
      setError(null);
    }
    stopRangePicking();
    restoreTargetSelection();
  }, [restoreTargetSelection, stopRangePicking, viewModel.selectionReference]);

  const startRangePicking = useCallback(() => {
    referenceBeforePickRef.current = reference;
    selectionBaselineRef.current = viewModel.selectionReference;
    rangePickingRef.current = true;
    setError(null);
    setRangePicking(true);
  }, [reference, viewModel.selectionReference]);

  useEffect(() => {
    requestAnimationFrame(() => nameInputRef.current?.focus());
  }, []);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      if (rangePickingRef.current) cancelRangePicking();
      else close();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => document.removeEventListener("keydown", handleKeyDown);
  }, [cancelRangePicking, close]);

  useEffect(() => {
    if (
      !rangePicking
      || !viewModel.selectionReference
      || viewModel.selectionReference === selectionBaselineRef.current
    ) return;
    setReference(viewModel.selectionReference);
    setError(null);
  }, [rangePicking, viewModel.selectionReference]);

  useEffect(() => {
    if (!rangePicking) return undefined;
    const handlePointerUp = (event: Event) => {
      if (event.target instanceof Node && dialogRef.current?.contains(event.target)) return;
      commitRangePicking();
    };
    document.addEventListener("pointerup", handlePointerUp);
    document.addEventListener("mouseup", handlePointerUp);
    return () => {
      document.removeEventListener("pointerup", handlePointerUp);
      document.removeEventListener("mouseup", handlePointerUp);
    };
  }, [commitRangePicking, rangePicking]);

  const loadItem = (item: SpreadsheetNamedRangeItemReadModel) => {
    setSelectedId(item.id);
    setCreating(false);
    setName(item.name);
    setReference(item.reference);
    setScope(getScopeDraft(item));
    setError(null);
  };

  const startCreate = () => {
    setSelectedId(null);
    setCreating(true);
    setName("");
    setReference(viewModel.selectionReference);
    setScope("workbook");
    setError(null);
    requestAnimationFrame(() => nameInputRef.current?.focus());
  };

  const parseScope = () => scope === "workbook"
    ? { kind: "workbook" as const }
    : { kind: "worksheet" as const, sheetId: scope.slice("worksheet:".length) };

  const save = () => {
    const result = actions.dispatchCommand(creating || !selected
      ? {
          kind: "createNamedRange",
          name,
          reference,
          scope: parseScope(),
        }
      : {
          kind: "updateNamedRange",
          id: selected.id,
          name,
          reference,
          scope: parseScope(),
        });
    if (!result.ok) {
      setError(result.code);
      return;
    }
    setError(null);
    setCreating(false);
    if (result.id) setSelectedId(result.id);
  };

  const remove = () => {
    if (!selected) return;
    const result = actions.dispatchCommand({ kind: "deleteNamedRange", id: selected.id });
    if (!result.ok) {
      setError(result.code);
      return;
    }
    const remaining = viewModel.items.filter((item) => item.id !== selected.id);
    if (remaining[0]) loadItem(remaining[0]);
    else startCreate();
  };

  const navigate = () => {
    if (!selected) return;
    const result = actions.dispatchCommand({ kind: "navigateToNamedRange", id: selected.id });
    if (!result.ok) {
      setError(result.code);
      return;
    }
    close();
  };

  const referenceField = (
    <label className="text-[12px] font-medium text-gray-700">
      <span className="block">{t("namedRanges.reference")}</span>
      <span className={`mt-1 flex h-9 items-center rounded-md border pl-2.5 pr-1.5 focus-within:ring-2 ${
        error === "emptyReference" || error === "invalidReference" || error === "unknownSheet"
          ? "border-red-400 focus-within:border-red-500 focus-within:ring-red-500/15"
          : rangePicking
            ? "border-blue-500 focus-within:border-blue-600 focus-within:ring-blue-600/15"
            : "border-gray-300 focus-within:border-green-700 focus-within:ring-green-700/15"
      } ${editable ? "bg-white" : "bg-gray-100"}`}>
        <input
          data-testid="named-range-reference"
          className="min-w-0 flex-1 bg-transparent font-mono text-[12px] outline-none disabled:text-gray-500"
          value={reference}
          readOnly={rangePicking}
          disabled={!editable}
          aria-invalid={error === "emptyReference" || error === "invalidReference" || error === "unknownSheet"}
          data-picking={rangePicking ? "true" : "false"}
          onChange={(event) => {
            setReference(event.target.value);
            setError(null);
          }}
        />
        <button
          type="button"
          data-testid="named-range-reference-pick"
          aria-label={rangePicking ? t("namedRanges.donePicking") : t("namedRanges.pickReference")}
          aria-pressed={rangePicking}
          title={rangePicking ? t("namedRanges.donePicking") : t("namedRanges.pickReference")}
          disabled={!editable}
          className={`ml-2 flex h-7 w-7 shrink-0 items-center justify-center rounded-md border disabled:cursor-not-allowed disabled:opacity-40 ${
            rangePicking
              ? "border-blue-600 bg-blue-600 text-white hover:bg-blue-700"
              : "border-gray-300 bg-white text-gray-600 hover:bg-gray-50"
          }`}
          onClick={() => {
            if (rangePicking) commitRangePicking();
            else startRangePicking();
          }}
        >
          {rangePicking ? <CheckIcon /> : <RangeSelectIcon />}
        </button>
      </span>
    </label>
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
        ref={dialogRef}
        role="dialog"
        aria-modal={!rangePicking}
        aria-label={t("namedRanges.dialogLabel")}
        className={rangePicking
          ? "pointer-events-auto fixed left-4 top-4 w-[min(430px,calc(100vw-32px))] rounded-xl border border-blue-200 bg-white p-3 shadow-[0_12px_32px_rgba(15,23,42,0.18)]"
          : "flex max-h-[78vh] w-full max-w-[820px] flex-col rounded-xl border border-gray-200 bg-white shadow-[0_24px_70px_rgba(15,23,42,0.28)]"}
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
            <div className="mt-3 flex justify-end">
              <button
                type="button"
                className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
                onClick={cancelRangePicking}
              >
                {t("namedRanges.cancelPicking")}
              </button>
            </div>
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

        <div className="grid min-h-0 flex-1 grid-cols-[minmax(0,1.25fr)_minmax(280px,0.75fr)]">
          <section className="min-h-0 border-r border-gray-200 p-4">
            <div className="mb-3 flex items-center justify-between">
              <span className="text-[13px] font-semibold text-gray-900">{t("namedRanges.definedNames")}</span>
              <button
                type="button"
                data-testid="named-range-new"
                className="rounded-md bg-green-700 px-3 py-1.5 text-[12px] font-medium text-white hover:bg-green-800"
                onClick={startCreate}
              >{t("namedRanges.new")}</button>
            </div>
            <div className="max-h-[430px] overflow-auto rounded-lg border border-gray-200">
              {viewModel.items.length ? viewModel.items.map((item) => (
                <button
                  key={item.id}
                  type="button"
                  data-testid="named-range-row"
                  data-named-range-id={item.id}
                  aria-pressed={selectedId === item.id}
                  className={`grid w-full grid-cols-[minmax(110px,0.7fr)_minmax(100px,0.6fr)_minmax(140px,1fr)] gap-3 border-b border-gray-100 px-3 py-2 text-left last:border-b-0 ${
                    selectedId === item.id ? "bg-blue-50" : "hover:bg-gray-50"
                  }`}
                  onClick={() => loadItem(item)}
                >
                  <span className="truncate text-[13px] font-medium text-gray-900">{item.name}</span>
                  <span className="truncate text-[12px] text-gray-600">
                    {item.scope.kind === "workbook"
                      ? t("namedRanges.scope.workbook")
                      : item.scopeSheetName}
                  </span>
                  <span className="truncate font-mono text-[11px] text-gray-500">{item.reference}</span>
                </button>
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
                disabled={selected ? !selected.editable : false}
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
            {selected && !selected.editable ? (
              <p className="rounded-md bg-amber-50 px-3 py-2 text-[12px] text-amber-800">
                {t("namedRanges.generatedHint")}
              </p>
            ) : null}
            {error ? (
              <p role="alert" data-testid="named-range-error" className="text-[12px] text-red-700">
                {t(ERROR_KEYS[error])}
              </p>
            ) : null}
            <div className="mt-auto flex flex-wrap justify-end gap-2 pt-2">
              {selected ? (
                <>
                  <button
                    type="button"
                    className="mr-auto rounded-md border border-gray-300 px-3 py-1.5 text-[12px] text-gray-700 hover:bg-gray-50 disabled:opacity-40"
                    disabled={!selected.editable}
                    onClick={remove}
                  >{t("namedRanges.delete")}</button>
                  <button
                    type="button"
                    data-testid="named-range-navigate"
                    className="rounded-md border border-gray-300 px-3 py-1.5 text-[12px] text-gray-700 hover:bg-gray-50"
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
        </div>
          </>
        )}
      </div>
    </div>
  );
}
