import { prepareWorkbookTableCreation, type WorkbookCreateTableResult } from "./workbook-create-table";
import type { WorkbookEditReadModel } from "./workbook-edit-state";
import { coordToLabel } from "@msheet/core/cell-address";
import { CalculationLimitError } from "@msheet/workbook-runtime";
import { createSelection } from "@msheet/core/selection";
import { resolveMergeAnchor, expandBoundsToMergedRegions } from "@msheet/core/merges";
import { normalizeBounds } from "@msheet/core/bounds";
import { resolveWorkbookReferenceInput, type WorkbookReferenceInputResult } from "./workbook-reference-input";
import { getWorkbookGoToTargetLabel } from "./workbook-go-to-read-model";
import { prepareWorkbookNameBoxSubmission, type WorkbookNameBoxCommitResult } from "./workbook-name-box";
import { getNamedRangeStorageKey } from "@msheet/core/named-ranges";
import { createBorderStyle, type BorderPreset } from "@msheet/core/borders";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import type { BorderStyle } from "@msheet/core/types";
import { stepDisplayFormatFractionDigits } from "@msheet/formula/display-format";
import { ownData, type Immutable } from "@msheet/core/owned-data";
import type { SelectionState, CellRange } from "@msheet/core/types";
import { rebaseWorkbookSelectionMemory, reconcileWorkbookSelectionMemory, type WorkbookSelectionMemory, reconcileWorkbookSessionSelection, selectWorkbookSessionRange, sameWorkbookSessionSelection, type WorkbookSessionSelection } from "./workbook-session-selection";
import { createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookRuntimeOptions,
  type WorkbookLoadOptions, type WorkbookCommand, type WorkbookCommandOutcome, type WorkbookHistoryChange,
  type WorkbookSpecialCellKind, type WorkbookSpecialCellOptions, type WorkbookSnapshot, type CommandRejection, type CellFormattingPatch } from "@msheet/workbook-runtime";
import { WorkbookCommandOwner } from "./workbook-command-owner";
import type { WorkbookHistoryReadModel } from "./workbook-history-timeline";

export interface WorkbookSessionSnapshot extends WorkbookSessionSelection {
  readonly workbook: WorkbookSnapshot;
  readonly history: WorkbookHistoryReadModel;
  readonly editing: WorkbookEditReadModel | null;
  readonly borderStyle: Immutable<BorderStyle>;
  readonly recentGoToTargets: readonly string[];
}
/** Session commands may include navigation intent in addition to workbook work. */
export type WorkbookSessionCommand = WorkbookCommand
  | {readonly kind: "session.duplicateSheet"; readonly sheetId: string; readonly beforeSheetId: string | null}
  | {readonly kind: "session.formatSelection"; readonly format: CellFormattingPatch}
  | {readonly kind: "session.clearSelection"; readonly mode: "content" | "formatting" | "all"}
  | {readonly kind: "session.toggleTextStyle"; readonly style: "bold" | "italic" | "underline" | "strikethrough"}
  | {readonly kind: "session.stepDecimalPlaces"; readonly delta: -1 | 1}
  | {readonly kind: "session.borderPreset"; readonly preset: BorderPreset};
export interface WorkbookSession {
  snapshot(): WorkbookSessionSnapshot;
  beginEdit(initialInput?: string): void;
  setEditInput(input: string): void;
  cancelEdit(): void;
  commitEdit(): Promise<WorkbookCommandOutcome | null>;
  commitEditAndSelect(sheetId: string, selection: Immutable<SelectionState>): Promise<WorkbookCommandOutcome | null>;
  moveSheetBefore(sheetId: string, beforeSheetId: string | null): Promise<WorkbookCommandOutcome>;
  duplicateSheet(sheetId: string, beforeSheetId: string | null): Promise<WorkbookCommandOutcome>;
  formatSelection(format: CellFormattingPatch): Promise<WorkbookCommandOutcome>;
  clearSelection(mode: "content" | "formatting" | "all"): Promise<WorkbookCommandOutcome>;
  setBorderStyle(style: Partial<BorderStyle>): void;
  applyBorderPreset(preset: BorderPreset): Promise<WorkbookCommandOutcome>;
  createTableFromReference(reference: string, hasHeaders: boolean): Promise<WorkbookCreateTableResult>;
  createSheet(name: string, index?: number): Promise<WorkbookCommandOutcome>;
  activateSheet(sheetId: string): void;
  select(sheetId: string, selection: Immutable<SelectionState>): void;
  selectCellsByKind(kind: WorkbookSpecialCellKind, options?: WorkbookSpecialCellOptions): {readonly ok: true} | {readonly ok: false; readonly code: "noMatchingCells" | "calculationLimit"};
  selectVisibleCells(): {readonly ok: true} | {readonly ok: false; readonly code: "noMatchingCells" | "calculationLimit"};
  selectCurrentRegion(): WorkbookReferenceInputResult;
  goToLastCell(): WorkbookReferenceInputResult | {readonly ok: false; readonly code: "noUsedCell"};
  goTo(input: string): WorkbookReferenceInputResult;
  commitNameBoxValue(value: string): Promise<WorkbookNameBoxCommitResult>;
  execute(command: WorkbookSessionCommand): Promise<WorkbookCommandOutcome>;
  undo(): Promise<WorkbookCommandOutcome | null>;
  redo(): Promise<WorkbookCommandOutcome | null>;
  clearHistory(): Promise<void>;
  subscribe(listener: (snapshot: WorkbookSessionSnapshot) => void): () => void;
  dispose(): void;
}

/** Replacement session root. Runtime mutation authority never escapes this root;
 * all commands and history requests pass through one submission order. */
export function createWorkbookSession(options: WorkbookRuntimeOptions, onListenerError: (error: unknown) => void): WorkbookSession {
  return sessionRoot(createWorkbookRuntime(options, onListenerError), onListenerError);
}

export type WorkbookSessionLoadOutcome = {readonly status: "loaded"; readonly session: WorkbookSession} | CommandRejection;
export function loadWorkbookSession(document: unknown, options: WorkbookLoadOptions,
  onListenerError: (error: unknown) => void): WorkbookSessionLoadOutcome {
  const loaded = loadWorkbookRuntime(document, options, onListenerError);
  return loaded.status === "rejected" ? loaded : Object.freeze({status: "loaded", session: sessionRoot(loaded.runtime, onListenerError)});
}

function sessionRoot(runtime: WorkbookRuntime, onListenerError: (error: unknown) => void): WorkbookSession {
  // The owner serializes dispatch, and runtime authority stays private. Therefore
  // publication can associate this captured intent with exactly one command.
  type EditDraft = {readonly baseRevision: number; readonly view: WorkbookEditReadModel};
  type EditCompletion = {draft: EditDraft; epoch: number; target?: WorkbookSessionSelection};
  type RelativeFormat = Extract<WorkbookSessionCommand, {kind: "session.toggleTextStyle" | "session.stepDecimalPlaces"}>;
  type Submission = {command: WorkbookCommand; relativeFormat?: RelativeFormat & {readonly cell: {readonly row: number; readonly col: number}};
    activateCreatedSheetAtEpoch?: number; editAtSheetCreation?: EditDraft | null; editCompletion?: EditCompletion; defineNewName?: boolean; selectCreatedTableAtEpoch?: number};
  let executing: Immutable<Submission> | null = null;
  const owner = new WorkbookCommandOwner<Submission, WorkbookHistoryChange, WorkbookCommandOutcome>({
    subscribe: listener => runtime.subscribe(listener),
    restore: (change, direction) => runtime.restore(change, direction),
    execute: async submission => {
      executing = submission;
      try {
        const submittedCommand = submission.command;
        if (submission.defineNewName && (submittedCommand.kind === "name.setRange" || submittedCommand.kind === "name.setPivotResult")
          && Object.hasOwn(runtime.snapshot().namedRanges, getNamedRangeStorageKey(submittedCommand.name, submittedCommand.scope)))
          return {status: "rejected", code: "nameAlreadyExists", message: "A name created earlier in the command queue already uses this spelling."};
        if (submittedCommand.kind === "sheet.duplicate" && submission.activateCreatedSheetAtEpoch !== undefined
          && runtime.snapshot().sheets.find(sheet => sheet.id === submittedCommand.sheetId)?.visibility === "hidden")
          return {status: "rejected", code: "hiddenSheet", message: "A hidden worksheet cannot be copied from the sheet tabs."};
        if (submittedCommand.kind === "table.create" && submission.selectCreatedTableAtEpoch !== undefined
          && runtime.snapshot().sheets.find(sheet => sheet.id === submittedCommand.sheetId)?.visibility === "hidden")
          return {status: "rejected", code: "unknownSheet", message: "A table dialog requires a visible target worksheet."};
        let command = submittedCommand;
        if (command.kind === "cells.formatRanges" && submission.relativeFormat) {
          const intent = submission.relativeFormat;
          if (intent.kind === "session.toggleTextStyle" ? !["bold", "italic", "underline", "strikethrough"].includes(intent.style)
            : intent.delta !== -1 && intent.delta !== 1)
            return {status: "rejected", code: "invalidFormattingIntent", message: "Invalid relative formatting operation."};
          const workbook = runtime.snapshot(), sheetId = command.sheetId;
          const sheet = workbook.sheets.find(sheet => sheet.id === sheetId);
          if (sheet && intent.cell.row < sheet.rows && intent.cell.col < sheet.columns) {
            const anchor = resolveMergeAnchor(workbook.sheet(sheetId), intent.cell);
            const format = workbook.cell(sheetId, anchor)?.format;
            command = {...command, format: intent.kind === "session.toggleTextStyle" ? {[intent.style]: !format?.[intent.style]}
              : {displayFormat: stepDisplayFormatFractionDigits(format?.displayFormat, intent.delta)}};
          }
        }
        const outcome = await runtime.execute(command);
        if (outcome.status !== "committed" && completeEdit(submission.editCompletion, outcome.status === "rejected" ? outcome.code : undefined,
          outcome.status === "unchanged")) publish();
        return outcome;
      }
      finally {executing = null;}
    },
  }, onListenerError);
  let selection = reconcileWorkbookSessionSelection(runtime.snapshot().sheets);
  let memory: WorkbookSelectionMemory = ownData({[selection.activeSheetId]: selection.selection});
  let editing: Immutable<EditDraft> | null = null;
  let borderStyle = ownData(createBorderStyle());
  let recentGoToTargets: readonly string[] = Object.freeze([]);
  let snapshot: WorkbookSessionSnapshot = Object.freeze({editing: null, borderStyle, recentGoToTargets, workbook: runtime.snapshot(), history: owner.history(), ...selection});
  let disposed = false;
  let navigationEpoch = 0;
  const listeners = new Set<(snapshot: WorkbookSessionSnapshot) => void>();
  const notifications: WorkbookSessionSnapshot[] = [];
  let notifying = false;
  const publish = () => {
    snapshot = Object.freeze({workbook: runtime.snapshot(), history: owner.history(), ...selection, borderStyle, recentGoToTargets, editing: editing?.view ?? null});
    notifications.push(snapshot);
    if (notifying) return;
    notifying = true;
    try {
      while (notifications.length) {
        const event = notifications.shift()!;
        for (const listener of [...listeners]) {
          try { listener(event); }
          catch (error) { try { onListenerError(error); } catch { /* Reporting cannot alter publication. */ } }
        }
      }
    } finally {notifying = false;}
  };
  const completeEdit = (completion: Immutable<EditCompletion> | undefined, rejectionCode?: string, accepted = true) => {
    if (disposed || !completion || editing !== completion.draft) return false;
    if (!accepted) editing = ownData({...completion.draft, view: {...completion.draft.view, status: "editing", rejectionCode}});
    else {
      editing = null;
      if (completion.target && completion.epoch === navigationEpoch) {
        selection = completion.target;
        memory = ownData({...memory, [selection.activeSheetId]: selection.selection});
      }
    }
    return true;
  };
  type SelectionCheckpoint = {selection: WorkbookSessionSelection; memory: WorkbookSelectionMemory};
  const selectionHistory = new WeakMap<WorkbookHistoryChange, {before: SelectionCheckpoint; after: SelectionCheckpoint}>();
  const unsubscribeHistory = owner.subscribeHistory(() => {
    // Command history updates before this root's runtime listener. Defer those
    // notifications until workbook, history and selection have all advanced.
    // Explicit history clearing has no workbook publication to wait for.
    if (runtime.snapshot() === snapshot.workbook) publish();
  });
  const unsubscribeWorkbook = runtime.subscribe(commit => {
    const before = {selection, memory};
    if (commit.origin.kind === "restore") {
      const entry = selectionHistory.get(commit.origin.change);
      if (entry) ({selection, memory} = commit.origin.direction === "undo" ? entry.before : entry.after);
    }
    if (commit.origin.kind === "command") memory = rebaseWorkbookSelectionMemory(commit.before.sheets, memory, commit.structure);
    memory = reconcileWorkbookSelectionMemory(commit.after.sheets, memory);
    selection = reconcileWorkbookSessionSelection(commit.after.sheets, selection);
    selection = ownData({...selection, selection: memory[selection.activeSheetId] ?? selection.selection});
    if (commit.origin.kind === "command" && (executing?.command.kind === "sheet.create" || executing?.command.kind === "sheet.duplicate")
      && executing.activateCreatedSheetAtEpoch === navigationEpoch && editing === executing.editAtSheetCreation) {
      const previousIds = new Set(commit.before.sheets.map(sheet => sheet.id));
      const created = commit.after.sheets.find(sheet => !previousIds.has(sheet.id));
      if (created) {
        selection = selectWorkbookSessionRange(commit.after.sheets, created.id, createSelection({row: 0, col: 0}));
        editing = null;
      }
    }
    const tableCommand = executing?.command.kind === "table.create" ? executing.command : null;
    if (commit.origin.kind === "command" && tableCommand
      && executing?.selectCreatedTableAtEpoch === navigationEpoch && !editing
      && commit.after.sheets.find(sheet => sheet.id === tableCommand.sheetId)?.visibility === "visible") {
      const command = tableCommand;
      selection = selectWorkbookSessionRange(commit.after.sheets, command.sheetId,
        {activeCell: command.start, ranges: [{start: command.start, end: command.end ?? command.start}]});
    }
    if (commit.origin.kind === "command") completeEdit(executing?.editCompletion);
    memory = ownData({...memory, [selection.activeSheetId]: selection.selection});
    if (commit.origin.kind === "command") selectionHistory.set(commit.history, {before, after: {selection, memory}});
    publish();
  });
  const applySelection = (next: WorkbookSessionSelection, forcePublish = false) => {
    // Even an unchanged selection supersedes navigation waiting on an edit.
    navigationEpoch++;
    const unchanged = sameWorkbookSessionSelection(selection, next);
    selection = next;
    memory = ownData({...memory, [next.activeSheetId]: selection.selection});
    if (!unchanged || forcePublish) publish();
  };
  const select = (sheetId: string, input: Immutable<SelectionState>) => {
    if (disposed) throw new Error("Workbook session is disposed.");
    applySelection(selectWorkbookSessionRange(runtime.snapshot().sheets, sheetId, input));
  };
  const commitEdit = async (target?: WorkbookSessionSelection): Promise<WorkbookCommandOutcome | null> => {
    if (disposed) throw new Error("Workbook session is disposed.");
    if (!editing || editing.view.status === "committing") return null;
    const pending = ownData({baseRevision: editing.baseRevision, view: {...editing.view, status: "committing" as const}});
    editing = pending;
    // Reserve this command's place before observers can submit follow-up work.
    const operation = owner.execute({command: {kind: "cells.write", sheetId: pending.view.sheetId, expectedRevision: pending.baseRevision,
      writes: [{...pending.view.cell, input: pending.view.input}]}, editCompletion: {draft: pending, epoch: navigationEpoch, ...(target ? {target} : {})}});
    publish();
    try {
      const outcome = await operation;
      return outcome;
    } catch (error) {
      if (!disposed && editing === pending) {editing = ownData({...pending, view: {...pending.view, status: "editing"}}); publish();}
      throw error;
    }
  };
  const duplicateSheet = (sheetId: string, beforeSheetId: string | null) => {
    if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
    return owner.execute({command: {kind: "sheet.duplicate", sheetId, beforeSheetId},
      activateCreatedSheetAtEpoch: ++navigationEpoch, editAtSheetCreation: editing});
  };
  const formatSelection = (format: CellFormattingPatch) => owner.execute({command: {
    kind: "cells.formatRanges", sheetId: selection.activeSheetId, ranges: selection.selection.ranges, format,
  }});
  const clearSelection = (mode: "content" | "formatting" | "all"): Promise<WorkbookCommandOutcome> => {
    if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
    if (!["content", "formatting", "all"].includes(mode))
      return Promise.resolve({status: "rejected", code: "invalidRangeClear", message: "Unknown selection clear mode."});
    if (editing) return Promise.resolve({status: "unchanged", snapshot: runtime.snapshot()});
    return owner.execute({command: {kind: mode === "content" ? "cells.clearContent" : mode === "formatting" ? "cells.clearFormatting" : "cells.clearAll",
      sheetId: selection.activeSheetId, ranges: selection.selection.ranges}});
  };
  const relativeFormatSelection = (intent: RelativeFormat) => owner.execute({command: {
    kind: "cells.formatRanges", sheetId: selection.activeSheetId, ranges: selection.selection.ranges, format: {},
  }, relativeFormat: {...intent, cell: selection.selection.activeCell}});
  const applyBorderPreset = (preset: BorderPreset) => owner.execute({command: {
    kind: "cells.borderPreset", sheetId: selection.activeSheetId, ranges: selection.selection.ranges, preset, style: borderStyle,
  }});
  const selectMatchingCells = (query: (workbook: WorkbookSnapshot, sheetId: string, ranges: readonly Immutable<CellRange>[]) => readonly Immutable<CellRange>[]) => {
    if (disposed) throw new Error("Workbook session is disposed.");
    try {
      const workbook = runtime.snapshot(), sheetId = selection.activeSheetId;
      let search = selection.selection.ranges;
      if (search.length === 1 && search[0].start.row === search[0].end.row && search[0].start.col === search[0].end.col)
        search = [workbook.usedRange(sheetId) ?? search[0]];
      const found = query(workbook, sheetId, search);
      if (!found.length) return ownData({ok: false as const, code: "noMatchingCells" as const});
      const sheet = workbook.sheet(sheetId);
      const ranges = found.map(range => {
        const bounds = expandBoundsToMergedRegions(sheet, normalizeBounds(range));
        return {start: bounds.topLeft, end: bounds.bottomRight};
      });
      const next = selectWorkbookSessionRange(workbook.sheets, sheetId,
        {activeCell: resolveMergeAnchor(sheet, found[0].start), ranges});
      const wasEditing = editing !== null; editing = null;
      applySelection(next, wasEditing);
      return ownData({ok: true as const});
    } catch (error) {
      if (error instanceof CalculationLimitError) return ownData({ok: false as const, code: "calculationLimit" as const});
      throw error;
    }
  };

  const session: WorkbookSession = Object.freeze({
    snapshot: () => snapshot,
    beginEdit: (initialInput?: string) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (initialInput !== undefined && typeof initialInput !== "string") throw new TypeError("Expected edit text.");
      navigationEpoch++;
      const workbook = runtime.snapshot(), sheetId = selection.activeSheetId;
      const cell = resolveMergeAnchor(workbook.sheet(sheetId), selection.selection.activeCell);
      editing = ownData({baseRevision: workbook.revision, view: {sheetId, cell,
        input: initialInput ?? workbook.cell(sheetId, cell)?.input ?? "", status: "editing"}});
      publish();
    },
    setEditInput: (input: string) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (!editing) throw new Error("No active edit.");
      if (typeof input !== "string") throw new TypeError("Expected edit text.");
      if (editing.view.input === input) return;
      editing = ownData({baseRevision: editing.baseRevision, view: {sheetId: editing.view.sheetId, cell: editing.view.cell, input, status: "editing"}});
      publish();
    },
    cancelEdit: () => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (!editing) return;
      navigationEpoch++;
      editing = null; publish();
    },
    commitEdit: () => commitEdit(),
    commitEditAndSelect: async (sheetId: string, input: Immutable<SelectionState>) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const target = selectWorkbookSessionRange(runtime.snapshot().sheets, sheetId, input);
      if (!editing) {select(sheetId, target.selection); return null;}
      return commitEdit(target);
    },
    moveSheetBefore: (sheetId: string, beforeSheetId: string | null) => owner.execute({command: {kind: "sheet.moveBefore", sheetId, beforeSheetId}}),
    duplicateSheet,
    formatSelection,
    clearSelection,
    applyBorderPreset,
    setBorderStyle: (input: Partial<BorderStyle>) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const style = ownData(input);
      if (!style || typeof style !== "object" || Array.isArray(style) || Object.keys(style).some(key => !["color", "width", "lineStyle"].includes(key))
        || style.color !== undefined && !normalizeDocumentColor(style.color)
        || style.width !== undefined && !Number.isFinite(style.width)
        || style.lineStyle !== undefined && !["solid", "dotted", "dashed", "double"].includes(style.lineStyle)) throw new TypeError("Invalid border style.");
      const next = ownData(createBorderStyle({...borderStyle, ...style,
        ...(style.color === undefined ? {} : {color: normalizeDocumentColor(style.color)})}));
      if (next.color === borderStyle.color && next.width === borderStyle.width && next.lineStyle === borderStyle.lineStyle) return;
      borderStyle = next; publish();
    },
    createSheet: (name: string, index?: number) => {
      if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
      return owner.execute({command: {kind: "sheet.create", name, ...(index === undefined ? {} : {index})},
        activateCreatedSheetAtEpoch: ++navigationEpoch, editAtSheetCreation: editing});
    },
    activateSheet: (sheetId: string) => select(sheetId, memory[sheetId] ?? createSelection({row: 0, col: 0})),
    select,
    createTableFromReference: async (reference: string, hasHeaders: boolean): Promise<WorkbookCreateTableResult> => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const prepared = prepareWorkbookTableCreation(snapshot, {reference, hasHeaders});
      if (!prepared.ok) return prepared;
      const outcome = await owner.execute({command: prepared.command, selectCreatedTableAtEpoch: navigationEpoch});
      return ownData(outcome.status === "rejected" ? {ok: false as const, code: outcome.code} : {ok: true as const});
    },
    commitNameBoxValue: async (value: string): Promise<WorkbookNameBoxCommitResult> => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const submission = prepareWorkbookNameBoxSubmission(snapshot, value);
      if (submission.kind === "noop") return ownData({ok: true, mode: "noop"});
      if (submission.kind === "rejected") return ownData({ok: false, code: submission.code});
      if (submission.kind === "navigate") {
        const result = session.goTo(submission.reference);
        return ownData(result.ok ? {ok: true as const, mode: "goTo" as const} : {ok: false as const, code: result.code});
      }
      const outcome = await owner.execute({command: submission.command, defineNewName: true});
      return ownData(outcome.status === "rejected" ? {ok: false as const, code: outcome.code} : {ok: true as const, mode: "defineNamedRange" as const});
    },
    selectVisibleCells: () => selectMatchingCells((workbook, sheetId, ranges) => workbook.visibleRanges(sheetId, ranges)),
    selectCellsByKind: (kind: WorkbookSpecialCellKind, options?: WorkbookSpecialCellOptions) =>
      selectMatchingCells((workbook, sheetId, ranges) => workbook.specialCellRanges(sheetId, ranges, kind, options)),
    selectCurrentRegion: () => {
      if (disposed) throw new Error("Workbook session is disposed.");
      try {
        const range = runtime.snapshot().currentRegion(selection.activeSheetId, selection.selection.activeCell)
          ?? {start: selection.selection.activeCell, end: selection.selection.activeCell};
        return session.goTo(`${coordToLabel(range.start)}:${coordToLabel(range.end)}`);
      } catch (error) {
        if (error instanceof CalculationLimitError) return ownData({ok: false as const, code: "calculationLimit" as const});
        throw error;
      }
    },
    goToLastCell: () => {
      if (disposed) throw new Error("Workbook session is disposed.");
      try {
        const range = runtime.snapshot().usedRange(selection.activeSheetId);
        return range ? session.goTo(`${coordToLabel(range.end)}:${coordToLabel(range.end)}`) : ownData({ok: false as const, code: "noUsedCell" as const});
      } catch (error) {
        if (error instanceof CalculationLimitError) return ownData({ok: false as const, code: "calculationLimit" as const});
        throw error;
      }
    },
    goTo: (input: string): WorkbookReferenceInputResult => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const workbook = runtime.snapshot(), resolved = resolveWorkbookReferenceInput(workbook, selection.activeSheetId, input);
      if (!resolved.ok) return resolved;
      if (workbook.sheets.find(sheet => sheet.id === resolved.sheetId)?.visibility !== "visible")
        return ownData({ok: false, code: "unknownSheet"});
      const sheet = workbook.sheet(resolved.sheetId);
      const bounds = expandBoundsToMergedRegions(sheet, normalizeBounds(resolved.range));
      const range = {start: bounds.topLeft, end: bounds.bottomRight};
      const next = selectWorkbookSessionRange(workbook.sheets, resolved.sheetId,
        {activeCell: resolveMergeAnchor(sheet, resolved.range.start), ranges: [range]});
      const label = getWorkbookGoToTargetLabel(workbook, selection.activeSheetId, input, resolved);
      const recentChanged = recentGoToTargets[0] !== label;
      if (recentChanged) recentGoToTargets = ownData([label, ...recentGoToTargets.filter(target => target !== label)].slice(0, 12));
      const wasEditing = editing !== null;
      editing = null;
      applySelection(next, wasEditing || recentChanged);
      return ownData({ok: true, sheetId: resolved.sheetId, range});
    },
    execute: (command: WorkbookSessionCommand) => command.kind === "session.duplicateSheet"
      ? duplicateSheet(command.sheetId, command.beforeSheetId)
      : command.kind === "session.formatSelection" ? formatSelection(command.format)
      : command.kind === "session.clearSelection" ? clearSelection(command.mode)
      : command.kind === "session.toggleTextStyle" || command.kind === "session.stepDecimalPlaces" ? relativeFormatSelection(command)
      : command.kind === "session.borderPreset" ? applyBorderPreset(command.preset)
      : owner.execute({command}),
    undo: () => owner.undo(), redo: () => owner.redo(), clearHistory: () => owner.clearHistory(),
    subscribe: (listener: (snapshot: WorkbookSessionSnapshot) => void) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (typeof listener !== "function") throw new TypeError("Expected a session listener.");
      listeners.add(listener);
      return () => {listeners.delete(listener);};
    },
    dispose: () => {
      if (disposed) return;
      disposed = true;
      unsubscribeHistory(); unsubscribeWorkbook(); owner.dispose(); listeners.clear();
    },
  });
  return session;
}
