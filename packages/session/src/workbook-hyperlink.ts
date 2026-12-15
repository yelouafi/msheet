import {coordToLabel} from "@msheet/core/cell-address";
import {getNamedRangeStorageKey, getVisibleNamedRanges} from "@msheet/core/named-ranges";
import {resolveMergeAnchor} from "@msheet/core/merges";
import {ownData} from "@msheet/core/owned-data";
import type {CellHyperlink, WorkbookCommand} from "@msheet/workbook-runtime";
import type {HyperlinkAuthoringDraft, HyperlinkErrorCode} from "./hyperlink-types";
import {isSupportedExternalHyperlinkUrl, normalizeAuthoredHttpUrl} from "./hyperlink-url";
import {resolveWorkbookReferenceInput, resolveWorkbookReferenceArea} from "./workbook-reference-input";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export interface WorkbookHyperlinkCommand {
  readonly kind: "session.editHyperlink";
  readonly sheetId: string;
  readonly row: number;
  readonly col: number;
  readonly expectedRevision: number;
  /** Null removes the annotation without changing cell content. */
  readonly draft: Readonly<HyperlinkAuthoringDraft> | null;
}
const quoteSheet = (name: string) => `'${name.replace(/'/g, "''")}'`;
const rangeLabel = (link: Extract<CellHyperlink, {kind: "range"}>) => {
  return (link.range ? [link.range] : link.areas).map(range => {
    const start = coordToLabel(range.start), end = coordToLabel(range.end);
    return start === end ? start : `${start}:${end}`;
  }).join(",");
};
const externalUrl = (link: Extract<CellHyperlink, {kind: "external"}>) => link.location
  ? `${link.target.replace(/#.*$/, "")}#${link.location.replace(/^#/, "")}` : link.target;
const fail = (code: HyperlinkErrorCode) => ({ok: false as const, code});

function resolveDraft(snapshot: WorkbookSessionSnapshot, draft: Readonly<HyperlinkAuthoringDraft>) {
  const text = draft.targetText.trim(), workbook = snapshot.workbook;
  if (draft.targetKind !== "sheet" && !text) return fail("missingTarget");
  let hyperlink: CellHyperlink, fallback = text;
  switch (draft.targetKind) {
    case "url": {
      const result = normalizeAuthoredHttpUrl(text);
      if (!result.ok) return result;
      if (!isSupportedExternalHyperlinkUrl(result.value) || /\p{Cc}|\s/u.test(text)) return fail("invalidUrl");
      hyperlink = {kind: "external", target: result.value}; fallback = result.value; break;
    }
    case "email": {
      const address = text.replace(/^mailto:/i, "");
      if (!isSupportedExternalHyperlinkUrl(`mailto:${address}`)) return fail("invalidEmail");
      hyperlink = {kind: "external", target: `mailto:${address}`}; fallback = address; break;
    }
    case "sheet":
    case "range": {
      const sheet = workbook.sheets.find(sheet => sheet.id === draft.sheetId && sheet.visibility === "visible");
      if (!sheet) return fail("unknownSheet");
      const references = draft.targetKind === "sheet" ? ["A1"] : text.split(",").map(value => value.trim());
      const areas = [];
      for (const reference of references) {
        const target = resolveWorkbookReferenceInput(workbook, sheet.id, reference);
        if (!target.ok) return fail("invalidReference");
        if (target.whole) return fail("wholeAxisUnsupported");
        if (!/^\$?[A-Z]+\$?\d+(?:\s*:\s*\$?[A-Z]+\$?\d+)?$/i.test(reference)) return fail("invalidReference");
        areas.push(target.range);
      }
      hyperlink = areas.length === 1 ? {kind: "range", sheetId: sheet.id, range: areas[0]}
        : {kind: "range", sheetId: sheet.id, areas};
      fallback = draft.targetKind === "sheet" ? sheet.name : `${sheet.name}!${text}`; break;
    }
    case "namedRange": {
      const cell = resolveMergeAnchor(workbook.sheet(snapshot.activeSheetId), snapshot.selection.activeCell);
      const existing = workbook.cell(snapshot.activeSheetId, cell)?.hyperlink;
      const scope = existing?.kind === "namedRange" && existing.name.toUpperCase() === text.toUpperCase() ? existing.scope : undefined;
      const name = scope ? workbook.namedRanges[getNamedRangeStorageKey(text, scope)] : getVisibleNamedRanges(workbook.namedRanges, snapshot.activeSheetId)
        .find(name => name.name.toUpperCase() === text.toUpperCase());
      if (!name || name.referenceError) return fail("unknownName");
      const resolved = workbook.staticNamedReference(snapshot.activeSheetId, name.name, scope);
      if (resolved.status !== "resolved" || resolved.areas.length !== 1) return fail("unknownName");
      const area = resolved.areas[0], target = resolveWorkbookReferenceArea(workbook, area.sheetId, area.range);
      if (!target.ok) return fail("unknownName");
      if (!workbook.sheets.some(sheet => sheet.id === target.sheetId && sheet.visibility === "visible")) return fail("unknownSheet");
      hyperlink = {kind: "namedRange", name: name.name, ...(scope ? {scope} : {})}; fallback = name.name; break;
    }
    default: return fail("invalidReference");
  }
  const displayText = draft.displayText || fallback, tooltip = draft.tooltip.trim();
  return {ok: true as const, displayText, hyperlink: {...hyperlink, display: displayText, ...(tooltip ? {tooltip} : {})}};
}

export function getWorkbookHyperlinkReadModel(snapshot: WorkbookSessionSnapshot, draftInput?: Readonly<HyperlinkAuthoringDraft>) {
  const workbook = snapshot.workbook, sheetId = snapshot.activeSheetId, sheet = workbook.sheet(sheetId);
  const cell = resolveMergeAnchor(sheet, snapshot.selection.activeCell), stored = workbook.cell(sheetId, cell), link = stored?.hyperlink;
  const draft: HyperlinkAuthoringDraft = draftInput ? {...draftInput} : {
    displayText: stored?.input || link?.display || "", sheetId: link?.kind === "range" ? link.sheetId : sheetId,
    targetKind: link?.kind === "range" ? "range" : link?.kind === "namedRange" ? "namedRange"
      : link?.kind === "external" && link.target.toLowerCase().startsWith("mailto:") ? "email" : "url",
    targetText: !link ? "" : link.kind === "range" ? rangeLabel(link) : link.kind === "namedRange" ? link.name
      : link.target.toLowerCase().startsWith("mailto:") ? link.target.slice(7) : externalUrl(link), tooltip: link?.tooltip ?? "",
  };
  const enabled = stored?.formulaHyperlinkTarget === undefined && !snapshot.editing && (!sheet.protection || sheet.protection.permissions.insertHyperlinks && workbook.format(sheetId, cell).format?.locked === false);
  const resolved = resolveDraft(snapshot, draft);
  const errorCode = snapshot.editing ? "editing" as const : !enabled ? "writeRejected" as const : resolved.ok ? null : resolved.code;
  const base = {kind: "session.editHyperlink" as const, sheetId, ...cell, expectedRevision: workbook.revision};
  return ownData({activeCell: {sheetId, ...cell}, existing: !!link || stored?.formulaHyperlinkTarget !== undefined, enabled, draft, errorCode,
    command: !errorCode ? {...base, draft} : null,
    removeCommand: enabled && link ? {...base, draft: null} : undefined,
    sheets: workbook.sheets.filter(sheet => sheet.visibility === "visible").map(sheet => ({id: sheet.id, name: sheet.name})),
    namedRangeNames: [...new Set([...getVisibleNamedRanges(workbook.namedRanges, sheetId).filter(name => !name.referenceError && resolveWorkbookReferenceInput(workbook, sheetId, name.name).ok)
      .map(name => name.name), ...(link?.kind === "namedRange" && link.scope ? [link.name] : [])])].sort((a, b) => a.localeCompare(b))});
}

/** Runs inside the session queue, before either half of the edit is published. */
export function prepareWorkbookHyperlink(snapshot: WorkbookSessionSnapshot, command: WorkbookHyperlinkCommand) {
  const rejected = (code: string) => ({status: "rejected" as const, code, message: "The hyperlink could not be changed."});
  if (command.expectedRevision !== snapshot.workbook.revision) return rejected("staleRevision");
  const model = getWorkbookHyperlinkReadModel(snapshot);
  if (snapshot.editing) return rejected("editing");
  if (command.sheetId !== model.activeCell.sheetId || command.row !== model.activeCell.row || command.col !== model.activeCell.col) return rejected("notActiveCell");
  if (!model.enabled) return rejected("writeRejected");
  if (command.draft === null) return model.existing
    ? {status: "prepared" as const, command: {kind: "cells.annotate" as const, sheetId: command.sheetId, writes: [{row: command.row, col: command.col, hyperlink: null}]}}
    : rejected("noHyperlink");
  const resolved = resolveDraft(snapshot, command.draft);
  if (!resolved.ok) return rejected(resolved.code);
  const writes = [{row: command.row, col: command.col, input: resolved.displayText, interpretation: "text" as const}];
  const changedText = snapshot.workbook.cell(command.sheetId, command)?.input !== resolved.displayText;
  const next: WorkbookCommand = {kind: "workbook.batch", commands: [
    ...(changedText ? [{kind: "cells.write" as const, sheetId: command.sheetId, writes}] : []),
    {kind: "cells.annotate", sheetId: command.sheetId, writes: [{row: command.row, col: command.col, hyperlink: resolved.hyperlink}]},
  ]};
  return {status: "prepared" as const, command: next};
}

/** External destinations are data for a browser effect; internal targets stay semantic. */
export function getWorkbookHyperlinkDestination(snapshot: WorkbookSessionSnapshot, sourceTarget?: {readonly sheetId: string; readonly cell: {readonly row: number; readonly col: number}}) {
  if (snapshot.editing) return fail("editing");
  const workbook = snapshot.workbook, sheetId = sourceTarget?.sheetId ?? snapshot.activeSheetId;
  const sheetInfo = workbook.sheets.find(sheet => sheet.id === sheetId && sheet.visibility === "visible");
  if (!sheetInfo) return fail("unknownSheet");
  const requested = sourceTarget?.cell ?? snapshot.selection.activeCell;
  if (!Number.isSafeInteger(requested.row) || !Number.isSafeInteger(requested.col)
    || requested.row < 0 || requested.col < 0 || requested.row >= sheetInfo.rows || requested.col >= sheetInfo.columns) return fail("invalidReference");
  const cell = resolveMergeAnchor(workbook.sheet(sheetId), requested);
  const stored = workbook.cell(sheetId,cell),formulaTarget=stored?.formulaHyperlinkTarget;
  if(formulaTarget!==undefined){
    if(formulaTarget.startsWith("#")){
      const target=resolveWorkbookReferenceInput(workbook,sheetId,formulaTarget.slice(1));
      if(!target.ok)return fail("invalidReference");
      if(!workbook.sheets.some(sheet=>sheet.id===target.sheetId&&sheet.visibility==="visible"))return fail("unknownSheet");
      return ownData({ok:true as const,kind:"internal" as const,sheetId:target.sheetId,selection:{activeCell:target.range.start,ranges:[{...target.range, ...(target.whole ? {whole: target.whole} : {})}]}});
    }
    return /^https?:/i.test(formulaTarget)&&isSupportedExternalHyperlinkUrl(formulaTarget)
      ?ownData({ok:true as const,kind:"external" as const,url:formulaTarget}):fail("unsafeProtocol");
  }
  const link = stored?.hyperlink;
  if (!link) return fail("noHyperlink");
  if (link.kind === "external") {
    const url = externalUrl(link);
    return isSupportedExternalHyperlinkUrl(url) ? ownData({ok: true as const, kind: "external" as const, url}) : fail("unsafeProtocol");
  }
  const sheet = link.kind === "range" ? workbook.sheets.find(sheet => sheet.id === link.sheetId && sheet.visibility === "visible") : null;
  if (link.kind === "range" && !sheet) return fail("unknownSheet");
  if (link.kind === "range") {
    const ranges = [];
    for (const range of link.range ? [link.range] : link.areas) {
      const result = resolveWorkbookReferenceInput(workbook, sheet!.id, `${quoteSheet(sheet!.name)}!${coordToLabel(range.start)}:${coordToLabel(range.end)}`);
      if (!result.ok) return fail("invalidReference");
      ranges.push({...result.range, ...(result.whole ? {whole: result.whole} : {})});
    }
    return ownData({ok: true as const, kind: "internal" as const, sheetId: sheet!.id, selection: {activeCell: ranges[0].start, ranges}});
  }
  if (link.scope) {
    const scope = link.scope;
    if (scope.kind === "worksheet" && !workbook.sheets.some(sheet => sheet.id === scope.sheetId)) return fail("unknownSheet");
    const resolved = workbook.staticNamedReference(sheetId, link.name, link.scope);
    if (resolved.status !== "resolved" || !resolved.areas.length) return fail("invalidReference");
    const targetSheet = workbook.sheets.find(sheet => sheet.id === resolved.areas[0].sheetId && sheet.visibility === "visible");
    if (!targetSheet) return fail("unknownSheet");
    const ranges = [];
    for (const area of resolved.areas) {
      if (area.sheetId !== targetSheet.id) return fail("invalidReference");
      const target = resolveWorkbookReferenceArea(workbook, area.sheetId, area.range);
      if (!target.ok) return fail("invalidReference");
      ranges.push({...target.range, ...(target.whole ? {whole: target.whole} : {})});
    }
    return ownData({ok: true as const, kind: "internal" as const, sheetId: targetSheet.id, selection: {activeCell: ranges[0].start, ranges}});
  }
  const target = resolveWorkbookReferenceInput(workbook, sheetId, link.name);
  if (!target.ok) return fail("invalidReference");
  if (!workbook.sheets.some(sheet => sheet.id === target.sheetId && sheet.visibility === "visible")) return fail("unknownSheet");
  return ownData({ok: true as const, kind: "internal" as const, sheetId: target.sheetId, selection: {activeCell: target.range.start, ranges: [{...target.range, ...(target.whole ? {whole: target.whole} : {})}]}});
}

export type WorkbookHyperlinkReadModel = ReturnType<typeof getWorkbookHyperlinkReadModel>;
