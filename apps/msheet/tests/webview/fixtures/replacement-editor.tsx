import {WorkbookPasteSpecialDialog} from "../../../src/ui/WorkbookPasteSpecialControls";
import {getWorkbookPasteSpecialReadModel, type WorkbookSession} from "@msheet/session";
import { StrictMode, useState, useSyncExternalStore } from "react";
import { createRoot } from "react-dom/client";
import { createWorkbookSession } from "@msheet/session";
import { WorkbookInteractionController } from "@msheet/interaction";
import { WorkbookGrid } from "../../../src/ui/WorkbookGrid";
import "../../../src/index.css";
import { FULL_PRESET_FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";

const session = createWorkbookSession({rows: 100, cols: 30, formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS}, error => {throw error;});
const controller = new WorkbookInteractionController(session, error => {throw error;});
session.beginEdit("short");
function Fixture() {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const [error, setError] = useState("");
  const zoom = snapshot.workbook.sheet(snapshot.activeSheetId).zoom / 100;
  const b2Value = snapshot.workbook.cell("sheet-1", {row: 1, col: 1})?.value;

  return <main style={{padding: 24}}>
    <div style={{display: "flex", gap: 16, marginBottom: 24, flexWrap: "wrap"}}>
      <button onClick={() => session.setEditInput("A long first line that must remain fully visible\nA second line\nA third line")}>Long draft</button>
      <button onClick={() => session.setEditInput("short")}>Short draft</button>
      <button onClick={() => {void session.execute({kind: "sheet.setZoom", sheetId: snapshot.activeSheetId, zoom: zoom === 1 ? 200 : 100});}}>Toggle zoom</button>
      <button data-testid="completion-draft" onClick={() => session.setEditInput("=SU")}>Completion draft</button>
      <button data-testid="autofill-setup" onClick={async () => {session.cancelEdit(); await session.pasteText("1\n3");}}>Autofill setup</button>
      <button data-testid="clipboard-setup" onClick={async () => {session.cancelEdit(); await session.pasteText("3\t=A1*2");}}>Clipboard setup</button>
      <button data-testid="clipboard-multi-setup" onClick={async () => {
        session.cancelEdit(); await session.pasteText("3\t=A1*2\nsecret\tsecret\n7\t=A3*2");
        session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [
          {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, {start: {row: 2, col: 0}, end: {row: 2, col: 1}},
        ]});
      }}>Multi-range clipboard</button>
      <button data-testid="clipboard-target" onClick={async () => {
        await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "99"}]});
        await session.selectCell("sheet-1", {row: 3, col: 2});
      }}>Clipboard target</button>
      <button data-testid="signature-draft" onClick={() => session.setEditInput("=SUBTOTAL(9,A1:A3)", 11)}>Signature draft</button>
      <button data-testid="frozen-draft" onClick={async () => {
        try {
          session.cancelEdit();
          await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 1});
          await session.selectCell("sheet-1", {row: 1, col: 1}); session.beginEdit("Frozen-pane body editor");
        } catch (value) {setError(String(value));}
      }}>Frozen draft</button>
      <button data-testid="checkbox-setup" onClick={async () => {
        try {
          session.cancelEdit();
          await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
            ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}], condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject",
          }});
        } catch (value) {setError(String(value));}
      }}>Checkbox</button>
      <button data-testid="table-totals-setup" onClick={async () => {
        try {
          session.cancelEdit();
          await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "3"}, {row: 2, col: 1, input: "7"}]});
          await session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
          const tableId = Object.keys(session.snapshot().workbook.tables)[0];
          await session.execute({kind: "table.setTotalsVisible", tableId, visible: true});
          await session.selectCell("sheet-1", {row: 3, col: 1});
        } catch (value) {setError(String(value));}
      }}>Table totals</button>
      <button data-testid="table-color-setup" onClick={async () => {
        try {
          session.cancelEdit();
          await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "3"}, {row: 2, col: 1, input: "7"}]});
          await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 2, col: 1, format: {bgColor: "#ff0000"}}]});
          await session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
          await session.execute({kind: "table.setStyle", tableId: Object.keys(session.snapshot().workbook.tables)[0], options: {bandedRows: false}});
        } catch (value) {setError(String(value));}
      }}>Table colors</button>
      <button data-testid="range-filter-setup" onClick={async () => {
        try {
          session.cancelEdit();
          await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "3"}, {row: 2, col: 1, input: "7"}]});
          await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 2, col: 1, format: {bgColor: "#ff0000"}}]});
          await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "Amount"}, {row: 3, col: 1, input: "0"}]});
          await session.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1", filterId: "region"}, range: {start: {row: 0, col: 1}, end: {row: 3, col: 1}}, hasHeaders: true, hasTotals: true, criteria: {}});
        } catch (value) {setError(String(value));}
      }}>Range filters</button>
      <output hidden data-testid="table-range">{JSON.stringify(Object.values(snapshot.workbook.tables)[0]?.range ?? null)}</output>
      <output hidden data-testid="cell-a5">{snapshot.workbook.cell("sheet-1", {row: 4, col: 0})?.input ?? ""}</output>
      <output hidden data-testid="selection">{JSON.stringify(snapshot.selection.ranges)}</output>
      <output data-testid="active-cell">{snapshot.selection.activeCell.row},{snapshot.selection.activeCell.col}</output>
      <output data-testid="cell-b2">{typeof b2Value === "object" ? JSON.stringify(b2Value) : String(b2Value ?? "")}</output>
      <output hidden data-testid="cell-b4">{JSON.stringify(snapshot.workbook.cell("sheet-1", {row: 3, col: 1})?.value ?? null)}</output>
      <output hidden data-testid="clipboard-mode">{snapshot.clipboard?.mode ?? ""}</output>
      <output hidden data-testid="clipboard-result">{JSON.stringify(snapshot.workbook.cell("sheet-1", {row: 3, col: 3}) ?? null)}</output>
      <output hidden data-testid="clipboard-multi-result">{JSON.stringify(snapshot.workbook.cell("sheet-1", {row: 5, col: 3}) ?? null)}</output>
      <output hidden data-testid="filtered-rows">{JSON.stringify(snapshot.workbook.sheet("sheet-1").filteredRows)}</output>
      <output data-testid="undo-depth">{snapshot.history.undoDepth}</output>
      <output data-testid="zoom">{zoom}</output>
      <output data-testid="error">{error}</output>
    </div>
    {new URLSearchParams(location.search).has("pasteSpecial") ? <PasteSpecialLauncher session={session}
      onOutcome={outcome => {if (outcome?.status === "rejected") setError(outcome.code);}} onError={value => setError(String(value))} /> : null}
    <WorkbookGrid session={session} controller={controller} viewport={{width: 1000, height: 480, scrollLeft: 0, scrollTop: 0}}
      onOutcome={outcome => {if (outcome?.status === "rejected") setError(outcome.code);}}
      onError={value => setError(String(value))} />
  </main>;
}
/** Opens the Paste special dialog, as Edit > Paste special > More paste options does in the app. */
function PasteSpecialLauncher({session, onOutcome, onError}: {session: WorkbookSession;
  onOutcome: (outcome: Awaited<ReturnType<WorkbookSession["execute"]>>) => void; onError: (error: unknown) => void}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), [open, setOpen] = useState(false);
  return <>
    <button type="button" data-testid="workbook-paste-special-open" disabled={!getWorkbookPasteSpecialReadModel(snapshot).enabled} onClick={() => setOpen(true)}>Paste special</button>
    {open ? <WorkbookPasteSpecialDialog session={session} displayLanguage="en" onOutcome={onOutcome} onError={onError} onClose={() => setOpen(false)}
      returnFocusToGrid={() => document.querySelector<HTMLElement>('[data-testid="workbook-grid"]')?.focus()} /> : null}
  </>;
}
createRoot(document.getElementById("root")!).render(<StrictMode><Fixture /></StrictMode>);
