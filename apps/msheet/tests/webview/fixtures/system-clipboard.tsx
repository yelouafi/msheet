import {useState, useSyncExternalStore} from "react";
import {createRoot} from "react-dom/client";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookGrid} from "../../../src/ui/WorkbookGrid";
import {runWorkbookContextClipboard} from "../../../src/ui/workbook-context-clipboard";
import "../../../src/index.css";

const parameters = new URLSearchParams(location.search), marker = parameters.get("marker") ?? "msheet-clipboard-test";
const session = createWorkbookSession({rows: 30, cols: 12}, error => {throw error;});
const controller = new WorkbookInteractionController(session, error => {throw error;});
const id = "sheet-1";
const focusGrid = () => document.querySelector<HTMLElement>('[data-testid="workbook-grid"]')!.focus();

function Fixture() {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), [status, setStatus] = useState("ready");
  const native = (operation: "copy" | "paste", target: "grid" | "text" = "grid") => {
    if (target === "grid") focusGrid();
    else {
      const text = document.querySelector<HTMLTextAreaElement>('[data-testid="external-text"]')!;
      text.focus(); text.select();
    }
    setStatus(`${target}-${operation}:${document.execCommand(operation)}`);
  };
  return <main style={{padding: 16}}>
    <div style={{display: "flex", gap: 12, marginBottom: 12}}>
      <button data-testid="copy" onClick={() => native("copy")}>Native copy</button>
      <button data-testid="paste" onClick={() => native("paste")}>Native paste</button>
      <button data-testid="context-paste" onClick={() => {
        void runWorkbookContextClipboard("paste", controller, () => true, focusGrid)
          .then(() => setStatus("context-paste:done"), error => setStatus(`error:${String(error)}`));
      }}>Context paste</button>
      <button data-testid="next-target" onClick={() => session.selectCell(id, {row: 8, col: 0})}>Next target</button>
      <button data-testid="text-copy" onClick={() => native("copy", "text")}>Copy external text</button>
      <button data-testid="text-paste" onClick={() => native("paste", "text")}>Paste into text</button>
    </div>
    <output data-testid="status">{status}</output>
    <div style={{height: 420}}><WorkbookGrid session={session} controller={controller}
      viewport={{width: 1000, height: 420, scrollLeft: 0, scrollTop: 0}}
      onOutcome={() => {}} onError={error => setStatus(`error:${String(error)}`)} /></div>
    <textarea data-testid="external-text" defaultValue={`${marker}\t5\t=B9+4`} />
    <output hidden data-testid="cells">{JSON.stringify(snapshot.workbook.document().sheets[id].cells)}</output>
    <output hidden data-testid="values">{JSON.stringify([snapshot.workbook.cell(id, {row: 5, col: 5}), snapshot.workbook.cell(id, {row: 8, col: 2})])}</output>
  </main>;
}

async function start() {
  if (parameters.get("role") === "source") {
    await session.pasteText(`${marker}\t3\t=B1*2`);
    await session.execute({kind: "cells.format", sheetId: id, writes: [{row: 0, col: 1, format: {bold: true}}]});
    await session.execute({kind: "cells.borders", sheetId: id, writes: [{row: 0, col: 1, side: "right", style: {color: "#ff0000", width: 2}}]});
    session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 2}}]});
  } else session.selectCell(id, {row: 5, col: 3});
  createRoot(document.getElementById("root")!).render(<Fixture />);
}
void start();
