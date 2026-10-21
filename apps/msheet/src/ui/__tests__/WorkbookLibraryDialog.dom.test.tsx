// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {useState} from "react";
import {afterEach, expect, it} from "vitest";
import {WorkbookLibraryDialog, type WorkbookLibraryControls} from "../WorkbookLibraryDialog";
afterEach(cleanup);

const library: WorkbookLibraryControls = {activeId: "active", list: async () => [], open: async () => {}, rename: async () => {},
  duplicate: async () => {}, remove: async () => {}, download: async () => {}, reloadSaved: async () => {}, saveAsNew: async () => {}};

function Host({onNewWorkbook}: {onNewWorkbook(): Promise<void>}) {
  const [open, setOpen] = useState(false), [closes, setCloses] = useState(0);
  return <>
    <button type="button" onClick={() => setOpen(true)}>Workbooks</button>
    <output data-testid="closes">{closes}</output>
    {open ? <WorkbookLibraryDialog library={library} displayLanguage="en" onImport={() => {}} onNewWorkbook={onNewWorkbook}
      onClose={() => {setCloses(count => count + 1); setOpen(false);}} /> : null}
  </>;
}

it("stays open with focus inside while an action runs, then closes on Escape and returns focus to its opener", async () => {
  let settle!: () => void;
  const view = render(<Host onNewWorkbook={() => new Promise<void>(resolve => {settle = resolve;})} />);
  const opener = view.getByRole("button", {name: "Workbooks"});
  opener.focus(); fireEvent.click(opener);
  const dialog = view.getByRole("dialog", {name: "Workbooks"});
  const create = view.getByRole("button", {name: "New workbook"}) as HTMLButtonElement;
  await waitFor(() => expect(create.disabled).toBe(false));
  await waitFor(() => expect(document.activeElement).toBe(view.getByRole("button", {name: "Close"})));
  fireEvent.click(create);
  expect(dialog.getAttribute("aria-busy")).toBe("true");
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  await act(async () => {await new Promise(resolve => requestAnimationFrame(resolve));});
  expect(view.getAllByRole("dialog")).toHaveLength(1);
  expect(view.getByTestId("closes").textContent).toBe("0");
  expect(dialog.contains(document.activeElement)).toBe(true);
  await act(async () => {settle();});
  await waitFor(() => expect((view.getByRole("button", {name: "Close"}) as HTMLButtonElement).disabled).toBe(false));
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  expect(view.queryAllByRole("dialog")).toHaveLength(0);
  expect(view.getByTestId("closes").textContent).toBe("1");
  await waitFor(() => expect(document.activeElement).toBe(opener));
});
