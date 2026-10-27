// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {StrictMode} from "react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {runAppMenuCommand} from "./workbook-toolbar-test-helpers";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";

// The named-range manager is a Draft + Save inspector panel (docs/named-range-manager.md): a list, then an editor whose
// draft holds the changed fields; Save sends the revision the draft was edited on.
afterEach(() => {cleanup(); localStorage.clear(); vi.restoreAllMocks();});
const sheetId = "sheet-1", key = getNamedRangeStorageKey, scope = {kind: "workbook" as const};
const nextFrame = () => act(() => new Promise<void>(done => requestAnimationFrame(() => done())));

async function setup(displayLanguage: "en" | "fr" = "en") {
  mockGridLayout();
  const session = createWorkbookSession({rows: 40, cols: 18}, () => {});
  await session.pasteText("4\t=Amount*2\t7");
  for (const [name, reference] of [["Amount", "A1"], ["Price", "C1"]]) {
    expect(await session.dispatchNamedRangeCommand({kind: "createNamedRange", name, scope, reference})).toMatchObject({ok: true});
  }
  session.select(sheetId, {activeCell: {row: 1, col: 2}, ranges: [{start: {row: 1, col: 2}, end: {row: 2, col: 2}}]});
  const controller = new WorkbookInteractionController(session, () => {});
  const view = render(<StrictMode><WorkbookWorkspace session={session} controller={controller} displayLanguage={displayLanguage}
    viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} onError={() => {}} /></StrictMode>);
  const panel = () => view.queryByRole("complementary", {name: displayLanguage === "en" ? "Named range manager" : "Gestionnaire de plages nommées"});
  const inPanel = () => within(panel()!);
  const open = async () => {runAppMenuCommand(view.container, "named-range-manager"); await waitFor(() => expect(panel()).not.toBeNull());};
  const field = (id: "name" | "reference" | "comment" | "scope") => inPanel().getByTestId(`named-range-${id}`) as HTMLInputElement;
  const listed = () => within(inPanel().getByRole("listbox", {name: "Defined names"})).getAllByRole("option");
  const option = (name: string) => within(inPanel().getByRole("listbox")).getByRole("option", {name: new RegExp(`^${name}`)});
  const target = () => inPanel().getByTestId("panel-target").textContent;
  const save = () => inPanel().getByTestId("named-range-save") as HTMLButtonElement;
  const notice = () => view.queryByTestId("inspector-notice");
  const names = () => session.snapshot().workbook.namedRanges;
  const dispose = () => act(async () => {view.unmount(); controller.dispose(); session.dispose();});
  return {session, view, panel, inPanel, open, field, listed, option, target, save, notice, names, dispose};
}

it("opens from the Data menu beside the grid with the list, the first name in the editor and focus on it", async () => {
  const {view, inPanel, open, field, listed, option, target, save, dispose} = await setup();
  try {
    await open();
    expect(view.queryAllByRole("dialog")).toHaveLength(0);
    expect(listed().map(item => item.textContent)).toEqual(["Amount='Sheet1'!$A$1Workbook", "Price='Sheet1'!$C$1Workbook"]);
    expect(target()).toBe("Amount · Scope: Workbook");
    expect(field("name").value).toBe("Amount");
    expect(field("reference").value).toBe("='Sheet1'!$A$1");
    expect((inPanel().getByTestId("named-range-value") as HTMLInputElement).value).toBe("4");
    expect(save().disabled).toBe(true);
    await waitFor(() => expect(document.activeElement).toBe(option("Amount")));
  } finally {await dispose();}
});

it("selects a name, saves an edit in one history step, then Cancel discards a draft and returns to the grid", async () => {
  const {session, view, panel, open, field, option, target, save, names, dispose} = await setup();
  try {
    await open();
    fireEvent.click(option("Price"));
    expect(target()).toBe("Price · Scope: Workbook");
    expect(option("Price").getAttribute("aria-selected")).toBe("true");
    const undoDepth = session.snapshot().history.undoDepth;
    fireEvent.change(field("comment"), {target: {value: "Unit price"}});
    expect(save().disabled).toBe(false);
    fireEvent.click(save());
    await waitFor(() => expect(names()[key("Price")].comment).toBe("Unit price"));
    expect(session.snapshot().history.undoDepth).toBe(undoDepth + 1);
    await waitFor(() => expect(save().disabled).toBe(true));
    await nextFrame();
    expect(document.activeElement).toBe(option("Price"));
    // A draft is discarded by Cancel, which closes the panel.
    fireEvent.change(field("comment"), {target: {value: "Not saved"}});
    fireEvent.click(within(panel()!).getByRole("button", {name: "Cancel"}));
    await waitFor(() => expect(panel()).toBeNull());
    expect(names()[key("Price")].comment).toBe("Unit price");
    expect(document.activeElement).toBe(view.getByTestId("workbook-grid"));
  } finally {await dispose();}
});

it("blocks choosing another name or a rail switch while dirty: Revert lets the choice through, Save the switch", async () => {
  const {view, panel, inPanel, open, field, option, target, save, names, dispose} = await setup();
  try {
    await open();
    fireEvent.change(field("comment"), {target: {value: "Draft"}});
    fireEvent.click(option("Price"));
    await waitFor(() => expect(view.getByTestId("panel-draft-blocked").textContent).toBe("Save or revert to continue.Revert"));
    expect(target()).toBe("Amount · Scope: Workbook");
    expect(field("comment").value).toBe("Draft");
    fireEvent.click(within(view.getByTestId("panel-draft-blocked")).getByRole("button", {name: "Revert"}));
    await waitFor(() => expect(target()).toBe("Price · Scope: Workbook"));
    expect(field("comment").value).toBe("");
    expect(view.queryByTestId("panel-draft-blocked")).toBeNull();
    // New waits the same way.
    fireEvent.change(field("comment"), {target: {value: "Price draft"}});
    fireEvent.click(inPanel().getByTestId("named-range-new"));
    await waitFor(() => expect(view.getByTestId("panel-draft-blocked")).toBeTruthy());
    expect(target()).toBe("Price · Scope: Workbook");
    // Data validation waits behind the draft; Save commits it and the switch proceeds.
    runAppMenuCommand(view.container, "data-validation");
    expect(panel()).not.toBeNull();
    fireEvent.click(save());
    await waitFor(() => expect(view.queryByRole("complementary", {name: "Data validation"})).not.toBeNull());
    expect(names()[key("Price")].comment).toBe("Price draft");
    expect(panel()).toBeNull();
  } finally {await dispose();}
});

it("creates a new name from the current selection, focusing its name, and then edits it", async () => {
  const {session, inPanel, open, field, listed, option, target, save, names, dispose} = await setup();
  try {
    await open();
    act(() => session.select(sheetId, {activeCell: {row: 4, col: 1}, ranges: [{start: {row: 4, col: 1}, end: {row: 5, col: 2}}]}));
    fireEvent.click(inPanel().getByTestId("named-range-new"));
    expect(target()).toBe("New name");
    expect(field("name").value).toBe("");
    expect(field("reference").value).toBe("='Sheet1'!$B$5:$C$6");
    expect(field("scope").disabled).toBe(false);
    expect(save().disabled).toBe(true);
    await nextFrame();
    expect(document.activeElement).toBe(field("name"));
    expect(option("Amount").getAttribute("aria-selected")).toBe("false");
    fireEvent.change(field("name"), {target: {value: "Block"}});
    fireEvent.change(field("scope"), {target: {value: `worksheet:${sheetId}`}});
    fireEvent.click(save());
    await waitFor(() => expect(names()[key("Block", {kind: "worksheet", sheetId})]).toMatchObject({start: {row: 4, col: 1}, end: {row: 5, col: 2}}));
    await waitFor(() => expect(target()).toBe("Block · Scope: Sheet1"));
    expect(option("Block").getAttribute("aria-selected")).toBe("true");
    expect(field("scope").disabled).toBe(true);
    expect(listed()).toHaveLength(3);
  } finally {await dispose();}
});

it("shows the re-resolved Refers to after a row insert while dirty, rejects the stale save with a notice, then saves", async () => {
  const {session, view, open, field, save, notice, names, dispose} = await setup();
  try {
    await open();
    fireEvent.change(field("comment"), {target: {value: "Draft"}});
    await act(async () => {expect((await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1})).status).toBe("committed");});
    expect(field("reference").value).toBe("='Sheet1'!$A$2");
    expect(field("comment").value).toBe("Draft");
    fireEvent.click(save());
    await waitFor(() => expect(within(notice()!).getByTestId("workbook-message-text").textContent)
      .toBe("The workbook changed. Check “Refers to” and save again."));
    expect(names()[key("Amount")].comment).toBeUndefined();
    expect(field("comment").value).toBe("Draft");
    expect(view.queryByTestId("named-range-error")).toBeNull();
    fireEvent.click(save());
    await waitFor(() => expect(names()[key("Amount")]).toMatchObject({comment: "Draft", start: {row: 1, col: 0}, end: {row: 1, col: 0}}));
  } finally {await dispose();}
});

it("rejects a save queued behind a command that was not awaited, keeping the draft", async () => {
  const {session, open, field, save, notice, names, dispose} = await setup();
  try {
    await open();
    fireEvent.change(field("comment"), {target: {value: "Draft"}});
    let queued!: ReturnType<typeof session.execute>;
    await act(async () => {
      queued = session.execute({kind: "cells.write", sheetId, writes: [{row: 9, col: 0, input: "x"}]});
      fireEvent.click(save());
      expect((await queued).status).toBe("committed");
    });
    await waitFor(() => expect(notice()).not.toBeNull());
    expect(names()[key("Amount")].comment).toBeUndefined();
    expect(field("comment").value).toBe("Draft");
  } finally {await dispose();}
});

it("rejects a save after an undo while dirty and keeps the draft", async () => {
  const {session, open, field, save, notice, names, dispose} = await setup();
  try {
    await open();
    fireEvent.change(field("name"), {target: {value: "Total"}});
    await act(async () => {await session.undo();});
    // The undo removed Price; Amount and its draft stay.
    expect(Object.keys(names())).toEqual([key("Amount")]);
    fireEvent.click(save());
    await waitFor(() => expect(notice()).not.toBeNull());
    expect(Object.keys(names())).toEqual([key("Amount")]);
    expect(field("name").value).toBe("Total");
  } finally {await dispose();}
});

it("keeps the draft of a name whose sheet was deleted: the stale save posts a notice, the next one an inline error", async () => {
  const {session, inPanel, open, field, listed, option, save, notice, names, dispose} = await setup();
  try {
    await act(async () => {await session.createSheet("Data");});
    const local = {kind: "worksheet" as const, sheetId: "sheet-2"};
    await act(async () => {expect(await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Local", scope: local, reference: "='Sheet1'!$A$1"})).toMatchObject({ok: true});});
    await open();
    fireEvent.click(option("Local"));
    fireEvent.change(field("comment"), {target: {value: "Draft"}});
    await act(async () => {expect((await session.execute({kind: "sheet.delete", sheetId: "sheet-2"})).status).toBe("committed");});
    expect(listed().map(item => item.textContent?.split("=")[0])).toEqual(["Amount", "Price"]);
    expect(field("comment").value).toBe("Draft");
    fireEvent.click(save());
    await waitFor(() => expect(notice()).not.toBeNull());
    fireEvent.click(save());
    await waitFor(() => expect(inPanel().getByTestId("named-range-error").textContent).toBe("The referenced worksheet does not exist."));
    expect(Object.keys(names()).sort()).toEqual([key("Amount"), key("Price")]);
    // Revert lets the editor show a name that exists.
    fireEvent.keyDown(field("comment"), {key: "Escape"});
    await waitFor(() => expect(field("name").value).toBe("Amount"));
  } finally {await dispose();}
});

it("renames a name that a formula uses, and undo restores both", async () => {
  const {session, open, field, target, save, names, dispose} = await setup();
  try {
    await open();
    const before = session.snapshot().workbook.document();
    fireEvent.change(field("name"), {target: {value: "Total"}});
    fireEvent.click(save());
    await waitFor(() => expect(Object.keys(names()).sort()).toEqual([key("Price"), key("Total")]));
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})).toMatchObject({input: "=Total*2", value: {kind: "number", value: 8}});
    await waitFor(() => expect(target()).toBe("Total · Scope: Workbook"));
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before);
    // The renamed name is gone again: the clean editor shows the first name.
    await waitFor(() => expect(target()).toBe("Amount · Scope: Workbook"));
  } finally {await dispose();}
});

it("selects several names by pointer and keyboard and deletes the removable ones in one undo step", async () => {
  const {session, view, inPanel, open, field, listed, option, target, names, dispose} = await setup();
  try {
    await act(async () => {
      expect(await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Units", scope, reference: "D1"})).toMatchObject({ok: true});
      expect((await session.execute({kind: "table.create", sheetId, start: {row: 4, col: 0}, end: {row: 5, col: 1}, name: "Sales"})).status).toBe("committed");
    });
    await open();
    const selectedNames = () => listed().filter(item => item.getAttribute("aria-selected") === "true").map(item => item.textContent?.split("=")[0]);
    expect(inPanel().getByRole("listbox").getAttribute("aria-multiselectable")).toBe("true");
    // Shift+click selects the range from Amount; Ctrl+click takes Price out again.
    fireEvent.click(option("Sales"), {shiftKey: true});
    expect(selectedNames()).toEqual(["Amount", "Price", "Sales"]);
    expect(target()).toBe("3 names selected");
    expect(inPanel().queryByTestId("named-range-editor")).toBeNull();
    // Nothing to save while several names are selected: the Save/Cancel footer is gone.
    expect(inPanel().queryByTestId("named-range-save")).toBeNull();
    expect(inPanel().queryByTestId("named-range-cancel")).toBeNull();
    expect(inPanel().getByTestId("named-range-batch").textContent).toContain("Table names and generated names are not deleted.");
    expect(inPanel().getByTestId("named-range-delete-batch").textContent).toBe("Delete 2 names");
    fireEvent.click(option("Price"), {ctrlKey: true});
    expect(selectedNames()).toEqual(["Amount", "Sales"]);
    expect(inPanel().getByTestId("named-range-delete-batch").textContent).toBe("Delete 1 name");
    // Keyboard: a plain arrow selects one name, Shift+arrows extend, Ctrl+Space toggles.
    const list = inPanel().getByRole("listbox");
    fireEvent.keyDown(list, {key: "Home"});
    expect(selectedNames()).toEqual(["Amount"]);
    expect(field("name").value).toBe("Amount");
    expect(inPanel().getByTestId("named-range-save")).toBeTruthy();
    fireEvent.keyDown(list, {key: "ArrowDown", shiftKey: true});
    fireEvent.keyDown(list, {key: "ArrowDown", shiftKey: true});
    fireEvent.keyDown(list, {key: "ArrowDown", shiftKey: true});
    expect(selectedNames()).toEqual(["Amount", "Price", "Sales", "Units"]);
    fireEvent.keyDown(list, {key: " ", ctrlKey: true});
    expect(selectedNames()).toEqual(["Amount", "Price", "Sales"]);
    fireEvent.keyDown(list, {key: " ", ctrlKey: true});
    expect(target()).toBe("4 names selected");
    const before = session.snapshot().workbook.document(), undoDepth = session.snapshot().history.undoDepth;
    expect(inPanel().getByTestId("named-range-delete-batch").textContent).toBe("Delete 3 names");
    fireEvent.click(inPanel().getByTestId("named-range-delete-batch"));
    await waitFor(() => expect(Object.keys(names())).toEqual([]));
    // The table name stays and is shown next.
    expect(Object.values(session.snapshot().workbook.tables).map(table => table.name)).toEqual(["Sales"]);
    await waitFor(() => expect(target()).toBe("Sales · Scope: Workbook"));
    expect(listed().map(item => item.textContent?.split("=")[0])).toEqual(["Sales"]);
    expect(session.snapshot().history.undoDepth).toBe(undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(listed().map(item => item.textContent?.split("=")[0])).toEqual(["Amount", "Price", "Sales", "Units"]);
    expect(view.queryByTestId("named-range-error")).toBeNull();
  } finally {await dispose();}
});

it("blocks a multi-selection while the draft is dirty, like a single choice", async () => {
  const {view, inPanel, open, field, option, target, dispose} = await setup();
  try {
    await open();
    fireEvent.change(field("comment"), {target: {value: "Draft"}});
    fireEvent.click(option("Price"), {shiftKey: true});
    await waitFor(() => expect(view.getByTestId("panel-draft-blocked")).toBeTruthy());
    expect(target()).toBe("Amount · Scope: Workbook");
    expect(inPanel().queryByTestId("named-range-batch")).toBeNull();
    fireEvent.click(within(view.getByTestId("panel-draft-blocked")).getByRole("button", {name: "Revert"}));
    await waitFor(() => expect(target()).toBe("2 names selected"));
    expect(inPanel().getByTestId("named-range-delete-batch").textContent).toBe("Delete 2 names");
  } finally {await dispose();}
});

it("drops a field restored to its published value from the draft, so a row insert moves it and Save keeps the move", async () => {
  const {session, open, field, save, notice, names, dispose} = await setup();
  try {
    await open();
    fireEvent.change(field("reference"), {target: {value: "='Sheet1'!$A$3"}});
    fireEvent.change(field("reference"), {target: {value: "='Sheet1'!$A$1"}});
    fireEvent.change(field("comment"), {target: {value: "Draft"}});
    await act(async () => {expect((await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1})).status).toBe("committed");});
    expect(field("reference").value).toBe("='Sheet1'!$A$2");
    fireEvent.click(save());
    await waitFor(() => expect(notice()).not.toBeNull());
    fireEvent.click(save());
    await waitFor(() => expect(names()[key("Amount")]).toMatchObject({comment: "Draft", start: {row: 1, col: 0}, end: {row: 1, col: 0}}));
  } finally {await dispose();}
});

it("leaves the draft clean when its only edit is restored, and the field follows later publications", async () => {
  const {session, open, field, save, dispose} = await setup();
  try {
    await open();
    fireEvent.change(field("reference"), {target: {value: "='Sheet1'!$A$3"}});
    expect(save().disabled).toBe(false);
    fireEvent.change(field("reference"), {target: {value: "='Sheet1'!$A$1"}});
    expect(save().disabled).toBe(true);
    await act(async () => {expect((await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 2})).status).toBe("committed");});
    expect(field("reference").value).toBe("='Sheet1'!$A$3");
    expect(save().disabled).toBe(true);
  } finally {await dispose();}
});

it("gives Escape to the command finder opened over an active Refers to pick, keeping the pick, its preview and the draft", async () => {
  const {session, view, inPanel, open, field, dispose} = await setup();
  try {
    await open();
    fireEvent.change(field("comment"), {target: {value: "Draft"}});
    fireEvent.click(inPanel().getByTestId("named-range-reference-pick"));
    act(() => session.select(sheetId, {activeCell: {row: 3, col: 3}, ranges: [{start: {row: 3, col: 3}, end: {row: 4, col: 4}}]}));
    expect(field("reference").value).toBe("='Sheet1'!$D$4:$E$5");
    fireEvent.click(view.getByTestId("workbook-command-finder-open"));
    await nextFrame();
    fireEvent.keyDown(view.getByTestId("command-finder-input"), {key: "Escape"});
    expect(view.queryByRole("dialog", {name: "Command finder"})).toBeNull();
    expect(field("reference").getAttribute("data-picking")).toBe("true");
    expect(session.snapshot().referencePick).not.toBeNull();
    expect(field("reference").value).toBe("='Sheet1'!$D$4:$E$5");
    expect(field("comment").value).toBe("Draft");
  } finally {await dispose();}
});

for (const how of ["Save", "Revert"] as const) {
  it(`opens New, requested over a dirty draft, once the draft is resolved by ${how}, on the selection when New was clicked`, async () => {
    const {session, view, inPanel, open, field, target, save, names, dispose} = await setup();
    try {
      await open();
      fireEvent.change(field("comment"), {target: {value: "Draft"}});
      act(() => session.select(sheetId, {activeCell: {row: 6, col: 1}, ranges: [{start: {row: 6, col: 1}, end: {row: 7, col: 1}}]}));
      fireEvent.click(inPanel().getByTestId("named-range-new"));
      await waitFor(() => expect(view.getByTestId("panel-draft-blocked")).toBeTruthy());
      // The selection moves before the draft is resolved; New keeps the one it was clicked on.
      act(() => session.select(sheetId, {activeCell: {row: 9, col: 4}, ranges: [{start: {row: 9, col: 4}, end: {row: 9, col: 4}}]}));
      expect(target()).toBe("Amount · Scope: Workbook");
      if (how === "Save") fireEvent.click(save());
      else fireEvent.click(within(view.getByTestId("panel-draft-blocked")).getByRole("button", {name: "Revert"}));
      await waitFor(() => expect(target()).toBe("New name"));
      expect(field("reference").value).toBe("='Sheet1'!$B$7:$B$8");
      expect(field("name").value).toBe("");
      expect(names()[key("Amount")].comment).toBe(how === "Save" ? "Draft" : undefined);
      await nextFrame();
      expect(document.activeElement).toBe(field("name"));
      expect(view.queryByTestId("panel-draft-blocked")).toBeNull();
    } finally {await dispose();}
  });
}

it("words the batch counts with singular and plural forms in French", async () => {
  const {session, inPanel, open, option, target, dispose} = await setup("fr");
  try {
    await act(async () => {expect((await session.execute({kind: "table.create", sheetId, start: {row: 4, col: 0}, end: {row: 5, col: 1}, name: "Ventes"})).status).toBe("committed");});
    await open();
    fireEvent.click(option("Ventes"), {ctrlKey: true});
    expect(target()).toBe("2 noms sélectionnés");
    expect(inPanel().getByTestId("named-range-delete-batch").textContent).toBe("Supprimer 1 nom");
    fireEvent.click(option("Price"), {ctrlKey: true});
    expect(inPanel().getByTestId("named-range-delete-batch").textContent).toBe("Supprimer 2 noms");
  } finally {await dispose();}
});
