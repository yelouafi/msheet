import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookInteractionController} from "../workbook-interaction";

function setup() {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const controller = new WorkbookInteractionController(session, () => {});
  return {session, controller, dispose: () => { controller.dispose(); session.dispose(); }};
}

async function portableDocuments() {
  const {session, controller, dispose} = setup();
  await session.pasteText("7\t8");
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 1}}]});
  controller.handleCopyRange("grid");
  const documents = JSON.parse(JSON.stringify(controller.exportClipboardDocuments()));
  dispose();
  return documents;
}

it("exports nothing without a copy and portable documents after a grid copy", async () => {
  const {controller, dispose} = setup();
  expect(controller.exportClipboardDocuments()).toBeNull();
  await controller.dispatch({kind: "pasteText", text: "7\t8"});
  controller.handleCopyRange("grid");
  const exported = controller.exportClipboardDocuments();
  expect(exported).toHaveLength(1);
  dispose();
});

it("pastes portable documents from the grid into the active cell as one outcome", async () => {
  const documents = await portableDocuments();
  expect(documents).toHaveLength(1);
  const {session, controller, dispose} = setup();
  session.selectCell("sheet-1", {row: 3, col: 2});
  const pending = controller.handlePasteDocuments(documents, "grid");
  expect(pending).not.toBeNull();
  expect(await pending).toMatchObject({status: "committed"});
  expect(session.snapshot().workbook.cell("sheet-1", {row: 3, col: 2})?.input).toBe("7");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 3, col: 3})?.input).toBe("8");
  dispose();
});

it("does not route document paste from editor surfaces, editor focus or an active edit", async () => {
  const documents = await portableDocuments();
  const {session, controller, dispose} = setup();
  expect(controller.handlePasteDocuments(documents, "cell")).toBeNull();
  expect(controller.handlePasteDocuments(documents, "formulaBar")).toBeNull();
  await controller.dispatch({kind: "keyboardTarget", target: "editor"});
  expect(controller.handlePasteDocuments(documents, "grid")).toBeNull();
  await controller.dispatch({kind: "keyboardTarget", target: "grid"});
  session.beginEdit("draft");
  await controller.dispatch({kind: "keyboardTarget", target: "grid"});
  expect(controller.handlePasteDocuments(documents, "grid")).toBeNull();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  dispose();
});

it("rejects clipboard document calls after the controller is disposed", async () => {
  const documents = await portableDocuments();
  const {controller, session} = setup();
  controller.dispose();
  expect(() => controller.exportClipboardDocuments()).toThrow("disposed");
  expect(() => controller.handlePasteDocuments(documents, "grid")).toThrow("disposed");
  session.dispose();
});
