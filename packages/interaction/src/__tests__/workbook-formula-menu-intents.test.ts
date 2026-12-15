import {expect, it} from "vitest";
import {createWorkbookSession, getWorkbookFormulaAssistReadModel} from "@msheet/session";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {WorkbookInteractionController} from "../workbook-interaction";

function setup() {
  const session = createWorkbookSession({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const controller = new WorkbookInteractionController(session, () => {});
  return {session, controller, dispose: () => { controller.dispose(); session.dispose(); }};
}

it("forwards formulaAssistHover to the session's completion highlight", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "=S"});
  expect(session.snapshot().editing?.autocompleteIndex).toBe(0);
  expect(await controller.dispatch({kind: "formulaAssistHover", menu: "autocomplete", index: 1})).toBeNull();
  expect(session.snapshot().editing?.autocompleteIndex).toBe(1);
  await controller.dispatch({kind: "formulaAssistHover", menu: "autocomplete", index: 99999});
  expect(session.snapshot().editing?.autocompleteIndex).toBe(1);
  dispose();
});

it("forwards formulaAssistHover for signature options", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "=SUBTOTAL(9,A1:A3)"});
  await controller.dispatch({kind: "editInput", input: "=SUBTOTAL(9,A1:A3)", selectionStart: 11, selectionEnd: 11});
  await controller.dispatch({kind: "formulaAssistHover", menu: "signature", index: 2});
  expect(session.snapshot().editing?.signatureOptionIndex).toBe(2);
  dispose();
});

it("forwards formulaCompletion by suggestion key and applies it to the draft", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "=SU"});
  const model = getWorkbookFormulaAssistReadModel(session.snapshot());
  if (model.status !== "available") throw new Error("Expected assist");
  const sum = model.result.autocomplete?.suggestions.find(item => item.label === "SUM");
  expect(sum).toBeDefined();
  expect(await controller.dispatch({kind: "formulaCompletion", key: sum!.key})).toBeNull();
  expect(session.snapshot().editing).toMatchObject({input: "=SUM(", selectionStart: 5, selectionEnd: 5});
  dispose();
});

it("forwards formulaSignatureOption and replaces the active argument", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "=SUBTOTAL(9,A1:A3)"});
  await controller.dispatch({kind: "editInput", input: "=SUBTOTAL(9,A1:A3)", selectionStart: 11, selectionEnd: 11});
  expect(await controller.dispatch({kind: "formulaSignatureOption", value: "109"})).toBeNull();
  expect(session.snapshot().editing?.input).toBe("=SUBTOTAL(109,A1:A3)");
  expect(session.snapshot().history.undoDepth).toBe(0);
  dispose();
});
