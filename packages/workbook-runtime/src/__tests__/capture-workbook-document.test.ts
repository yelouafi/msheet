import {expect, it} from "vitest";
import {captureWorkbookDocument, createWorkbookRuntime} from "../index";
it("retains owned snapshot identity and detaches external document data before handoff", () => {
  const runtime = createWorkbookRuntime({}, () => {});
  const document = runtime.snapshot().document(); runtime.dispose();
  expect(captureWorkbookDocument(document)).toBe(document);
  const external: typeof document = JSON.parse(JSON.stringify(document));
  const captured = captureWorkbookDocument(external);
  Object.defineProperty(external.sheets["sheet-1"], "name", {value: "Changed"});
  expect(captured.sheets["sheet-1"].name).toBe("Sheet1");
  expect(Object.isFrozen(captured.sheets["sheet-1"])).toBe(true);
  let invoked = false;
  Object.defineProperty(external, "settings", {get() {invoked = true; throw Error("getter");}});
  expect(() => captureWorkbookDocument(external)).toThrow("accessors");
  expect(invoked).toBe(false);
});
