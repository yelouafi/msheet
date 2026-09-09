import {expect, it} from "vitest";
import {createWorkbookSession, getWorkbookFormulaBarReadModel} from "../index";
it("shows authored formulas and keeps edit drafts separate from committed content", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.pasteText("=1+2");
  const before = getWorkbookFormulaBarReadModel(session.snapshot());
  expect(before.input).toBe("=1+2"); expect(before.nameBox.label).toBe("A1");
  session.beginEdit(); session.setEditInput("=4+5");
  const during = getWorkbookFormulaBarReadModel(session.snapshot());
  expect(during.input).toBe("=4+5"); expect(during.nameBox.enabled).toBe(false);
  session.cancelEdit(); expect(getWorkbookFormulaBarReadModel(session.snapshot()).input).toBe("=1+2");
  expect(before.input).toBe("=1+2"); session.dispose();
});
