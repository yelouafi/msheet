import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("rejects a configured workbook qualifier that collides with a persisted sheet", async () => {
  const original = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    const saved = JSON.parse(JSON.stringify(original.snapshot().document()));
    const loaded = loadWorkbookRuntime(saved, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
    try {
      // Loading uses durable document settings. The removed constructor override
      // is expressed as an explicit settings command after successful loading.
      const before = loaded.runtime.snapshot();
      expect((await loaded.runtime.execute({kind: "workbook.setSettings", settings: {workbookName: "sheet1"}})).status).toBe("rejected");
      expect(loaded.runtime.snapshot()).toBe(before);
      expect(loaded.runtime.snapshot().settings.workbookName).toBeNull();
      expect(loaded.runtime.snapshot().sheet(before.document().sheetOrder[0]).name).toBe("Sheet1");
      expect(loaded.runtime.snapshot().document()).toEqual(saved);
      // A collision embedded in the document itself is invalid, rather than
      // an instruction to silently rename a saved worksheet.
      saved.settings.workbookName = "sheet1";
      expect(loadWorkbookRuntime(saved, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
      expect(loaded.runtime.snapshot()).toBe(before);
    } finally {loaded.runtime.dispose();}
  } finally {original.dispose();}
});
