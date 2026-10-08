import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1", definition = {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
  condition: {type: "cellValue" as const, operator: "greaterThan" as const, value: 0}, format: {bold: true}};
it("preserves imported custom rule identities and rejects duplicate or caller-injected identities atomically", async () => {
  const source = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  try {
    expect((await source.execute({kind: "conditionalFormat.create", sheetId, definition})).status).toBe("committed");
    const document = JSON.parse(JSON.stringify(source.snapshot().document()));
    document.sheets[sheetId].conditionalFormats[0].id = "custom-rule";
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    const runtime = loaded.runtime;
    try {
      expect(runtime.snapshot().document()).toEqual(document);
      for (const id of ["custom-rule", `rule-${Number.MAX_SAFE_INTEGER}`]) {
        const command = {kind: "conditionalFormat.create" as const, sheetId, definition: {...definition, id}};
        expect((await runtime.execute(command)).status).toBe("rejected");
        expect(runtime.snapshot().document()).toEqual(document);
      }
      const duplicate = JSON.parse(JSON.stringify(document));
      duplicate.sheets[sheetId].conditionalFormats.push({...duplicate.sheets[sheetId].conditionalFormats[0], priority: 1});
      expect(loadWorkbookRuntime(duplicate, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
      const unsafe = JSON.parse(JSON.stringify(document));
      unsafe.sheets[sheetId].conditionalFormats[0].id = `rule-${Number.MAX_SAFE_INTEGER}`;
      expect(loadWorkbookRuntime(unsafe, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
      expect(runtime.snapshot().document()).toEqual(document);
      expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition})).status).toBe("committed");
      expect(runtime.snapshot().sheet(sheetId).conditionalFormats?.map(rule => rule.id)).toEqual(["custom-rule", "rule-1"]);
      const after = runtime.snapshot().document(), reloaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
      expect(reloaded.status).toBe("loaded");
      if (reloaded.status === "loaded") {expect(reloaded.runtime.snapshot().document()).toEqual(after); reloaded.runtime.dispose();}
    } finally {runtime.dispose();}
  } finally {source.dispose();}
});
