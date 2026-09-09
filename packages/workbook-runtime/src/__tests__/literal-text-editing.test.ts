import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1", cell = {row: 0, col: 0};
it.each(["=North", "+1", "001", "TRUE", "1/2/2024", "'quoted", "  =SUM(1,2)", "Tea", "  text  "])("preserves explicit text %s through editor commit history and loading", async value => {
  const runtime = createWorkbookRuntime({settings: {locale: "en-US"}}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...cell, input: value, interpretation: "text"}]})).status).toBe("committed");
    const before = runtime.snapshot().document(), input = runtime.snapshot().cellEditorInput(sheetId, cell);
    expect(runtime.snapshot().cell(sheetId, cell)?.value).toBe(value);
    await runtime.execute({kind: "cells.edit", sheetId, ...cell, input});
    expect(runtime.snapshot().cell(sheetId, cell)).toMatchObject({value, source: {kind: "text"}});
    expect(runtime.snapshot().document()).toEqual(before);
    const loaded = loadWorkbookRuntime(before, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {
      try {expect(loaded.runtime.snapshot().cellEditorInput(sheetId, cell)).toBe(input); expect(loaded.runtime.snapshot().cell(sheetId, cell)?.value).toBe(value);}
      finally {loaded.runtime.dispose();}
    }
  } finally {runtime.dispose();}
});
it("treats one leading editor apostrophe as quoting while preserving a second as text", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    for (const [input, value] of [["'=1+2", "=1+2"], ["'123", "123"], ["''literal", "'literal"]]) {
      const before = runtime.snapshot().document();
      const result = await runtime.execute({kind: "cells.edit", sheetId, ...cell, input});
      expect(result.status).toBe("committed");
      expect(runtime.snapshot().cell(sheetId, cell)).toMatchObject({input, value, source: {kind: "text"}});
      if (result.status !== "committed") throw Error("Expected text edit commit");
      const after = runtime.snapshot().document();
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    }
  } finally {runtime.dispose();}
});
it.each(["=North", "001", "'quoted"])("quotes previously saved unescaped literal %s without changing its document", async value => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{...cell, input: value, interpretation: "text"}]});
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    document.sheets[sheetId].cells[0].data.content.input = value;
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error("Expected historical text document");
    try {
      const input = loaded.runtime.snapshot().cellEditorInput(sheetId, cell);
      expect(input).toBe(`'${value}`);
      expect(loaded.runtime.snapshot().document()).toEqual(document);
      await loaded.runtime.execute({kind: "cells.edit", sheetId, ...cell, input});
      expect(loaded.runtime.snapshot().cell(sheetId, cell)?.value).toBe(value);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
it("quotes imported string values even when optional source metadata is absent", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "=North", interpretation: "text"}]});
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const content = document.sheets[sheetId].cells[0].data.content;
    content.input = "=North"; delete content.source;
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error("Expected source-free literal");
    try {
      expect(loaded.runtime.snapshot().cellEditorInput(sheetId, cell)).toBe("'=North");
      expect(loaded.runtime.snapshot().document()).toEqual(document);
      await loaded.runtime.execute({kind: "cells.edit", sheetId, ...cell, input: loaded.runtime.snapshot().cellEditorInput(sheetId, cell)});
      expect(loaded.runtime.snapshot().cell(sheetId, cell)?.value).toBe("=North");
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
