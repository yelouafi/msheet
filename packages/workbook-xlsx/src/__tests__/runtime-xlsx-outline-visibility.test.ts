import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {readXlsx} from "@msheet/xlsx";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

for (const axis of ["row", "column"] as const) it.each([false, true])(
  `reports manual ${axis} visibility loss only inside a collapsed outline: %s`, async collapsed => {
    const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
    try {
      expect((await runtime.execute({kind: "outline.create", sheetId, axis, start: 1, end: 3, collapsed})).status).toBe("committed");
      expect((await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis,
        writes: [{index: 2, hidden: true}, {index: 6, hidden: true}]})).status).toBe("committed");
      const before = runtime.snapshot(), document = before.document(), adapter = new RuntimeWorkbookXlsxAdapter({});
      const exported = await adapter.export(document);
      expect(exported.diagnostics).toEqual(collapsed ? [{severity: "warning", code: "dimensions-approximated", sheetName: "Sheet1",
        message: "Manual row or column hiding inside collapsed outline groups is exported as collapsed visibility; the separate manual hiding state is not preserved."}] : []);
      const decoded = await readXlsx(exported.bytes), sheet = decoded.workbook.sheets[0];
      for (const index of [2, 6]) expect(axis === "row" ? sheet.rows.find(row => row.index === index)?.hidden
        : sheet.columns.find(column => column.min <= index && column.max >= index)?.hidden).toBe(true);
      const imported = await adapter.import(exported.bytes);
      expect(imported.diagnostics).toEqual([]);
      const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
      if (loaded.status !== "loaded") throw Error(loaded.message);
      try {
        const restored = loaded.runtime.snapshot().document().sheets[sheetId];
        const groups = axis === "row" ? restored.rowGroups : restored.columnGroups;
        expect(groups).toMatchObject([{start: 1, end: 3, collapsed}]);
        const hidden = axis === "row" ? restored.hiddenRows : restored.hiddenColumns;
        expect(hidden?.[6]).toBe(true);
        expect(hidden?.[2]).toBe(collapsed ? undefined : true);
        if (collapsed) {
          expect((await loaded.runtime.execute({kind: "outline.setCollapsed", sheetId, axis, groupId: groups![0].id, collapsed: false})).status).toBe("committed");
          const expanded = loaded.runtime.snapshot().document().sheets[sheetId];
          expect((axis === "row" ? expanded.hiddenRows : expanded.hiddenColumns)?.[6]).toBe(true);
        }
      } finally {loaded.runtime.dispose();}
      expect(runtime.snapshot()).toBe(before);
      expect(before.document()).toEqual(document);
    } finally {runtime.dispose();}
  },
);
