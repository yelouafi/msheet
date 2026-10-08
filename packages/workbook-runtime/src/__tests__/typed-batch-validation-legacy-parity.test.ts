import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, createWorkbookRangeDocumentImportTask, importWorkbookRangeDocument} from "../index";
const sheetId = "sheet-1";
const fixture = () => ({range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, sheet: {
  id: sheetId, name: "Sheet1", gridRows: 1, gridCols: 1, borderEdges: {}, cells: [
    {row: 0, col: 0, data: {content: {kind: "literal", input: "Alpha", value: "Alpha", source: {kind: "text"}}}},
  ],
}});

it("validates a retained prepared batch before creating a task", () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    const input = fixture();
    // Missing indexed data maps to an absent record in the format-neutral array.
    delete (input.sheet.cells as unknown[])[0];
    const before = runtime.snapshot();
    expect(() => createWorkbookRangeDocumentImportTask(input)).toThrow("Invalid document cell record");
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().revision).toBe(before.revision);
    expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([]);
  } finally {runtime.dispose();}
});

it("applies the task creator's canonical validation to the direct prepared writer", () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    const before = runtime.snapshot(), listener = vi.fn();
    runtime.subscribe(listener);
    for (const read of [createWorkbookRangeDocumentImportTask, importWorkbookRangeDocument]) {
      const missingRecord = fixture();
      delete (missingRecord.sheet.cells as unknown[])[0];
      expect(() => read(missingRecord)).toThrow("Invalid document cell record");
      const tooWide = fixture();
      tooWide.range.end.col = 1;
      expect(() => read(tooWide)).toThrow("Invalid range document coordinate");
    }
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().revision).toBe(before.revision);
    expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([]);
    expect(listener).not.toHaveBeenCalled();
  } finally {runtime.dispose();}
});
