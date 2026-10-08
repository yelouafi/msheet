import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
const submissions = vi.hoisted(() => vi.fn());
vi.mock("@msheet/workbook-runtime", async importOriginal => {
  const actual = await importOriginal<typeof import("@msheet/workbook-runtime")>();
  const instrument = (runtime: ReturnType<typeof actual.createWorkbookRuntime>) => ({...runtime,
    submit: (...input: Parameters<typeof runtime.submit>) => {submissions(...input); return runtime.submit(...input);},
  });
  return {...actual,
    createWorkbookRuntime: (...args: Parameters<typeof actual.createWorkbookRuntime>) => instrument(actual.createWorkbookRuntime(...args)),
    loadWorkbookRuntime: (...args: Parameters<typeof actual.loadWorkbookRuntime>) => {
      const result = actual.loadWorkbookRuntime(...args);
      return result.status === "loaded" ? {...result, runtime: instrument(result.runtime)} : result;
    },
  };
});
import {createRichDeleteFixture, expectRichDeleteSuccess} from "./helpers/workbook-delete-rich-lane";
it.each(["up", "left"] as const)("submits original rich %s deletion through one current atomic workbook command", async shift => {
  const f = await createRichDeleteFixture(shift), s = f.s;
  try {
    submissions.mockClear();
    expect(await s.execute({kind: "session.shiftSelectionCells", axis: shift === "up" ? "row" : "column", operation: "delete"})).toMatchObject({status: "committed"});
    expect(submissions).toHaveBeenCalledExactlyOnceWith({kind: "range.shiftCells", sheetId: f.sheetId, range: f.finalRange, axis: shift === "up" ? "row" : "column", operation: "delete"});
    expect(s.snapshot().workbook.revision).toBe(f.before.workbook.revision + 1);
    expect(s.snapshot().history).toMatchObject({undoDepth: 1, redoDepth: 0});
    expectRichDeleteSuccess(f);
  } finally {s.dispose();}
});
