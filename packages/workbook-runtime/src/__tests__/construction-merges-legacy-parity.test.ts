import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
function fixture(rows = 60, cols = 16) {
  const runtime = createWorkbookRuntime({rows, cols}, () => {});
  try {return JSON.parse(JSON.stringify(runtime.snapshot().document()));}
  finally {runtime.dispose();}
}
it("rejects original single-cell and overlapping merge fixtures through public loading", () => {
  for (const merges of [
    {"7,7": {start: {row: 7, col: 7}, end: {row: 7, col: 7}}},
    {"7,7": {start: {row: 7, col: 7}, end: {row: 7, col: 8}},
      "7,8": {start: {row: 7, col: 8}, end: {row: 8, col: 8}}},
  ]) {
    const document = fixture(); document.sheets["sheet-1"].merges = merges;
    expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
});
it("loads 30000 disjoint merges in either orientation within default resource limits", () => {
  for (const transpose of [false, true]) {
    const count = 30_000, document = fixture(transpose ? 4 : count, transpose ? count / 2 : 2);
    const merges = document.sheets["sheet-1"].merges;
    for (let index = 0; index < count; index++) {
      const row = transpose ? Math.floor(index / (count / 2)) * 2 : index, col = transpose ? index % (count / 2) : 0;
      merges[`${row},${col}`] = {start: {row, col}, end: {row: transpose ? row + 1 : row, col: transpose ? col : 1}};
    }
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
    if (loaded.status === "loaded") {
      expect(loaded.runtime.snapshot().sheet("sheet-1").merges).toEqual(merges);
      loaded.runtime.dispose();
    }
  }
}, 5_000);
