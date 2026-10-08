import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

async function fixture() {
  const runtime = createWorkbookRuntime({rows: 60, cols: 16}, () => {});
  try {
    expect((await runtime.execute({kind: "name.setRange", name: "SalesLimit", sheetId: "sheet-1", start: {row: 8, col: 0}})).status).toBe("committed");
    return JSON.parse(JSON.stringify(runtime.snapshot().document()));
  } finally {runtime.dispose();}
}

it("rejects a noncanonical named-range storage key at the public loading boundary", async () => {
  const document = await fixture();
  document.namedRanges.saleslimit = document.namedRanges.SALESLIMIT;
  delete document.namedRanges.SALESLIMIT;
  expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
});

it("rejects non-REF errors and live names with missing Pivot owners", async () => {
  for (const patch of [
    {referenceError: "#BAD!", sheetId: "missing-sheet"},
    {source: {kind: "pivotTableResult", pivotTableId: "deleted-pivot-table"}},
  ]) {
    const document = await fixture();
    Object.assign(document.namedRanges.SALESLIMIT, patch);
    expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
});

it("retains exact REF tombstones including former Pivot owners through public reload", async () => {
  for (const source of [undefined, {kind: "pivotTableResult", pivotTableId: "deleted-pivot-table"}]) {
    const document = await fixture();
    Object.assign(document.namedRanges.SALESLIMIT, {referenceError: "#REF!", sheetId: "deleted-sheet", ...(source ? {source} : {})});
    const expected = JSON.parse(JSON.stringify(document.namedRanges));
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().namedRanges).toEqual(expected);
      document.namedRanges.SALESLIMIT.start.row = 0;
      expect(loaded.runtime.snapshot().namedRanges).toEqual(expected);
      const reloaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(loaded.runtime.snapshot().document())), {}, () => {});
      expect(reloaded.status).toBe("loaded");
      if (reloaded.status === "loaded") {
        expect(reloaded.runtime.snapshot().namedRanges).toEqual(expected);
        reloaded.runtime.dispose();
      }
    } finally {loaded.runtime.dispose();}
  }
});

it("rejects malformed raw name scopes before canonicalization", async () => {
  for (const scope of [{kind: "organization"}, {kind: "workbook", sheetId: "sheet-1"},
    {kind: "worksheet", sheetId: " "}, {kind: "worksheet", sheetId: ["sheet-1"]}]) {
    const document = await fixture();
    document.namedRanges.SALESLIMIT.scope = scope;
    expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
});

it("retains exact workbook and worksheet scopes at the public loading boundary", async () => {
  for (const scope of [{kind: "workbook"}, {kind: "worksheet", sheetId: "sheet-1"}]) {
    const document = await fixture(), name = document.namedRanges.SALESLIMIT;
    name.scope = scope;
    if (scope.kind === "worksheet") {
      delete document.namedRanges.SALESLIMIT;
      document.namedRanges["worksheet:sheet-1:SALESLIMIT"] = name;
    }
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {
      expect(loaded.runtime.snapshot().namedRanges).toEqual(document.namedRanges);
      loaded.runtime.dispose();
    }
  }
});
