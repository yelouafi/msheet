import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it.each(["range", "table"] as const)("validates %s snapshots at native decode: subset of body and active criteria", async kind => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 3}, () => {}), sheetId = "sheet-1";
  try {
    const range = {start: {row: 1, col: 0}, end: {row: 5, col: 0}};
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "H"}, {row: 2, col: 0, input: "x"}]});
    if (kind === "table") await runtime.execute({kind: "table.create", sheetId, ...range});
    await runtime.execute(kind === "range" ? {kind: "filter.set", target: {kind, sheetId}, range, criteria: {0: {type: "nonBlank"}}} :
      {kind: "filter.set", target: {kind, sheetId, tableId: "table-1"}, criteria: {0: {type: "nonBlank"}}});
    for (const hiddenRows of [{0: true}, {1: true}, {6: true}, {"03": true}, {3: false}, []]) {
      const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
      const owner = kind === "range" ? document.sheets[sheetId].filters.default : document.tables["table-1"].filter;
      owner.hiddenRows = hiddenRows;
      expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
    }
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const owner = kind === "range" ? document.sheets[sheetId].filters.default : document.tables["table-1"].filter;
    owner.criteria = {};
    expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  } finally {runtime.dispose();}
});

it.each(["range", "table"] as const)("F6/F7 rejects invalid %s owner snapshots at every body boundary", async kind => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 3}, () => {}), sheetId = "sheet-1";
  try {
    const range = {start: {row: 1, col: 0}, end: {row: 5, col: 0}};
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "H"}, {row: 2, col: 0, input: "x"}]})).status).toBe("committed");
    if (kind === "table") {
      expect((await runtime.execute({kind: "table.create", sheetId, ...range})).status).toBe("committed");
      expect((await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true})).status).toBe("committed");
    }
    expect((await runtime.execute(kind === "range" ? {kind: "filter.set", target: {kind, sheetId}, range, hasTotals: true, criteria: {0: {type: "nonBlank"}}} :
      {kind: "filter.set", target: {kind, sheetId, tableId: "table-1"}, criteria: {0: {type: "nonBlank"}}})).status).toBe("committed");
    const saved = runtime.snapshot().document();
    const bodyEnd = kind === "table" ? 6 : 5;
    for (const fault of ["header", "totals", "above", "below", "noCriteria", ...(kind === "table" ? ["headerOff"] : [])]) {
      const document = JSON.parse(JSON.stringify(saved));
      const owner = kind === "range" ? document.sheets[sheetId].filters.default : document.tables["table-1"].filter;
      owner.hiddenRows = {[fault === "header" ? 1 : fault === "totals" ? bodyEnd : fault === "above" ? 0 : fault === "below" ? bodyEnd + 1 : 3]: true};
      if (fault === "noCriteria") owner.criteria = {};
      if (fault === "headerOff") document.tables["table-1"].style.showHeaderRow = false;
      expect(loadWorkbookRuntime(document, {}, () => {}), fault).toMatchObject({status: "rejected", code: "invalidDocument"});
    }
  } finally {runtime.dispose();}
});
