import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
const sheetId = "sheet-1";

  it("evaluates constants, formulas, relative references, and reusable formulas", async () => {
    const f = fixture();
    try {
    await f.write(0, 0, "3");
    await f.write(1, 0, "7");
    await f.write(0, 1, "4");
    await f.write(1, 1, "9");
    await f.write(0, 4, "13");
    await f.write(1, 4, "17");
    await f.commit({kind: "name.setFormula", name: "TaxRate",
      refersTo: "=0.2",
      sheetId,
      baseCell: {row: 0, col: 0},
    });
    await f.commit({kind: "name.setFormula", name: "Total",
      refersTo: "=SUM($A$1:$A$2)",
      sheetId,
      baseCell: {row: 0, col: 0},
    });
    await f.commit({kind: "name.setFormula", name: "PreviousColumn",
      refersTo: "=A1",
      sheetId,
      baseCell: { row: 0, col: 1 },
    });
    await f.commit({kind: "name.setFormula", name: "Double",
      refersTo: "=LAMBDA(value,value*2)",
      sheetId,
      baseCell: {row: 0, col: 0},
    });
    await f.commit({kind: "name.setFormula", name: "MixedReference",
      refersTo: "=$A1+A$1",
      sheetId,
      baseCell: { row: 1, col: 1 },
    });
    await f.commit({kind: "name.setFormula", name: "Disjoint",
      refersTo: "=$A$1:$A$2,$E$1:$E$2",
      sheetId,
      baseCell: {row: 0, col: 0},
    });

    await f.write(0, 3, "=100*TaxRate");
    await f.write(1, 3, "=Total");
    await f.write(1, 2, "=PreviousColumn");
    await f.write(2, 3, "=Double(6)");
    await f.write(3, 3, "=SUM(Disjoint)");
    await f.write(4, 3, "=AREAS(Disjoint)");
    await f.write(2, 2, "=MixedReference");
    expect(f.value(0, 3)).toBe(20);
    expect(f.value(1, 3)).toBe(10);
    expect(f.value(1, 2)).toBe(9);
    expect(f.value(2, 3)).toBe(12);
    expect(f.value(3, 3)).toBe(40);
    expect(f.value(4, 3)).toBe(2);
    expect(f.value(2, 2)).toBe(11);

    await f.write(1, 0, "11");
    expect(f.value(1, 3)).toBe(14);
    expect(f.value(3, 3)).toBe(44);
    expect(f.value(2, 2)).toBe(15);
    } finally {f.runtime.dispose();}
  });

function fixture() {
  let runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  const load = (document: unknown) => {
    const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: fullPreset}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
    return loaded.runtime;
  };
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error(JSON.stringify(result));
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = load(JSON.parse(JSON.stringify(after)));
    try {expect(loaded.snapshot().document()).toEqual(after); compareCells(loaded, runtime);} finally {loaded.dispose();}
  }
  return {get runtime() {return runtime;}, commit,
    write: (row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]}),
    value: (row: number, col: number) => {
      const value = runtime.snapshot().cell(sheetId, {row, col})?.value;
      return value && typeof value === "object" && value.kind === "number" ? value.value : value;
    },
    replace: (document: unknown) => {const replacement = load(document); runtime.dispose(); runtime = replacement;},
  };
}
function compareCells(left: WorkbookRuntime, right: WorkbookRuntime) {
  for (let row = 0; row < 5; row++) for (let col = 0; col < 6; col++) expect(left.snapshot().cell(sheetId, {row, col})).toEqual(right.snapshot().cell(sheetId, {row, col}));
}
