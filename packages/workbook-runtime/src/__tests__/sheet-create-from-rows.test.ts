import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

it("creates input rows with one publication, exact history, and reload", async () => {
  const runtime = createWorkbookRuntime({rows: 2, cols: 2, settings: {locale: "en-US"}}, () => {});
  try {
    const before = runtime.snapshot();
    let publications = 0;
    const unsubscribe = runtime.subscribe(() => publications++);
    const result = await runtime.execute({kind: "sheet.createFromRows", name: "Imported", options: {importFormulas: true}, rows: [
      ["10", "=A1*2", "hello, \"world\""], ["line 1\nline 2"], ["", "", ""],
    ]});
    expect(result.status).toBe("committed");
    expect(publications).toBe(1);
    unsubscribe();
    const after = runtime.snapshot(), document = after.document();
    expect(after.sheets.map(sheet => sheet.id)).toEqual(["sheet-1", "sheet-2"]);
    expect(after.cell("sheet-2", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 20});
    expect(after.cell("sheet-2", {row: 1, col: 0})?.value).toBe("line 1\nline 2");
    expect(document.defaultGrid).toEqual({rows: 3, cols: 3});
    for (const sheet of Object.values(document.sheets)) expect(sheet).toMatchObject({gridRows: 3, gridCols: 3});
    expect(document.sheets["sheet-2"].cells).toHaveLength(4);
    if (result.status !== "committed") throw new Error("Expected commit");
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(document);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {}, () => {});
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(document);}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("rolls back grid growth and identity allocation for invalid names and malformed rows", async () => {
  const runtime = createWorkbookRuntime({rows: 2, cols: 2}, () => {});
  try {
    const before = runtime.snapshot();
    for (const command of [
      {kind: "sheet.createFromRows", name: before.sheets[0].name, rows: [["", "", ""]]},
      {kind: "sheet.createFromRows", name: "Bad/Name", rows: [["", "", ""]]},
      {kind: "sheet.createFromRows", name: "Imported", rows: [["ok"], null]},
      {kind: "sheet.createFromRows", name: "Imported", rows: [["ok"], [42]]},
      {kind: "sheet.createFromRows", name: "Imported", rows: null},
    ]) {
      expect(await runtime.execute(command as WorkbookCommand)).toMatchObject({status: "rejected"});
      expect(runtime.snapshot()).toBe(before);
    }
    expect((await runtime.execute({kind: "sheet.createFromRows", name: "Empty", rows: []})).status).toBe("committed");
    expect(runtime.snapshot().sheets[1].id).toBe("sheet-2");
    expect(runtime.snapshot().document().sheets["sheet-2"].cells).toEqual([]);
  } finally {runtime.dispose();}
});

it("bounds empty imported rows and fields before publishing anything", async () => {
  const runtime = createWorkbookRuntime({calculationLimits: {maxMaterializedCells: 10}}, () => {});
  try {
    const before = runtime.snapshot();
    for (const rows of [Array.from({length: 11}, () => []), [Array(11).fill("")]]) {
      expect(await runtime.execute({kind: "sheet.createFromRows", name: "Too large", rows}))
        .toMatchObject({status: "rejected", code: "calculationLimit"});
      expect(runtime.snapshot()).toBe(before);
    }
  } finally {runtime.dispose();}
});

it("retains write validation when composed with a later batch constraint", async () => {
  const runtime = createWorkbookRuntime({rows: 2, cols: 2}, () => {});
  try {
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "sheet.createFromRows", name: "Imported", rows: [["not a boolean", "", ""]]},
      {kind: "dataValidation.create", sheetId: "sheet-2", definition: {
        ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
        allowBlank: false, invalidBehavior: "reject", condition: {kind: "boolean"},
      }},
    ]})).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it("owns submitted rows and can cancel a scheduled import without a partial sheet", async () => {
  let release!: () => void, started!: () => void;
  const entered = new Promise<void>(resolve => {started = resolve;});
  const gate = new Promise<void>(resolve => {release = resolve;});
  let hold = true;
  const runtime = createWorkbookRuntime({rows: 2, cols: 2, preparationScheduler: async () => {
    if (hold) {started(); await gate;}
  }}, () => {});
  try {
    const before = runtime.snapshot(), rows = Array.from({length: 400}, () => ["original"]);
    const ticket = runtime.submit({kind: "sheet.createFromRows", name: "Imported", rows});
    await entered;
    rows[0][0] = "changed";
    expect(runtime.snapshot()).toBe(before);
    expect(ticket.cancel()).toBe(true);
    hold = false; release();
    expect(await ticket.result).toMatchObject({status: "rejected", code: "canceled"});
    expect(runtime.snapshot()).toBe(before);
    const second = runtime.submit({kind: "sheet.createFromRows", name: "Imported", rows});
    rows[0][0] = "later mutation";
    expect((await second.result).status).toBe("committed");
    expect(runtime.snapshot().sheets[1].id).toBe("sheet-2");
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toBe("changed");
  } finally {release(); runtime.dispose();}
});
