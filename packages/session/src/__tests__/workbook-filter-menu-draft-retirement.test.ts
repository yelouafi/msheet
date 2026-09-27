import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, getWorkbookRangeFilterHeadersReadModel, getWorkbookTableFilterHeadersReadModel, getWorkbookFilterMenuReadModel, createWorkbookTableFilterConditionCommand} from "../runtime";
it("builds and applies the original French numeric filter draft with exact history", async () => {
  const s = createWorkbookSession({}, error => {throw error;});
  try {
    const sheetId = "sheet-1";
    await s.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", dateOrderPreference: "dmy", decimalSeparator: ",", thousandsSeparator: "."}});
    await s.pasteText("Amount\n1,5\n3\n12,5");
    await s.execute({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, criteria: {}});
    const header = getWorkbookRangeFilterHeadersReadModel(s.snapshot())[0];
    const model = getWorkbookFilterMenuReadModel(s.snapshot(), header.target);
    if (model.status !== "available") throw Error("Expected filter menu");
    expect(model.header.cell.col).toBe(0); expect(model.columnValueType).toBe("number");
    expect(model.header.sortOptions[0].command).toMatchObject({kind: "session.sortRangeColumn", sheetId, filterId: "default", col: 0, key: {kind: "value", col: 0, order: "asc"}});
    expect(model.conditions.operators).toEqual([
      ...["equals", "notEquals", "greaterThan", "greaterThanOrEqual", "lessThan", "lessThanOrEqual"].map(operator => ({operator, needsValue: true})),
      {operator: "blank", needsValue: false}, {operator: "nonBlank", needsValue: false},
    ]);
    expect(model.conditions.operators[0].operator).toBe("equals"); expect(model.conditions.initialMode).toBe("values");
    expect(model.options.every(option => option.selected)).toBe(true);
    const command = createWorkbookTableFilterConditionCommand(model, {firstCondition: {operator: "greaterThan", value: "2,5"}, secondCondition: {operator: "chooseOne", value: ""}, relation: "and"});
    expect(command).toMatchObject({kind: "session.setRangeColumnFilter", criterion: {type: "greaterThan", value: 2.5}});
    s.copySelection(); const before = s.snapshot(), outlines: boolean[] = [];
    const off = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) outlines.push(snapshot.clipboardOverlayVisible);});
    expect(await s.execute(command!)).toMatchObject({status: "committed"}); off(); const applied = s.snapshot();
    expect(applied.workbook.sheet(sheetId).filters.default.criteria[0]).toEqual({type: "greaterThan", value: 2.5});
    expect(applied.workbook.sheet(sheetId).filteredRows).toEqual({1: true});
    expect(outlines).toEqual([false]); expect(applied.clipboard).toBe(before.clipboard);
    expect(await s.execute(getWorkbookRangeFilterHeadersReadModel(applied)[0].clearCommand)).toMatchObject({status: "committed"});
    const cleared = s.snapshot(); expect(cleared.workbook.sheet(sheetId).filters.default.criteria).toEqual({});
    expect(await s.execute({kind: "unknown"} as never)).toMatchObject({status: "rejected"});
    expect(s.snapshot().history).toEqual(cleared.history);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(applied.workbook.document());
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(applied.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(cleared.workbook.document());
  } finally {s.dispose();}
});

it.each(["range", "table"] as const)("dismisses old %s filter outlines and preserves newer copies and rejected submissions", async kind => {
  const s = createWorkbookSession({}, error => {throw error;});
  try {
    const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 2, col: 0}};
    await s.pasteText("Status\nOpen\nClosed");
    if (kind === "table") await s.execute({kind: "table.create", sheetId, ...range});
    else await s.execute({kind: "filter.set", target: {kind: "range", sheetId}, range, criteria: {}});
    const command = () => ({...(kind === "table" ? getWorkbookTableFilterHeadersReadModel(s.snapshot()) : getWorkbookRangeFilterHeadersReadModel(s.snapshot()))[0].clearCommand,
      criterion: {type: "equals" as const, value: "Open"}});
    s.copySelection(); const before = s.snapshot(), outlines: boolean[] = [];
    let off = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) outlines.push(snapshot.clipboardOverlayVisible);});
    expect(await s.execute(command())).toMatchObject({status: "committed"}); off();
    expect(outlines).toEqual([false]); expect(s.snapshot().clipboard).toBe(before.clipboard);
    await s.undo(); s.copySelection(); const pending = s.execute(command()); s.copySelection(); const newer = s.snapshot().clipboard;
    expect(await pending).toMatchObject({status: "committed"}); expect(s.snapshot().clipboard).toBe(newer); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
    await s.undo(); const prior = s.snapshot(); let copied = false;
    off = s.subscribe(snapshot => {if (!copied && snapshot.workbook !== prior.workbook) {copied = true; s.copySelection();}});
    expect(await s.execute(command())).toMatchObject({status: "committed"}); off();
    expect(copied).toBe(true); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
    const applied = s.snapshot();
    expect(await s.execute(command())).toMatchObject({status: "unchanged"});
    expect(await s.execute({...command(), criterion: {type: "invalid"}} as never)).toMatchObject({status: "rejected"});
    expect(s.snapshot().workbook).toBe(applied.workbook); expect(s.snapshot().history).toEqual(applied.history);
    expect(s.snapshot().clipboard).toBe(applied.clipboard); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  } finally {s.dispose();}
});
