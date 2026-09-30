import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel} from "../runtime";
import {synchronousPivotComputationExecutor} from "@msheet/pivot";
async function fixture() {
  const gate = {hold: false, releases: [] as (() => void)[]};
  const execute = vi.fn((...args: Parameters<typeof synchronousPivotComputationExecutor.execute>) => {
    const computation = synchronousPivotComputationExecutor.execute(...args);
    const release = gate.hold ? new Promise<void>(resolve => gate.releases.push(resolve)) : Promise.resolve();
    return {...computation, result: Promise.all([computation.result, release]).then(([result]) => result)};
  });
  const s = createWorkbookSession({rows: 20, cols: 10, pivotComputationExecutor: {execute}}, error => {throw error;});
  try {
    expect(await s.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30")).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    await s.clearHistory();
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    return {s, gate, execute};
  } catch (error) {s.dispose(); throw error;}
}
it.each(["fields", "presentation"] as const)("rebases rapid %s edits on their own prior commits", async kind => {
  const {s, gate, execute} = await fixture(), pending: Promise<unknown>[] = [];
  try {
    const before = s.snapshot(), model = getWorkbookPivotEditorReadModel(before)!;
    const commands = kind === "fields" ? [model.areas.find(area => area.area === "values")!.items[1].removeCommand!,
      model.measures[0].aggregations.find(option => option.summarizeBy === "average")!.command!] : [
      model.presentation.grandTotals.options.find(option => option.mode === "off")!.command!,
      model.presentation.reportLayout.options.find(option => option.layout === "compact")!.command!,
      model.presentation.itemLabels.options.find(option => !option.repeat)!.command!,
      model.presentation.style.presets.find(option => option.styleId === "mediumGreen")!.command!,
      model.presentation.style.options.find(option => option.id === "bandedColumns")!.command!,
    ];
    gate.hold = true; execute.mockClear();
    const results = commands.map(command => s.execute(command)); pending.push(...results);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    for (let index = 0; index < commands.length; index++) {
      await vi.waitFor(() => expect(gate.releases).toHaveLength(index + 1));
      const definition = execute.mock.calls[index][0].definition;
      if (kind === "fields") expect(definition.measures).toMatchObject([{id: model.report.definition.measures[0].id, summarizeBy: index === 0 ? "sum" : "average"}]);
      else expect(definition).toMatchObject({grandTotalMode: "off", ...(index >= 1 ? {reportLayout: "compact"} : {}),
        ...(index >= 2 ? {repeatItemLabels: false} : {}), ...(index >= 3 ? {style: {styleId: "mediumGreen", ...(index >= 4 ? {bandedColumns: true} : {})}} : {})});
      gate.releases[index](); expect(await results[index]).toMatchObject({status: "committed"});
      expect(s.snapshot().history.undoDepth).toBe(before.history.undoDepth + index + 1);
    }
    const after = s.snapshot(); expect(after.pendingCommandCount).toBe(0);
    if (kind === "fields") expect(after.workbook.pivotEditor(model.pivotId)!.report.definition.measures).toMatchObject([{id: model.report.definition.measures[0].id, summarizeBy: "average"}]);
    else expect(after.workbook.pivotEditor(model.pivotId)!.report.definition).toMatchObject({grandTotalMode: "off", reportLayout: "compact", repeatItemLabels: false, style: {styleId: "mediumGreen", bandedColumns: true}});
    for (let i = 0; i < commands.length; i++) await s.undo();
    expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    for (let i = 0; i < commands.length; i++) await s.redo();
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {gate.hold = false; gate.releases.forEach(release => release()); s.cancelPendingCommands(); await Promise.allSettled(pending); s.dispose();}
});
it("cancels queued successors along with the running field edit", async () => {
  const {s, gate} = await fixture(), pending: Promise<unknown>[] = [];
  try {
    const before = s.snapshot(), model = getWorkbookPivotEditorReadModel(before)!;
    gate.hold = true;
    const first = s.execute(model.areas.find(area => area.area === "values")!.items[1].removeCommand!);
    const second = s.execute(model.measures[0].aggregations.find(option => option.summarizeBy === "average")!.command!); pending.push(first, second);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    expect(s.cancelPendingCommands()).toBe(true);
    expect(await first).toMatchObject({status: "rejected", code: "canceled"}); expect(await second).toMatchObject({status: "rejected", code: "canceled"});
    gate.hold = false; gate.releases[0]();
    expect(gate.releases).toHaveLength(1);
    expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().history).toEqual(before.history);
  } finally {gate.hold = false; gate.releases.forEach(release => release()); s.cancelPendingCommands(); await Promise.allSettled(pending); s.dispose();}
});
it("does not rebase queued edits across an intervening rename", async () => {
  const {s, gate} = await fixture(), pending: Promise<unknown>[] = [];
  try {
    const model = getWorkbookPivotEditorReadModel(s.snapshot())!;
    gate.hold = true;
    const first = s.execute(model.areas.find(area => area.area === "values")!.items[1].removeCommand!);
    const second = s.execute(model.measures[0].aggregations.find(option => option.summarizeBy === "average")!.command!); pending.push(first, second);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    expect(await s.execute({kind: "pivot.rename", pivotId: model.pivotId, name: "Intervening"})).toMatchObject({status: "committed"});
    gate.hold = false; gate.releases[0](); expect(await first).toMatchObject({status: "committed"});
    const afterFirst = s.snapshot();
    expect(await second).toMatchObject({status: "rejected", code: "staleRevision"});
    expect(s.snapshot().workbook).toBe(afterFirst.workbook); expect(s.snapshot().history).toEqual(afterFirst.history);
    expect(s.snapshot().workbook.pivotEditor(model.pivotId)!.report).toMatchObject({name: "Intervening", definition: {measures: [{summarizeBy: "sum"}]}});
    expect(gate.releases).toHaveLength(1);
  } finally {gate.hold = false; gate.releases.forEach(release => release()); s.cancelPendingCommands(); await Promise.allSettled(pending); s.dispose();}
});
it("undo cancels running and queued report edits before restoring history", async () => {
  const {s, gate} = await fixture(), pending: Promise<unknown>[] = [];
  try {
    const model = getWorkbookPivotEditorReadModel(s.snapshot())!;
    gate.hold = true;
    const first = s.execute(model.areas.find(area => area.area === "values")!.items[1].removeCommand!);
    const second = s.execute(model.measures[0].aggregations.find(option => option.summarizeBy === "average")!.command!); pending.push(first, second);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    expect(await s.undo()).toMatchObject({status: "committed"});
    expect(await first).toMatchObject({status: "rejected", code: "canceled"}); expect(await second).toMatchObject({status: "rejected", code: "canceled"});
    const undone = s.snapshot();
    expect(undone.workbook.pivotReports()).toHaveLength(0);
    gate.hold = false; gate.releases[0](); await Promise.resolve();
    expect(s.snapshot().workbook.document()).toEqual(undone.workbook.document()); expect(s.snapshot().history).toEqual(undone.history);
    expect(gate.releases).toHaveLength(1);
  } finally {gate.hold = false; gate.releases.forEach(release => release()); s.cancelPendingCommands(); await Promise.allSettled(pending); s.dispose();}
});
