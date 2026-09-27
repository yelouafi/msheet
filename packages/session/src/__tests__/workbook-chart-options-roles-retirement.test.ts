import { expect, it, vi } from "vitest";
vi.mock("@msheet/workbook", () => { throw Error("Use current workbook"); });
vi.mock("../SpreadsheetSession", () => { throw Error("Use current session"); });
import {
  createWorkbookChartEditor,
  createWorkbookSession,
  getWorkbookChartInsertionReadModel,
} from "../runtime";

const sheetId = "sheet-1";
const sourceRange = (col: number) => ({
  sheetId,
  range: { start: { row: 1, col }, end: { row: 2, col } },
});
async function fixture(
  data = "Month\tRevenue\tCost\tPlan\nJan\t10\t4\t12\nFeb\t15\t6\t18",
  selection = "A1:C3",
) {
  const session = createWorkbookSession({ rows: 12, cols: 8 }, error => { throw error; });
  try {
    await session.pasteText(data);
    session.goTo(selection);
    const insertion = getWorkbookChartInsertionReadModel(session.snapshot());
    if (!insertion.enabled) throw Error("Expected chart insertion");
    expect(await session.execute({
      kind: "session.insertChart",
      expectedRevision: insertion.expectedRevision,
      definition: {
        ...insertion.definition,
        anchor: { cell: insertion.preferredCell, offsetX: 12, offsetY: 12, width: 420, height: 260 },
      },
    })).toMatchObject({ status: "committed" });
    const id = session.snapshot().selectedSheetObjectId;
    if (!id) throw Error("Expected selected chart");
    const editor = createWorkbookChartEditor(session, id);
    const history = [session.snapshot().workbook.document()];
    return {
      session, editor, id,
      async edit(command: () => Promise<boolean>) {
        editor.read();
        expect(await command()).toBe(true);
        history.push(session.snapshot().workbook.document());
      },
      async verifyHistory() {
        for (let index = history.length - 2; index >= 0; index--) {
          await session.undo();
          expect(session.snapshot().workbook.document()).toEqual(history[index]);
        }
        for (let index = 1; index < history.length; index++) {
          await session.redo();
          expect(session.snapshot().workbook.document()).toEqual(history[index]);
        }
      },
      dispose() { editor.dispose(); session.dispose(); },
    };
  } catch (error) { session.dispose(); throw error; }
}

it("merges original option patches without replacing unrelated configuration", async () => {
  const f = await fixture();
  const { session, editor, id } = f;
  try {
    const original = session.snapshot().workbook.object(id)?.chart;
    await f.edit(() => editor.commands.updateAxis(id, "primaryValue", { maximum: 100 }));
    await f.edit(() => editor.commands.updateAxis(id, "primaryValue", { minimum: -10 }));
    await f.edit(() => editor.commands.updateLegend(id, { position: "bottom" }));
    await f.edit(() => editor.commands.updateDisplayOptions(id, { dataLabels: true, showGridlines: false }));
    expect(session.snapshot().workbook.object(id)?.chart).toEqual({
      ...original,
      axes: { primaryValue: { maximum: 100, minimum: -10 } },
      dataLabels: true,
      legend: { position: "bottom" },
      showGridlines: false,
    });
    await f.verifyHistory();
  } finally { f.dispose(); }
});

it("keeps the original numeric Scatter categories and values through conversion history", async () => {
  const f = await fixture("X\tY\n1\t2\n10\t5\n1000\t8", "A1:B4");
  const { session, editor, id } = f;
  try {
    await f.edit(() => editor.commands.setType(id, "scatter"));
    expect(session.snapshot().workbook.chartData(id)).toMatchObject({
      categories: [{ text: "1" }, { text: "10" }, { text: "1000" }],
      series: [{ name: "Y", points: [
        { y: { numericValue: 2 } },
        { y: { numericValue: 5 } },
        { y: { numericValue: 8 } },
      ] }],
    });
    await f.verifyHistory();
  } finally { f.dispose(); }
});

it("exposes original independent Bubble X, Y and size ranges and exact history", async () => {
  const f = await fixture();
  const { session, editor, id } = f;
  try {
    await f.edit(() => editor.commands.setType(id, "bubble"));
    await f.edit(() => editor.commands.setSeriesRange(id, 0, "xValues", sourceRange(2)));
    await f.edit(() => editor.commands.setSeriesRange(id, 0, "bubbleSizes", sourceRange(3)));
    expect(editor.read()?.chartType).toBe("bubble");
    expect(editor.read()?.series[0]).toMatchObject({
      allowedAxisGroups: ["primary"], bubbleSizeRangeText: "D2:D3",
      compatibleChartTypes: ["bubble"], xValuesRangeText: "C2:C3",
    });
    expect(session.snapshot().workbook.chartData(id)?.series[0]).toMatchObject({ points: [
      { y: { numericValue: 10 }, x: { numericValue: 4 }, bubbleSize: { numericValue: 12 } },
      { y: { numericValue: 15 }, x: { numericValue: 6 }, bubbleSize: { numericValue: 18 } },
    ] });
    await f.verifyHistory();
  } finally { f.dispose(); }
});
