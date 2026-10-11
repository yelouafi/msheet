import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {CORPUS_WORKBOOKS, corpusCoordinate} from "./helpers/corpus-workbooks";

beforeEach(() => vi.stubEnv("TZ", "UTC"));
afterEach(() => vi.unstubAllEnvs());
const number = (value: number) => ({kind: "number", value});

it("literals-errors publishes dates, numeric text coercion, boolean coercion and empty-text distinctions", async () => {
  const {runtime} = await CORPUS_WORKBOOKS[1].create();
  try {
    const snapshot = runtime.snapshot(), document = snapshot.document();
    expect(document.sheetOrder).toEqual(["sheet-1"]);
    expect(document.sheets["sheet-1"].cells).toHaveLength(16);
    expect(document.results.cells["sheet-1"]).toHaveLength(16);
    expect(["A1", "A2", "A3", "A4", "A5", "E1", "E2", "E3", "E4", "E5", "E6", "G2"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.value)).toEqual([
      number(7), number(0.5), number(45659), "123", true, number(125), number(0), number(2), number(11), true, false, "",
    ]);
    expect(snapshot.cell("sheet-1", corpusCoordinate("G1"))).toBeUndefined();
    expect(["C1", "C2", "C3", "C4"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.value)).toEqual([
      {kind: "error", type: "#VALUE!"}, {kind: "error", type: "#NUM!"},
      {kind: "error", type: "#NAME?", message: "Unknown function: MissingFunction"}, {kind: "error", type: "#DIV/0!"},
    ]);
  } finally {runtime.dispose();}
});
it("refs-names-tables publishes scoped names, totals, LAMBDA and edited dynamic dependencies across three sheets", async () => {
  const {runtime} = await CORPUS_WORKBOOKS[2].create();
  try {
    const snapshot = runtime.snapshot(), document = snapshot.document();
    expect(document.sheetOrder).toEqual(["sheet-1", "sheet-2", "sheet-3"]);
    expect(Object.keys(snapshot.namedRanges)).toHaveLength(2);
    expect(Object.keys(snapshot.tables)).toEqual(["table-1"]);
    expect(snapshot.tables["table-1"].showTotals).toBe(true);
    expect(document.sheetOrder.map(id => document.sheets[id].cells.length)).toEqual([10, 3, 7]);
    expect(snapshot.cell("sheet-1", corpusCoordinate("E4"))?.value).toEqual(number(10));
    expect(snapshot.cell("sheet-2", corpusCoordinate("B1"))?.value).toEqual(number(22));
    expect(["A1", "A2", "A3", "A4", "A6", "C3", "C4"].map(address => snapshot.cell("sheet-3", corpusCoordinate(address))?.value)).toEqual([
      number(27), number(17), number(10), number(10), number(15), number(17), number(9),
    ]);
  } finally {runtime.dispose();}
});
it("spills-cycles publishes array families, blocked spills, newcomer priority, shrunk claims and circular geometry", async () => {
  const {runtime} = await CORPUS_WORKBOOKS[3].create();
  try {
    const snapshot = runtime.snapshot(), document = snapshot.document();
    expect(document.sheetOrder).toEqual(["sheet-1"]);
    expect(document.results.cells["sheet-1"]).toHaveLength(31);
    expect(Object.keys(snapshot.tables)).toEqual(["table-1"]);
    expect(["A1", "B3", "D1", "E2", "G1", "G3", "I1", "I2", "E6", "E7", "G7", "G8"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.value)).toEqual([
      number(10), number(20), number(14), number(20), number(1), number(3), number(2), number(1), number(10), number(20), number(1), number(2),
    ]);
    expect(["A6", "D7", "I7"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.value)).toEqual([
      {kind: "error", type: "#SPILL!"}, {kind: "error", type: "#SPILL!"}, {kind: "error", type: "#SPILL!"},
    ]);
    expect(snapshot.cell("sheet-1", corpusCoordinate("G7"))?.spill).toEqual({kind: "anchor", height: 2, width: 1});
    expect(snapshot.cell("sheet-1", corpusCoordinate("G9"))).toBeUndefined();
    expect(snapshot.cell("sheet-1", corpusCoordinate("G10"))).toBeUndefined();
    expect(["A13", "B13", "D13", "F13", "F14", "F15"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.value)).toEqual([
      {kind: "error", type: "#CYCLE!"}, {kind: "error", type: "#CYCLE!"}, {kind: "error", type: "#CYCLE!"},
      {kind: "error", type: "#CYCLE!"}, {kind: "error", type: "#CYCLE!"}, {kind: "error", type: "#CYCLE!"},
    ]);
    expect(["F13", "F14", "F15"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.spill)).toEqual([
      {kind: "anchor", height: 3, width: 1}, {kind: "child", anchor: {row: 12, col: 5}}, {kind: "child", anchor: {row: 12, col: 5}},
    ]);
  } finally {runtime.dispose();}
});
