import { describe, expect, it } from "vitest";
import { parseSheetCellKey, sheetCellKey } from "@msheet/core/cell-address";
import { SpreadsheetEngine } from "../index";

/**
 * Regression coverage for sheet-qualified key decoding.
 *
 * Formula-layer keys are `sheet!row,col`. The sheet component is
 * unconstrained — worksheet names may legally contain `!` (Excel forbids only
 * `\ / ? * [ ] :`), and imported documents may supply any sheet id — while the
 * coordinate suffix is always `row,col`. Decoding therefore has to split on
 * the LAST separator.
 *
 * Splitting on the first one used to corrupt every dependency key belonging to
 * such a sheet. Evaluation still resolved correctly, so the first computed
 * value was right and the cell then silently stopped updating forever.
 */

const numberValue = (engine: SpreadsheetEngine, sheetId: string, row: number, col: number) => {
  const value = engine.getCellData(sheetId, row, col)?.value;
  return value && typeof value === "object" && "value" in value
    ? (value as { value: unknown }).value
    : value;
};

describe("parseSheetCellKey", () => {
  it("round-trips keys built by sheetCellKey", () => {
    expect(parseSheetCellKey(sheetCellKey("s1", 4, 2))).toEqual(["s1", "4,2"]);
  });

  it("splits on the last separator so the sheet part may contain '!'", () => {
    expect(parseSheetCellKey("Q1!Report!0,0")).toEqual(["Q1!Report", "0,0"]);
    expect(parseSheetCellKey(sheetCellKey("a!b!c", 12, 7))).toEqual(["a!b!c", "12,7"]);
  });

  it("treats a key with no separator as an unresolvable sheet part", () => {
    expect(parseSheetCellKey("0,0")).toEqual(["0,0", ""]);
  });
});

describe("dependency propagation across a sheet whose name contains '!'", () => {
  it("recalculates a cross-sheet dependent when its source changes", () => {
    const engine = new SpreadsheetEngine();
    const home = engine.getState().sheetOrder[0]!;
    const source = engine.addSheet();

    expect(engine.renameSheet(source, "Q1!Report")).toBe(true);

    engine.setCellInput(source, 0, 0, "10");
    engine.setCellInput(home, 0, 0, "='Q1!Report'!A1 * 2");
    expect(numberValue(engine, home, 0, 0)).toBe(20);

    // The regression: this second write left the dependent at 20 forever,
    // because the dependency edge was recorded under a corrupt key.
    engine.setCellInput(source, 0, 0, "50");
    expect(numberValue(engine, home, 0, 0)).toBe(100);

    engine.setCellInput(source, 0, 0, "1");
    expect(numberValue(engine, home, 0, 0)).toBe(2);
  });

  it("propagates through a range reference on such a sheet", () => {
    const engine = new SpreadsheetEngine();
    const home = engine.getState().sheetOrder[0]!;
    const source = engine.addSheet();
    engine.renameSheet(source, "A!B");

    engine.setCellInput(source, 0, 0, "1");
    engine.setCellInput(source, 1, 0, "2");
    engine.setCellInput(source, 2, 0, "3");
    engine.setCellInput(home, 0, 0, "=SUM('A!B'!A1:A3)");
    expect(numberValue(engine, home, 0, 0)).toBe(6);

    engine.setCellInput(source, 1, 0, "20");
    expect(numberValue(engine, home, 0, 0)).toBe(24);
  });

  it("propagates through a chain that crosses the sheet twice", () => {
    const engine = new SpreadsheetEngine();
    const home = engine.getState().sheetOrder[0]!;
    const source = engine.addSheet();
    engine.renameSheet(source, "Q1!Report");

    engine.setCellInput(source, 0, 0, "5");
    engine.setCellInput(source, 1, 0, "='Q1!Report'!A1 + 1");
    engine.setCellInput(home, 0, 0, "='Q1!Report'!A2 * 10");
    expect(numberValue(engine, home, 0, 0)).toBe(60);

    engine.setCellInput(source, 0, 0, "9");
    expect(numberValue(engine, source, 1, 0)).toBe(10);
    expect(numberValue(engine, home, 0, 0)).toBe(100);
  });

  it("keeps propagating after the sheet is renamed into and out of the hazard", () => {
    const engine = new SpreadsheetEngine();
    const home = engine.getState().sheetOrder[0]!;
    const source = engine.addSheet();

    engine.renameSheet(source, "Plain");
    engine.setCellInput(source, 0, 0, "10");
    engine.setCellInput(home, 0, 0, "=Plain!A1 * 2");
    expect(numberValue(engine, home, 0, 0)).toBe(20);

    engine.renameSheet(source, "Q1!Report");
    engine.setCellInput(source, 0, 0, "30");
    expect(numberValue(engine, home, 0, 0)).toBe(60);

    engine.renameSheet(source, "Plain");
    engine.setCellInput(source, 0, 0, "50");
    expect(numberValue(engine, home, 0, 0)).toBe(100);
  });

  it("propagates through a spill anchor hosted on such a sheet", () => {
    const engine = new SpreadsheetEngine();
    const home = engine.getState().sheetOrder[0]!;
    const source = engine.addSheet();
    engine.renameSheet(source, "Q1!Report");

    engine.setCellInput(source, 0, 0, "3");
    engine.setCellInput(source, 0, 2, "=SEQUENCE(A1)");
    engine.setCellInput(home, 0, 0, "='Q1!Report'!C3 * 10");
    expect(numberValue(engine, home, 0, 0)).toBe(30);

    engine.setCellInput(source, 0, 0, "1");
    expect(numberValue(engine, home, 0, 0)).toBe(0);
  });

  it("survives a document round trip", () => {
    const engine = new SpreadsheetEngine();
    const home = engine.getState().sheetOrder[0]!;
    const source = engine.addSheet();
    engine.renameSheet(source, "Q1!Report");
    engine.setCellInput(source, 0, 0, "10");
    engine.setCellInput(home, 0, 0, "='Q1!Report'!A1 * 2");

    const reloaded = SpreadsheetEngine.fromDocument(engine.createWorkbookDocument());
    expect(numberValue(reloaded, home, 0, 0)).toBe(20);

    reloaded.setCellInput(source, 0, 0, "50");
    expect(numberValue(reloaded, home, 0, 0)).toBe(100);
  });
});
