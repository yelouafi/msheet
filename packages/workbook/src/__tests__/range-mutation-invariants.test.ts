import { describe, expect, it } from "vitest";
import {
  createBorderEdgeKey,
  getBorderEdgeOwnerForSide,
  getCellBorderEdgeRef,
  type BorderSide,
} from "@msheet/core/borders";
import type {
  CellCoord,
  CellData,
  ConditionalFormatCondition,
  SelectionRange,
} from "@msheet/core/types";
import { WorkbookKernel } from "../WorkbookKernel";
import { snapshotCellBundle } from "./helpers/cell-bundle";
import { unsafeGetMutableEngineStateForTest } from "./helpers/unsafe-engine-state";

const SpreadsheetEngine = WorkbookKernel;
type SpreadsheetEngine = WorkbookKernel;

const SIDES = ["top", "right", "bottom", "left"] as const satisfies readonly BorderSide[];

function patchDistinctBorders(
  engine: SpreadsheetEngine,
  sheetId: string,
  coord: CellCoord,
  color: string,
): void {
  engine.patchBorderEdges(sheetId, SIDES.map((side, index) => {
    const ref = getCellBorderEdgeRef(coord.row, coord.col, side);
    return {
      key: createBorderEdgeKey(ref.axis, ref.line, ref.offset),
      owner: getBorderEdgeOwnerForSide(side),
      style: {
        color: `${color}${index}`,
        width: index + 1,
        lineStyle: index % 2 === 0 ? "solid" as const : "dashed" as const,
      },
    };
  }));
}

function commentThread(label: string): NonNullable<CellData["commentThread"]> {
  const personId = "11111111-1111-4111-8111-111111111111";
  return {
    persons: [{ id: personId, displayName: `${label} reviewer` }],
    comments: [{
      id: "22222222-2222-4222-8222-222222222222",
      personId,
      createdAt: "2026-08-21T10:00:00.000Z",
      text: `${label} comment`,
    }],
  };
}

function attachAnnotations(
  engine: SpreadsheetEngine,
  sheetId: string,
  coord: CellCoord,
  label: string,
): void {
  const cell = unsafeGetMutableEngineStateForTest(engine).sheets[sheetId]!.cells[`${coord.row},${coord.col}`]!;
  cell.note = { author: "Ada", text: `${label} note` };
  cell.commentThread = commentThread(label);
}

function addRichLiteralBundle(
  engine: SpreadsheetEngine,
  sheetId: string,
  coord: CellCoord,
  label: string,
): void {
  engine.setCellInput(sheetId, coord.row, coord.col, "42");
  engine.formatCells(sheetId, [coord], {
    bold: true,
    bgColor: "#cceeff",
    displayFormat: "0.00",
  });
  engine.setCellHyperlink(sheetId, coord.row, coord.col, {
    kind: "external",
    target: `https://example.com/${label}`,
    tooltip: `${label} link`,
  });
  attachAnnotations(engine, sheetId, coord, label);
  patchDistinctBorders(engine, sheetId, coord, "#ab12");
  engine.addListDataValidationRule(sheetId, {
    ranges: [{ start: coord, end: coord }],
    values: ["42", "43"],
    allowBlank: false,
    invalidBehavior: "warn",
  });
  engine.addConditionalFormatRule(sheetId, {
    ranges: [{ start: coord, end: coord }],
    condition: { type: "cellValue", operator: "greaterThan", value: 40 },
    format: { italic: true, textColor: "#445566" },
  });
}

function withoutTranslatedFormula(bundle: ReturnType<typeof snapshotCellBundle>) {
  return { ...bundle, input: null, formulaReferences: [] };
}

function collectConditionalFormatFormulas(value: unknown): string[] {
  if (!value || typeof value !== "object") return [];
  const formulas: string[] = [];
  for (const [key, child] of Object.entries(value)) {
    if (key === "formula" && typeof child === "string") {
      formulas.push(child);
    } else {
      formulas.push(...collectConditionalFormatFormulas(child));
    }
  }
  return formulas;
}

describe("workbook range mutation bundle invariants", () => {
  const structuralCases = [
    {
      name: "inserts cells down",
      mergeEnd: { row: 4, col: 3 },
      formula: { source: { row: 6, col: 3 }, destination: { row: 7, col: 3 }, expected: "=D7+Sheet2!B2" },
      destination: { row: 4, col: 3 },
      mutate: (engine: SpreadsheetEngine, sheetId: string) => engine.insertCells(
        sheetId,
        { start: { row: 2, col: 3 }, end: { row: 2, col: 3 } },
        "down",
      ),
    },
    {
      name: "deletes cells up",
      mergeEnd: { row: 4, col: 3 },
      formula: { source: { row: 6, col: 3 }, destination: { row: 5, col: 3 }, expected: "=D5+Sheet2!B2" },
      destination: { row: 2, col: 3 },
      mutate: (engine: SpreadsheetEngine, sheetId: string) => engine.deleteCells(
        sheetId,
        { start: { row: 2, col: 3 }, end: { row: 2, col: 3 } },
        "up",
      ),
    },
    {
      name: "inserts cells right",
      mergeEnd: { row: 3, col: 4 },
      formula: { source: { row: 3, col: 6 }, destination: { row: 3, col: 7 }, expected: "=G4+Sheet2!B2" },
      destination: { row: 3, col: 4 },
      mutate: (engine: SpreadsheetEngine, sheetId: string) => engine.insertCells(
        sheetId,
        { start: { row: 3, col: 2 }, end: { row: 3, col: 2 } },
        "right",
      ),
    },
    {
      name: "deletes cells left",
      mergeEnd: { row: 3, col: 4 },
      formula: { source: { row: 3, col: 6 }, destination: { row: 3, col: 5 }, expected: "=E4+Sheet2!B2" },
      destination: { row: 3, col: 2 },
      mutate: (engine: SpreadsheetEngine, sheetId: string) => engine.deleteCells(
        sheetId,
        { start: { row: 3, col: 2 }, end: { row: 3, col: 2 } },
        "left",
      ),
    },
  ] as const;

  for (const structuralCase of structuralCases) {
    it(`${structuralCase.name} as one cell bundle`, () => {
      const engine = new SpreadsheetEngine({ persistence: null, rows: 12, cols: 12 });
      const sheetId = engine.getState().sheetOrder[0]!;
      const referenceSheetId = engine.addSheet();
      engine.setCellInput(referenceSheetId, 1, 1, "8");
      const source = { row: 3, col: 3 };
      addRichLiteralBundle(engine, sheetId, source, structuralCase.name);
      expect(engine.mergeRange(sheetId, {
        topLeft: source,
        bottomRight: structuralCase.mergeEnd,
      })).toMatchObject({ ok: true, changed: true });
      const vertical = structuralCase.formula.source.col === source.col;
      engine.setCellInput(
        sheetId,
        structuralCase.formula.source.row,
        structuralCase.formula.source.col,
        vertical ? "=D6+Sheet2!B2" : "=F4+Sheet2!B2",
      );

      const before = snapshotCellBundle(engine, sheetId, source);
      expect(structuralCase.mutate(engine, sheetId)).toBe(true);
      const after = snapshotCellBundle(engine, sheetId, structuralCase.destination);

      expect(after).toEqual(before);
      expect(engine.getCellData(
        sheetId,
        structuralCase.formula.destination.row,
        structuralCase.formula.destination.col,
      )?.input).toBe(structuralCase.formula.expected);
    });
  }

  it("rewrites cross-sheet formulas and range hyperlinks without moving the host bundle", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 8 });
    const hostSheetId = engine.getState().sheetOrder[0]!;
    const targetSheetId = engine.addSheet();
    engine.setCellInput(targetSheetId, 1, 1, "9");
    engine.setCellInput(hostSheetId, 0, 0, "=Sheet2!B2");
    engine.setCellHyperlink(hostSheetId, 0, 0, {
      kind: "range",
      sheetId: targetSheetId,
      range: { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
    });
    attachAnnotations(engine, hostSheetId, { row: 0, col: 0 }, "cross-sheet");
    const before = snapshotCellBundle(engine, hostSheetId, { row: 0, col: 0 });

    expect(engine.insertRows(targetSheetId, 0)).toBe(true);
    const after = snapshotCellBundle(engine, hostSheetId, { row: 0, col: 0 });

    expect(after.input).toBe("=Sheet2!B3");
    expect(after.formulaReferences).toEqual([{
      label: "Sheet2!B3",
      sheet: "Sheet2",
      cells: [{ row: 2, col: 1 }],
    }]);
    expect(after.hyperlink).toMatchObject({
      kind: "range",
      range: { start: { row: 2, col: 1 }, end: { row: 2, col: 1 } },
    });
    expect(withoutTranslatedFormula(after)).toEqual(withoutTranslatedFormula({
      ...before,
      hyperlink: after.hyperlink,
    }));
  });

  it("rejects a partial merge overlap without tearing any bundle semantics", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    const anchor = { row: 3, col: 3 };
    addRichLiteralBundle(engine, sheetId, anchor, "partial-merge");
    expect(engine.mergeRange(sheetId, {
      topLeft: anchor,
      bottomRight: { row: 3, col: 4 },
    })).toMatchObject({ ok: true });
    const before = snapshotCellBundle(engine, sheetId, anchor);

    const range = { start: { row: 2, col: 3 }, end: { row: 2, col: 3 } };
    expect(engine.canInsertCells(sheetId, range, "down")).toBe(false);
    expect(engine.insertCells(sheetId, range, "down")).toBe(false);
    expect(snapshotCellBundle(engine, sheetId, anchor)).toEqual(before);
  });

  it("rejects an insert that would shift a complete bundle beyond the grid edge", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 5, cols: 5 });
    const sheetId = engine.getState().sheetOrder[0]!;
    const edge = { row: 4, col: 2 };
    addRichLiteralBundle(engine, sheetId, edge, "edge");
    const before = snapshotCellBundle(engine, sheetId, edge);

    expect(engine.canInsertCells(sheetId, {
      start: edge,
      end: edge,
    }, "down")).toBe(false);
    expect(engine.insertCells(sheetId, {
      start: edge,
      end: edge,
    }, "down")).toBe(false);
    expect(snapshotCellBundle(engine, sheetId, edge)).toEqual(before);
  });

  const fillCases: Array<{
    direction: "down" | "up" | "left" | "right";
    source: CellCoord;
    destination: CellCoord;
    range: SelectionRange;
    expectedInput: string;
  }> = [
    { direction: "down", source: { row: 1, col: 1 }, destination: { row: 2, col: 1 }, range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } }, expectedInput: "=B3" },
    { direction: "up", source: { row: 2, col: 1 }, destination: { row: 1, col: 1 }, range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } }, expectedInput: "=B2" },
    { direction: "right", source: { row: 1, col: 1 }, destination: { row: 1, col: 2 }, range: { start: { row: 1, col: 1 }, end: { row: 1, col: 2 } }, expectedInput: "=C2" },
    { direction: "left", source: { row: 1, col: 2 }, destination: { row: 1, col: 1 }, range: { start: { row: 1, col: 1 }, end: { row: 1, col: 2 } }, expectedInput: "=B2" },
  ];

  it("writeCells applies undefined/preserve, null/clear, and cloned metadata values", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    const targetSheetId = engine.addSheet();
    engine.setCellInput(sheetId, 0, 0, "original");
    engine.setCellHyperlink(sheetId, 0, 0, { kind: "external", target: "https://original" });
    attachAnnotations(engine, sheetId, { row: 0, col: 0 }, "original");
    const original = snapshotCellBundle(engine, sheetId, { row: 0, col: 0 });

    expect(engine.writeCells([{
      kind: "input",
      sheetId,
      row: 0,
      col: 0,
      input: "preserved",
      hyperlink: undefined,
      note: undefined,
      commentThread: undefined,
    }])).toMatchObject({ ok: true });
    expect(snapshotCellBundle(engine, sheetId, { row: 0, col: 0 })).toMatchObject({
      hyperlink: original.hyperlink,
      note: original.note,
      commentThread: original.commentThread,
    });

    const hyperlink: NonNullable<CellData["hyperlink"]> = {
      kind: "range",
      sheetId: targetSheetId,
      range: { start: { row: 2, col: 2 }, end: { row: 3, col: 3 } },
    };
    const note: NonNullable<CellData["note"]> = { author: "Grace", text: "replacement" };
    const thread = commentThread("replacement");
    expect(engine.writeCells([{
      kind: "input",
      sheetId,
      row: 0,
      col: 0,
      input: "replaced",
      hyperlink,
      note,
      commentThread: thread,
    }])).toMatchObject({ ok: true });
    const replaced = snapshotCellBundle(engine, sheetId, { row: 0, col: 0 });
    hyperlink.range.start.row = 7;
    note.text = "mutated";
    thread.persons[0]!.displayName = "mutated";
    thread.comments[0]!.text = "mutated";
    expect(snapshotCellBundle(engine, sheetId, { row: 0, col: 0 })).toEqual(replaced);

    expect(engine.writeCells([{
      kind: "input",
      sheetId,
      row: 0,
      col: 0,
      input: "cleared",
      hyperlink: null,
      note: null,
      commentThread: null,
    }])).toMatchObject({ ok: true });
    expect(snapshotCellBundle(engine, sheetId, { row: 0, col: 0 })).toMatchObject({
      hyperlink: null,
      note: null,
      commentThread: null,
    });
  });

  for (const fillCase of fillCases) {
    it(`copy-fill ${fillCase.direction} clones cell content, format, border, validation, and annotations`, () => {
      const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
      const sheetId = engine.getState().sheetOrder[0]!;
      engine.setCellInput(sheetId, fillCase.source.row, fillCase.source.col, `=${String.fromCharCode(65 + fillCase.source.col)}${fillCase.source.row + 1}`);
      engine.formatCells(sheetId, [fillCase.source], { bold: true, bgColor: "#ddeeff" });
      patchDistinctBorders(engine, sheetId, fillCase.source, "#cd34");
      engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: fillCase.source, end: fillCase.source }],
        values: ["0"],
        invalidBehavior: "warn",
      });
      const targetSheetId = engine.addSheet();
      engine.setCellHyperlink(sheetId, fillCase.source.row, fillCase.source.col, {
        kind: "range",
        sheetId: targetSheetId,
        range: { start: { row: 4, col: 4 }, end: { row: 5, col: 5 } },
      });
      attachAnnotations(engine, sheetId, fillCase.source, fillCase.direction);
      engine.setCellInput(sheetId, fillCase.destination.row, fillCase.destination.col, "stale");
      engine.setCellHyperlink(sheetId, fillCase.destination.row, fillCase.destination.col, {
        kind: "external",
        target: "https://example.com/stale",
      });
      attachAnnotations(engine, sheetId, fillCase.destination, "stale");
      const sourceBundle = snapshotCellBundle(engine, sheetId, fillCase.source);

      expect(engine.fillRange(sheetId, fillCase.range, {
        kind: "copy",
        direction: fillCase.direction,
      })).toMatchObject({ ok: true, changed: true });
      const destinationBundle = snapshotCellBundle(engine, sheetId, fillCase.destination);

      expect(destinationBundle.input).toBe(fillCase.expectedInput);
      expect(destinationBundle.format).toEqual(sourceBundle.format);
      expect(destinationBundle.borders).toEqual(sourceBundle.borders);
      expect(destinationBundle.dataValidation).toEqual(sourceBundle.dataValidation);
      expect(destinationBundle.hyperlink).toEqual(sourceBundle.hyperlink);
      expect(destinationBundle.note).toEqual(sourceBundle.note);
      expect(destinationBundle.commentThread).toEqual(sourceBundle.commentThread);
    });
  }

  it("copy-fill metadata is deeply cloned and source absence clears stale destination metadata", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    const targetSheetId = engine.addSheet();
    engine.setCellInput(sheetId, 0, 0, "source");
    engine.setCellHyperlink(sheetId, 0, 0, {
      kind: "range",
      sheetId: targetSheetId,
      range: { start: { row: 2, col: 2 }, end: { row: 3, col: 3 } },
    });
    attachAnnotations(engine, sheetId, { row: 0, col: 0 }, "source");
    engine.setCellInput(sheetId, 1, 0, "destination");
    expect(engine.fillRange(sheetId, {
      start: { row: 0, col: 0 }, end: { row: 1, col: 0 },
    }, { kind: "copy", direction: "down" })).toMatchObject({ ok: true });
    const copied = snapshotCellBundle(engine, sheetId, { row: 1, col: 0 });

    const source = unsafeGetMutableEngineStateForTest(engine).sheets[sheetId]!.cells["0,0"]!;
    if (source.hyperlink?.kind === "range") source.hyperlink.range.start.row = 7;
    source.note!.text = "mutated";
    source.commentThread!.persons[0]!.displayName = "mutated";
    source.commentThread!.comments[0]!.text = "mutated";
    expect(snapshotCellBundle(engine, sheetId, { row: 1, col: 0 })).toEqual(copied);

    engine.setCellInput(sheetId, 3, 0, "plain source");
    engine.setCellInput(sheetId, 4, 0, "annotated destination");
    engine.setCellHyperlink(sheetId, 4, 0, { kind: "external", target: "https://stale" });
    attachAnnotations(engine, sheetId, { row: 4, col: 0 }, "stale");
    expect(engine.fillRange(sheetId, {
      start: { row: 3, col: 0 }, end: { row: 4, col: 0 },
    }, { kind: "copy", direction: "down" })).toMatchObject({ ok: true });
    expect(snapshotCellBundle(engine, sheetId, { row: 4, col: 0 })).toMatchObject({
      hyperlink: null,
      note: null,
      commentThread: null,
    });
  });

  it("copy-fill validation rejection rolls back rules and destination metadata", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Blocked");
    engine.setCellHyperlink(sheetId, 0, 0, { kind: "external", target: "https://source" });
    attachAnnotations(engine, sheetId, { row: 0, col: 0 }, "source");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["Allowed"],
      invalidBehavior: "reject",
      allowBlank: false,
    });
    engine.setCellInput(sheetId, 1, 0, "Destination");
    engine.setCellHyperlink(sheetId, 1, 0, { kind: "external", target: "https://destination" });
    attachAnnotations(engine, sheetId, { row: 1, col: 0 }, "destination");
    const before = snapshotCellBundle(engine, sheetId, { row: 1, col: 0 });

    expect(engine.fillRange(sheetId, {
      start: { row: 0, col: 0 }, end: { row: 1, col: 0 },
    }, { kind: "copy", direction: "down" })).toMatchObject({
      ok: false,
      changed: false,
    });
    expect(snapshotCellBundle(engine, sheetId, { row: 1, col: 0 })).toEqual(before);
  });

  it("series fill keeps destination annotations instead of copying source annotations", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellHyperlink(sheetId, 0, 0, { kind: "external", target: "https://source" });
    attachAnnotations(engine, sheetId, { row: 0, col: 0 }, "source");
    engine.setCellInput(sheetId, 1, 0, "destination");
    engine.setCellHyperlink(sheetId, 1, 0, { kind: "external", target: "https://destination" });
    attachAnnotations(engine, sheetId, { row: 1, col: 0 }, "destination");
    const before = snapshotCellBundle(engine, sheetId, { row: 1, col: 0 });

    expect(engine.fillRange(sheetId, {
      start: { row: 0, col: 0 }, end: { row: 1, col: 0 },
    }, { kind: "series", direction: "down", seriesType: "number", step: 1 }))
      .toMatchObject({ ok: true, changed: true });
    const after = snapshotCellBundle(engine, sheetId, { row: 1, col: 0 });
    expect(after.input).toBe("2");
    expect(after.hyperlink).toEqual(before.hyperlink);
    expect(after.note).toEqual(before.note);
    expect(after.commentThread).toEqual(before.commentThread);
  });

  it("cell-range snapshot history restores a cleared cell bundle exactly", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    const coord = { row: 2, col: 2 };
    addRichLiteralBundle(engine, sheetId, coord, "history");
    const before = snapshotCellBundle(engine, sheetId, coord);
    const history = engine.createCellRangeSnapshot(sheetId, { start: coord, end: coord });
    expect(engine.canUseCellRangeSnapshotHistory(sheetId)).toBe(true);

    expect(engine.clearCells(sheetId, [coord])).toMatchObject({
      ok: true,
      warnings: [{ code: "dataValidationWarning", behavior: "warn" }],
    });
    expect(engine.restoreCellRangeSnapshot(history)).toBe(true);
    expect(snapshotCellBundle(engine, sheetId, coord)).toEqual(before);
  });

  it("rebases every conditional-format formula shape when range subtraction changes its anchor", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    const ranges = [
      { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
      { start: { row: 4, col: 4 }, end: { row: 4, col: 4 } },
    ];
    const cases: Array<{
      condition: ConditionalFormatCondition;
      expectedFormulas: string[];
    }> = [
      {
        condition: { type: "formula", formula: "=A1=1" },
        expectedFormulas: ["=E5=1"],
      },
      {
        condition: {
          type: "cellValue",
          operator: "between",
          value: { kind: "formula", formula: "=A1" },
          value2: { kind: "formula", formula: "=B1" },
        },
        expectedFormulas: ["=E5", "=F5"],
      },
      {
        condition: {
          type: "text",
          operator: "contains",
          value: { kind: "formula", formula: "=A1" },
        },
        expectedFormulas: ["=E5"],
      },
      {
        condition: {
          type: "colorScale",
          minColor: "#000000",
          min: { type: "formula", value: { kind: "formula", formula: "=A1" } },
          maxColor: "#ffffff",
          max: { type: "formula", value: { kind: "formula", formula: "=B1" } },
        },
        expectedFormulas: ["=E5", "=F5"],
      },
      {
        condition: {
          type: "dataBar",
          color: "#4f86f7",
          min: { type: "formula", value: { kind: "formula", formula: "=A1" } },
          max: { type: "formula", value: { kind: "formula", formula: "=B1" } },
        },
        expectedFormulas: ["=E5", "=F5"],
      },
      {
        condition: {
          type: "iconSet",
          iconSet: "3Arrows",
          thresholds: [
            { type: "formula", value: { kind: "formula", formula: "=A1" } },
            { type: "percent", value: { kind: "formula", formula: "=B1" } },
          ],
        },
        expectedFormulas: ["=E5", "=F5"],
      },
      {
        condition: {
          type: "date",
          operator: "dateAfter",
          value: { kind: "formula", formula: "=A1" },
        },
        expectedFormulas: ["=E5"],
      },
    ];
    const formulaRuleIds = cases.map(({ condition }) => engine.addConditionalFormatRule(sheetId, {
      ranges,
      condition,
      format: { bold: true },
    }));
    const literalCondition = {
      type: "cellValue" as const,
      operator: "greaterThan" as const,
      value: 1,
    };
    const literalRuleId = engine.addConditionalFormatRule(sheetId, {
      ranges,
      condition: literalCondition,
      format: { italic: true },
    });
    expect(formulaRuleIds.every(Boolean)).toBe(true);
    expect(literalRuleId).not.toBeNull();
    const priorities = new Map(
      (engine.getState().sheets[sheetId]!.conditionalFormats ?? [])
        .map((rule) => [rule.id, rule.priority]),
    );

    expect(engine.clearConditionalFormatRulesInRanges(sheetId, [ranges[0]!])).toBe(true);

    for (const [index, id] of formulaRuleIds.entries()) {
      const rule = engine.getState().sheets[sheetId]!.conditionalFormats
        ?.find((candidate) => candidate.id === id);
      expect(rule?.ranges).toEqual([ranges[1]]);
      expect(collectConditionalFormatFormulas(rule?.condition))
        .toEqual(cases[index]!.expectedFormulas);
      expect(rule?.priority).toBe(priorities.get(id!));
    }
    const literalRule = engine.getState().sheets[sheetId]!.conditionalFormats
      ?.find((candidate) => candidate.id === literalRuleId);
    expect(literalRule?.ranges).toEqual([ranges[1]]);
    expect(literalRule?.condition).toEqual(literalCondition);
    expect(literalRule?.priority).toBe(priorities.get(literalRuleId!));
  });

  it("rewrites moved references in existing conditional formats while skipping pasted targets", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const sourceSheetId = engine.getState().sheetOrder[0]!;
    const targetSheetId = engine.addSheet();
    const outsideRuleId = engine.addConditionalFormatRule(sourceSheetId, {
      ranges: [{ start: { row: 4, col: 4 }, end: { row: 4, col: 4 } }],
      condition: { type: "formula", formula: "=A1=1" },
      format: { bold: true },
    });
    const pastedRuleId = engine.addConditionalFormatRule(targetSheetId, {
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
      condition: { type: "formula", formula: "=Sheet1!A1=1" },
      format: { italic: true },
    });
    expect(outsideRuleId).not.toBeNull();
    expect(pastedRuleId).not.toBeNull();

    expect(engine.rewriteConditionalFormatFormulaReferencesForMove({
      sourceSheetName: "Sheet1",
      targetSheetName: "Sheet2",
      sourceStart: { row: 0, col: 0 },
      sourceEnd: { row: 0, col: 0 },
      targetStart: { row: 0, col: 1 },
      skipSheetId: targetSheetId,
      skipRanges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
    })).toBe(true);

    expect(engine.getState().sheets[sourceSheetId]!.conditionalFormats
      ?.find((rule) => rule.id === outsideRuleId)?.condition).toEqual({
      type: "formula",
      formula: "=Sheet2!B1=1",
    });
    expect(engine.getState().sheets[targetSheetId]!.conditionalFormats
      ?.find((rule) => rule.id === pastedRuleId)?.condition).toEqual({
      type: "formula",
      formula: "=Sheet1!A1=1",
    });
  });
});
