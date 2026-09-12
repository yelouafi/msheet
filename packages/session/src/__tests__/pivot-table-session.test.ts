import { beforeEach, describe, expect, it, vi } from "vitest";
import { numericToApproxNumber, isNumericValue } from "@msheet/core/numeric";
import { buildDateSerial } from "@msheet/core/temporal";
import {
  computePivotOutput,
  getPivotDateGroupingFieldId,
  getPivotManualGroupingFieldId,
  getPivotManualGroupingMemberValue,
  getPivotNumericGroupingFieldId,
  type ComputePivotResultInput,
  type PivotComputationExecution,
  type PivotComputationExecutor,
  type PivotComputationOutput,
} from "@msheet/pivot";
import {
  SpreadsheetEngine,
} from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

interface DeferredPivotExecution {
  canceled: boolean;
  input: ComputePivotResultInput;
  resolve(result: PivotComputationOutput): void;
}

function createDeferredPivotExecutor(): {
  executions: DeferredPivotExecution[];
  executor: PivotComputationExecutor;
} {
  const executions: DeferredPivotExecution[] = [];
  return {
    executions,
    executor: {
      execute(input): PivotComputationExecution {
        let resolve!: (result: PivotComputationOutput) => void;
        const result = new Promise<PivotComputationOutput>((nextResolve) => {
          resolve = nextResolve;
        });
        const execution: DeferredPivotExecution = {
          canceled: false,
          input,
          resolve,
        };
        executions.push(execution);
        return {
          cancel(): void {
            execution.canceled = true;
          },
          result,
        };
      },
    },
  };
}

function createHarness(
  rows = 20,
  cols = 10,
  pivotComputationExecutor?: PivotComputationExecutor,
) {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows,
    cols,
    ...(pivotComputationExecutor ? { pivotComputationExecutor } : {}),
  });
  const session = new SpreadsheetSession(engine);
  return { engine, session };
}

function createAutomaticPivot(session: SpreadsheetSession) {
  return session.pivotTables.createFromSelection(undefined, {
    initialFieldPlacement: "automatic",
  });
}

function setSalesSource(
  engine: SpreadsheetEngine,
  sheetId: string,
): void {
  const rows = [
    ["Region", "Units", "Sales"],
    ["East", "2", "20"],
    ["West", "3", "30"],
  ];
  rows.forEach((row, rowIndex) => {
    row.forEach((value, colIndex) => {
      engine.setCellInput(sheetId, rowIndex, colIndex, value);
    });
  });
}

function cellValue(
  engine: SpreadsheetEngine,
  sheetId: string,
  row: number,
  col: number,
) {
  const value = engine.getCellData(sheetId, row, col)?.value ?? null;
  return isNumericValue(value) ? numericToApproxNumber(value) : value;
}

describe("PivotTableSessionFacet", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;
  let sourceSheetId: string;

  beforeEach(() => {
    ({ engine, session } = createHarness());
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
  });

  it("creates an empty range-backed PivotTable without assigning fields", () => {
    expect(session.pivotTables.getInsertReadModel()).toEqual({
      canCreate: true,
      destination: { kind: "newSheet" },
      destinationSheets: [
        { id: sourceSheetId, name: "Sheet1" },
      ],
      source: {
        kind: "range",
        label: "=Sheet1!$A$1:$C$3",
      },
      fields: [
        {
          id: "pivot-source-1:field:1",
          kind: "text",
          name: "Region",
          isNumeric: false,
          defaultAreas: [],
        },
        {
          id: "pivot-source-1:field:2",
          kind: "number",
          name: "Units",
          isNumeric: true,
          defaultAreas: [],
        },
        {
          id: "pivot-source-1:field:3",
          kind: "number",
          name: "Sales",
          isNumeric: true,
          defaultAreas: [],
        },
      ],
    });

    const result = session.pivotTables.dispatchCreateCommand({
      kind: "createPivotTableFromSelection",
      destination: { kind: "newSheet" },
    });

    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const destinationSheetId = result.pivotTable.sheetId;
    expect(destinationSheetId).not.toBe(sourceSheetId);
    expect(session.getState()).toMatchObject({
      activeSheetId: destinationSheetId,
      selection: {
        activeCell: { row: 0, col: 0 },
      },
    });
    expect(result.pivotTable.definition).toMatchObject({
      rowFieldIds: [],
      columnFieldIds: [],
      filters: [],
      measures: [],
    });
    expect(cellValue(engine, destinationSheetId, 0, 0)).toBeNull();

    expect(session.pivotTables.getActivePivotTableId()).toBe(result.pivotTable.id);
    expect(session.pivotTables.getFieldListReadModel()).toMatchObject({
      pivotTableId: result.pivotTable.id,
      name: "PivotTable1",
      sourceLabel: "=Sheet1!$A$1:$C$3",
      fields: [
        { name: "Region", isNumeric: false },
        { name: "Units", isNumeric: true },
        { name: "Sales", isNumeric: true },
      ],
      grandTotals: {
        mode: "rowsAndColumns",
        options: [
          { mode: "rowsAndColumns" },
          { mode: "rowsOnly" },
          { mode: "columnsOnly" },
          { mode: "off" },
        ],
      },
      areas: {
        filters: [],
        columns: [],
        rows: [],
        values: [],
      },
      selectedCell: {
        role: "blank",
      },
    });
    expect(session.pivotTables.getGridOverlayReadModel()).toMatchObject({
      bounds: {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 0, col: 0 },
      },
      cells: [{
        coord: { row: 0, col: 0 },
        id: `${result.pivotTable.id}:cell:0:0`,
        role: "blank",
      }],
      filters: [],
      headers: [],
      pivotTableId: result.pivotTable.id,
      sheetId: destinationSheetId,
    });

    session.selection.setActiveCell({ row: 10, col: 9 });
    expect(session.pivotTables.getGridOverlayReadModel()).toBeNull();
  });

  it("exposes and dispatches a semantic conditional-format scope for Pivot values", () => {
    const created = session.pivotTables.dispatchCreateCommand({
      kind: "createPivotTableFromSelection",
      destination: { kind: "newSheet" },
      initialFieldPlacement: "automatic",
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
    const resultState = engine.getPivotTableResultState(created.pivotTable.id)!;
    const salesCell = resultState.layout!.cells.find(
      (cell) => cell.coordinates?.measureId === "pivot-source-1:measure:2",
    )!;
    const selectedCell = {
      row: resultState.region!.range.start.row + salesCell.offset.row,
      col: resultState.region!.range.start.col + salesCell.offset.col,
    };
    session.selection.setRange(selectedCell, selectedCell);

    const option = session.conditionalFormats.getPanelViewModel().pivotScopeOption;
    expect(option).toMatchObject({
      measureCaption: "Sum of Sales",
      pivotTableName: created.pivotTable.name,
      scope: {
        kind: "pivotTableValues",
        pivotTableId: created.pivotTable.id,
        measureId: "pivot-source-1:measure:2",
      },
    });
    expect(session.conditionalFormats.addGreaterThanRule(
      25,
      { bgColor: "#ffcccc" },
      undefined,
      false,
      option!.scope,
    )).toBe(true);

    const rule = engine.getSheet(created.pivotTable.sheetId)!.conditionalFormats![0]!;
    expect(rule.scope).toEqual(option!.scope);
    expect(rule.ranges.length).toBeGreaterThan(0);
    expect(session.conditionalFormats.getPivotScopeReadModel(rule.scope!)).toEqual(option);
  });

  it("selects PivotTable labels, values, or the entire generated report", () => {
    const created = session.pivotTables.dispatchCreateCommand({
      kind: "createPivotTableFromSelection",
      destination: { kind: "newSheet" },
      initialFieldPlacement: "automatic",
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(session.pivotTables.getSelectionReadModel()).toEqual({
      pivotTableId: created.pivotTable.id,
      selectLabelsCommand: {
        kind: "selectPivotTableRegion",
        pivotTableId: created.pivotTable.id,
        target: "labels",
      },
      selectReportCommand: {
        kind: "selectPivotTableRegion",
        pivotTableId: created.pivotTable.id,
        target: "report",
      },
      selectValuesCommand: {
        kind: "selectPivotTableRegion",
        pivotTableId: created.pivotTable.id,
        target: "values",
      },
    });

    expect(session.pivotTables.dispatchCommand({
      kind: "selectPivotTableRegion",
      pivotTableId: created.pivotTable.id,
      target: "values",
    })).toMatchObject({ ok: true, changed: true });
    expect(session.getState().selection).toEqual({
      activeCell: { row: 1, col: 1 },
      ranges: [{
        start: { row: 1, col: 1 },
        end: { row: 3, col: 2 },
      }],
    });

    const pivotSection = session.gridContextMenu.getModel("cell").sections.find(
      (section) => section.kind === "pivot",
    );
    expect(pivotSection?.items).toEqual(expect.arrayContaining([{
      kind: "pivotSelection",
      items: [
        expect.objectContaining({ kind: "selectPivotTableReport" }),
        expect.objectContaining({ kind: "selectPivotTableLabels" }),
        expect.objectContaining({ kind: "selectPivotTableValues" }),
      ],
    }]));

    expect(session.gridContextMenu.execute({
      kind: "selectPivotTableRegion",
      pivotTableId: created.pivotTable.id,
      target: "labels",
    })).toBe(true);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [
        { start: { row: 0, col: 0 }, end: { row: 0, col: 2 } },
        { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
      ],
    });

    expect(session.gridContextMenu.execute({
      kind: "selectPivotTableRegion",
      pivotTableId: created.pivotTable.id,
      target: "report",
    })).toBe(true);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [{
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      }],
    });

    session.selection.setActiveCell({ row: 10, col: 9 });
    expect(session.pivotTables.getSelectionReadModel()).toBeNull();
  });

  it("recomputes a stored PivotTable selection command after report-layout changes", () => {
    const local = createHarness(30, 10);
    const localSheetId = local.session.getState().activeSheetId;
    [
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["East", "Cambridge", "10"],
      ["West", "Miami", "30"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        local.engine.setCellInput(localSheetId, rowIndex, colIndex, value);
      });
    });
    local.session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 2 });
    const created = local.session.pivotTables.dispatchCreateCommand({
      kind: "createPivotTableFromSelection",
      destination: { kind: "newSheet" },
      initialFieldPlacement: "automatic",
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
    const selectionModel = local.session.pivotTables.getSelectionReadModel()!;

    expect(local.session.pivotTables.dispatchCommand(
      selectionModel.selectValuesCommand,
    )).toMatchObject({ ok: true });
    expect(local.session.getState().selection.ranges).toEqual([{
      start: { row: 1, col: 2 },
      end: { row: 4, col: 2 },
    }]);

    expect(local.session.pivotTables.dispatchCommand({
      kind: "setPivotTableReportLayout",
      pivotTableId: created.pivotTable.id,
      layout: "compact",
    })).toMatchObject({ ok: true, changed: true });
    expect(local.session.pivotTables.dispatchCommand(
      selectionModel.selectValuesCommand,
    )).toMatchObject({ ok: true });
    expect(local.session.getState().selection.ranges).toEqual([
      { start: { row: 2, col: 1 }, end: { row: 3, col: 1 } },
      { start: { row: 5, col: 1 }, end: { row: 6, col: 1 } },
    ]);

    expect(local.session.pivotTables.dispatchCommand(
      selectionModel.selectReportCommand,
    )).toMatchObject({ ok: true });
    expect(local.session.getState().selection.ranges).toEqual([{
      start: { row: 0, col: 0 },
      end: { row: 6, col: 1 },
    }]);
  });

  it("builds the field list from the workbook's resolved source cache", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const resolveSource = vi.spyOn(engine, "resolvePivotSource");

    expect(session.pivotTables.getFieldListReadModel()).not.toBeNull();

    expect(resolveSource).not.toHaveBeenCalled();
  });

  it("shows contributing PivotTable records on a new undoable worksheet", () => {
    const created = session.pivotTables.dispatchCreateCommand({
      kind: "createPivotTableFromSelection",
      destination: { kind: "newSheet" },
      initialFieldPlacement: "automatic",
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed.");

    const pivotSheetId = created.pivotTable.sheetId;
    session.selection.setRange({ row: 3, col: 2 }, { row: 3, col: 2 });
    const materializeDetails = vi.spyOn(engine, "getPivotTableDetailsAtCell");
    const readModel = session.pivotTables.getShowDetailsReadModel();
    expect(readModel).toEqual({
      command: {
        kind: "showPivotTableDetails",
        pivotTableId: created.pivotTable.id,
        sheetId: pivotSheetId,
        row: 3,
        col: 2,
      },
    });
    expect(materializeDetails).not.toHaveBeenCalled();

    const shown = session.pivotTables.dispatchCommand(
      readModel!.command,
    );
    expect(materializeDetails).toHaveBeenCalledTimes(1);
    expect(shown).toMatchObject({
      ok: true,
      changed: true,
      pivotTableId: created.pivotTable.id,
      recordCount: 2,
    });
    if (!shown.ok || !shown.destinationSheetId) {
      throw new Error("Expected a detail worksheet.");
    }
    const detailSheetId = shown.destinationSheetId;
    expect(session.getState()).toMatchObject({
      activeSheetId: detailSheetId,
      selection: { activeCell: { row: 0, col: 0 } },
    });
    expect([
      cellValue(engine, detailSheetId, 0, 0),
      cellValue(engine, detailSheetId, 0, 1),
      cellValue(engine, detailSheetId, 0, 2),
    ]).toEqual(["Region", "Units", "Sales"]);
    expect([
      cellValue(engine, detailSheetId, 1, 0),
      cellValue(engine, detailSheetId, 1, 1),
      cellValue(engine, detailSheetId, 1, 2),
    ]).toEqual(["East", 2, 20]);
    expect([
      cellValue(engine, detailSheetId, 2, 0),
      cellValue(engine, detailSheetId, 2, 1),
      cellValue(engine, detailSheetId, 2, 2),
    ]).toEqual(["West", 3, 30]);
    expect(engine.getCellData(detailSheetId, 0, 0)?.format)
      .toEqual({ bold: true });

    session.undo();
    expect(engine.getState().sheets[detailSheetId]).toBeUndefined();
    session.redo();
    expect(cellValue(engine, detailSheetId, 2, 2)).toBe(30);
  });

  it("changes grand-total visibility through durable undoable PivotTable commands", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let model = session.pivotTables.getFieldListReadModel()!;
    expect(model.grandTotals.mode).toBe("rowsAndColumns");
    expect(model.grandTotals.options.map((option) => option.mode)).toEqual([
      "rowsAndColumns",
      "rowsOnly",
      "columnsOnly",
      "off",
    ]);
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 0))
      .toBe("Grand Total");
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout)
      .toMatchObject({ width: 3, height: 4 });

    const offCommand = model.grandTotals.options.find(
      (option) => option.mode === "off",
    )!.command;
    expect(session.pivotTables.dispatchCommand(offCommand)).toEqual({
      ok: true,
      changed: true,
      pivotTableId: created.pivotTable.id,
    });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition)
      .toMatchObject({ grandTotalMode: "off" });
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout)
      .toMatchObject({ width: 3, height: 3 });
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 0)).toBeNull();
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.result?.cells)
      .toEqual(expect.arrayContaining([
        expect.objectContaining({
          role: "grandTotal",
          coordinates: {
            row: [],
            column: [],
            measureId: "pivot-source-1:measure:1",
          },
        }),
      ]));
    expect(session.getState().undoStack).toHaveLength(2);

    model = session.pivotTables.getFieldListReadModel()!;
    expect(model.grandTotals.mode).toBe("off");
    expect(session.pivotTables.dispatchCommand(
      model.grandTotals.options.find(
        (option) => option.mode === "off",
      )!.command,
    )).toEqual({
      ok: true,
      changed: false,
      pivotTableId: created.pivotTable.id,
    });
    expect(session.getState().undoStack).toHaveLength(2);

    session.undo();
    expect(engine.getPivotTable(created.pivotTable.id)?.definition)
      .toMatchObject({ grandTotalMode: "rowsAndColumns" });
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 0))
      .toBe("Grand Total");

    session.redo();
    expect(engine.getPivotTable(created.pivotTable.id)?.definition)
      .toMatchObject({ grandTotalMode: "off" });
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 0)).toBeNull();

    expect(session.pivotTables.dispatchCommand({
      kind: "setPivotTableGrandTotalMode",
      pivotTableId: created.pivotTable.id,
      mode: "invalid",
    })).toEqual({
      ok: false,
      code: "invalidCommand",
    });
  });

  it("authors stable named-range and chart consumers from the full Pivot result", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const resultState = engine.getPivotTableResultState(created.pivotTable.id);
    const region = resultState?.region;
    expect(region).toBeDefined();
    if (!region) return;

    session.selection.setRange(region.range.start, region.range.end);
    expect(session.goTo.defineNamedRange("PivotReport")).toBe(true);
    expect(engine.getNamedRange("PivotReport")).toMatchObject({
      sheetId: created.pivotTable.sheetId,
      start: region.range.start,
      end: region.range.end,
      source: {
        kind: "pivotTableResult",
        pivotTableId: created.pivotTable.id,
      },
    });

    const chart = session.sheetObjects.createChartFromSelection();
    expect(chart?.chart?.source).toEqual({
      kind: "pivotTableResult",
      pivotTableId: created.pivotTable.id,
      orientation: "columns",
    });
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      sourceKind: "pivotTableResult",
      sourcePivotTableId: created.pivotTable.id,
      sourceSheetId: created.pivotTable.sheetId,
      pivotTableSourceOptions: [{
        id: created.pivotTable.id,
        name: created.pivotTable.name,
        sheetId: created.pivotTable.sheetId,
        sheetName: "Sheet2",
      }],
    });
  });

  it("applies durable PivotTable presets and row/column banding options", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.style,
    ).toEqual({
      styleId: "lightGreen",
      showRowHeaders: true,
      showColumnHeaders: true,
      bandedRows: true,
      bandedColumns: false,
    });

    let model = session.pivotTables.getFieldListReadModel()!;
    expect(model.style).toMatchObject({
      styleId: "lightGreen",
      presets: [
        { styleId: "none" },
        { styleId: "lightGreen" },
        { styleId: "mediumGreen" },
      ],
      options: [
        { id: "showRowHeaders", checked: true },
        { id: "showColumnHeaders", checked: true },
        { id: "bandedRows", checked: true },
        { id: "bandedColumns", checked: false },
      ],
    });
    expect(
      session.grid.getCellReadModel(0, 1).pivotTableStyle,
    ).toMatchObject({
      styleId: "lightGreen",
      role: "measureHeader",
      bodyRowIndex: -1,
      dataColumnIndex: 0,
    });
    expect(
      session.grid.getCellReadModel(1, 1).pivotTableStyle,
    ).toMatchObject({
      styleId: "lightGreen",
      role: "value",
      bodyRowIndex: 0,
      dataColumnIndex: 0,
      bandedRows: true,
      bandedColumns: false,
    });

    const mediumGreen = model.style.presets.find(
      (preset) => preset.styleId === "mediumGreen",
    )!.command;
    expect(session.pivotTables.dispatchCommand(mediumGreen)).toEqual({
      ok: true,
      changed: true,
      pivotTableId: created.pivotTable.id,
    });

    model = session.pivotTables.getFieldListReadModel()!;
    const bandedColumns = model.style.options.find(
      (option) => option.id === "bandedColumns",
    )!.command;
    expect(session.pivotTables.dispatchCommand(bandedColumns)).toEqual({
      ok: true,
      changed: true,
      pivotTableId: created.pivotTable.id,
    });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.style,
    ).toMatchObject({
      styleId: "mediumGreen",
      bandedRows: true,
      bandedColumns: true,
    });

    session.undo();
    model = session.pivotTables.getFieldListReadModel()!;
    expect(model.style.styleId).toBe("mediumGreen");
    expect(model.style.options.find(
      (option) => option.id === "bandedColumns",
    )?.checked).toBe(false);
    session.redo();
    model = session.pivotTables.getFieldListReadModel()!;
    expect(model.style.styleId).toBe("mediumGreen");
    expect(model.style.options.find(
      (option) => option.id === "bandedColumns",
    )?.checked).toBe(true);

    expect(session.pivotTables.dispatchCommand({
      kind: "setPivotTableStyle",
      pivotTableId: created.pivotTable.id,
      styleId: "neon",
    })).toEqual({ ok: false, code: "invalidCommand" });
  });

  it("copies generated PivotTable results as displayed frozen values", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    const pivotTable = engine.getPivotTable(created.pivotTable.id)!;
    const formatted = engine.updatePivotTableDefinition(pivotTable.id, {
      ...pivotTable.definition,
      measures: pivotTable.definition.measures.map((measure, index) => (
        index === 1
          ? { ...measure, displayFormat: "0.00" }
          : measure
      )),
    });
    expect(formatted.ok).toBe(true);

    engine.setCellInput(created.pivotTable.sheetId, 1, 4, "Note");
    session.selection.setRange({ row: 1, col: 2 }, { row: 1, col: 4 });
    expect(session.clipboard.copySelectionAsTSV()).toBe("20.00\t\tNote");
    session.clipboard.copy();
    expect(session.clipboard.getPayload()?.clipboard.cells).toMatchObject({
      "0,0": {
        input: "20",
        materializedValue: expect.any(Object),
      },
      "0,1": null,
      "0,2": {
        input: "Note",
      },
    });

    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 2 });
    expect(session.clipboard.copySelectionAsTSV()).toBe([
      "Region\tSum of Units\tSum of Sales",
      "East\t2\t20.00",
      "West\t3\t30.00",
      "Grand Total\t5\t50.00",
    ].join("\n"));
    session.clipboard.copy();

    const payload = session.clipboard.getPayload();
    expect(payload?.clipboard.cells["0,0"]).toMatchObject({
      input: "Region",
      materializedValue: {
        value: "Region",
        source: { kind: "text" },
      },
    });
    expect(payload?.clipboard.cells["1,2"]).toMatchObject({
      input: "20",
      format: { displayFormat: "0.00" },
      materializedValue: {
        source: {
          kind: "number",
          fractionDigits: 0,
          isPercent: false,
        },
      },
    });

    session.selection.setActiveCell({ row: 6, col: 5 });
    session.clipboard.paste();
    expect(engine.getPivotGeneratedCell(
      created.pivotTable.sheetId,
      6,
      5,
    )).toBeNull();
    expect(engine.getCellData(created.pivotTable.sheetId, 6, 5)).toMatchObject({
      input: "Region",
      value: "Region",
      source: { kind: "text" },
    });
    expect(engine.getCellData(created.pivotTable.sheetId, 7, 7)).toMatchObject({
      input: "20",
      format: { displayFormat: "0.00" },
      source: {
        kind: "number",
        fractionDigits: 0,
        isPercent: false,
      },
    });
    expect(cellValue(engine, created.pivotTable.sheetId, 7, 7)).toBe(20);
    expect(cellValue(engine, created.pivotTable.sheetId, 9, 7)).toBe(50);

    engine.setCellInput(sourceSheetId, 1, 2, "25");
    expect(engine.refreshPivotTable(created.pivotTable.id).ok).toBe(true);
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 2)).toBe(25);
    expect(cellValue(engine, created.pivotTable.sheetId, 7, 7)).toBe(20);

    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 2 });
    session.clipboard.cut();
    expect(session.clipboard.getOverlayModel()).toEqual({
      hasClipboard: true,
      mode: "copy",
      visible: true,
    });
    expect(cellValue(engine, created.pivotTable.sheetId, 0, 0)).toBe("Region");
  });

  it("switches report layouts through durable undoable PivotTable commands", () => {
    [
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["West", "Miami", "30"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sourceSheetId, rowIndex, colIndex, value);
      });
    });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let model = session.pivotTables.getFieldListReadModel()!;
    expect(model.reportLayout).toMatchObject({
      layout: "tabular",
      options: [
        { layout: "compact" },
        { layout: "outline" },
        { layout: "tabular" },
      ],
    });
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout)
      .toMatchObject({ width: 3, height: 4 });

    const compact = model.reportLayout.options.find(
      (option) => option.layout === "compact",
    )!.command;
    expect(session.pivotTables.dispatchCommand(compact)).toEqual({
      ok: true,
      changed: true,
      pivotTableId: created.pivotTable.id,
    });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.reportLayout)
      .toBe("compact");
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout)
      .toMatchObject({ width: 2, height: 6 });
    expect(cellValue(engine, created.pivotTable.sheetId, 0, 0))
      .toBe("Row Labels");
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 0)).toBe("East");
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 1)).toBeNull();
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 0)).toBe("Boston");
    expect(engine.getCellData(created.pivotTable.sheetId, 2, 0)?.format?.indent)
      .toBe(3);
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 1)).toBe(20);

    model = session.pivotTables.getFieldListReadModel()!;
    expect(model.reportLayout.layout).toBe("compact");
    expect(session.pivotTables.dispatchCommand(compact)).toEqual({
      ok: true,
      changed: false,
      pivotTableId: created.pivotTable.id,
    });

    session.undo();
    expect(session.pivotTables.getFieldListReadModel()?.reportLayout.layout)
      .toBe("tabular");
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout)
      .toMatchObject({ width: 3, height: 4 });
    session.redo();
    expect(session.pivotTables.getFieldListReadModel()?.reportLayout.layout)
      .toBe("compact");

    model = session.pivotTables.getFieldListReadModel()!;
    expect(session.pivotTables.dispatchCommand(
      model.reportLayout.options.find(
        (option) => option.layout === "outline",
      )!.command,
    )).toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout)
      .toMatchObject({ width: 3, height: 6 });
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 0)).toBe("East");
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 0)).toBeNull();
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 1)).toBe("Boston");
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 2)).toBe(20);

    expect(session.pivotTables.dispatchCommand({
      kind: "setPivotTableReportLayout",
      pivotTableId: created.pivotTable.id,
      layout: "stacked",
    })).toEqual({ ok: false, code: "invalidCommand" });
  });

  it("controls repeated tabular item labels through durable undoable commands", () => {
    [
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["East", "Cambridge", "10"],
      ["West", "Miami", "30"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sourceSheetId, rowIndex, colIndex, value);
      });
    });
    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let model = session.pivotTables.getFieldListReadModel()!;
    expect(model.itemLabels).toMatchObject({
      repeat: true,
      isEffective: true,
      options: [{ repeat: true }, { repeat: false }],
    });
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 0)).toBe("East");
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 0)).toBe("East");
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 1))
      .toBe("Cambridge");

    const doNotRepeat = model.itemLabels.options.find(
      (option) => !option.repeat,
    )!.command;
    expect(session.pivotTables.dispatchCommand(doNotRepeat)).toEqual({
      ok: true,
      changed: true,
      pivotTableId: created.pivotTable.id,
    });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.repeatItemLabels,
    ).toBe(false);
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 0)).toBeNull();
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 1))
      .toBe("Cambridge");
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 2)).toBe(10);
    const layout = engine
      .getPivotTableResultState(created.pivotTable.id)?.layout;
    expect(
      layout?.cells.find((cell) => (
          cell.offset.row === 2
          && cell.offset.col === 2
        ))?.coordinates?.row.map((member) => member.value),
    ).toEqual(["East", "Cambridge"]);

    expect(session.pivotTables.dispatchCommand(doNotRepeat)).toEqual({
      ok: true,
      changed: false,
      pivotTableId: created.pivotTable.id,
    });
    session.undo();
    expect(session.pivotTables.getFieldListReadModel()?.itemLabels.repeat)
      .toBe(true);
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 0)).toBe("East");
    session.redo();
    expect(session.pivotTables.getFieldListReadModel()?.itemLabels.repeat)
      .toBe(false);
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 0)).toBeNull();

    model = session.pivotTables.getFieldListReadModel()!;
    expect(session.pivotTables.dispatchCommand(
      model.reportLayout.options.find(
        (option) => option.layout === "compact",
      )!.command,
    )).toMatchObject({ ok: true, changed: true });
    expect(session.pivotTables.getFieldListReadModel()?.itemLabels)
      .toMatchObject({ repeat: false, isEffective: false });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.repeatItemLabels,
    ).toBe(false);

    expect(session.pivotTables.dispatchCommand({
      kind: "setPivotTableRepeatItemLabels",
      pivotTableId: created.pivotTable.id,
      repeat: "sometimes",
    })).toEqual({ ok: false, code: "invalidCommand" });
  });

  it("collapses row hierarchy members through stable grid commands", () => {
    [
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["East", "Cambridge", "10"],
      ["West", "Miami", "30"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sourceSheetId, rowIndex, colIndex, value);
      });
    });
    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    const expandedResult = engine.getPivotTableResultState(
      created.pivotTable.id,
    );
    const eastId = expandedResult?.result?.rowTree[0]?.id;
    expect(eastId).toBeTruthy();
    expect(expandedResult?.layout).toMatchObject({ width: 3, height: 5 });
    const eastExpansion = session.pivotTables
      .getGridOverlayReadModel()
      ?.cells.find((cell) => cell.memberExpansion?.label === "East")
      ?.memberExpansion;
    expect(eastExpansion).toMatchObject({
      axis: "row",
      isExpanded: true,
      command: {
        kind: "setPivotTableRowMemberExpanded",
        memberId: eastId,
        expanded: false,
      },
    });
    if (!eastExpansion) throw new Error("Expected East expansion command");

    expect(session.pivotTables.dispatchCommand(eastExpansion.command))
      .toEqual({
        ok: true,
        changed: true,
        pivotTableId: created.pivotTable.id,
      });
    expect(
      engine.getPivotTable(created.pivotTable.id)
        ?.definition.collapsedRowMemberIds,
    ).toEqual([eastId]);
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout)
      .toMatchObject({ width: 3, height: 4 });
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 0)).toBe("East");
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 1)).toBeNull();
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 2)).toBe(30);
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 0)).toBe("West");

    const collapsedExpansion = session.pivotTables
      .getGridOverlayReadModel()
      ?.cells.find((cell) => cell.memberId === eastId)
      ?.memberExpansion;
    expect(collapsedExpansion).toMatchObject({
      axis: "row",
      isExpanded: false,
      command: {
        kind: "setPivotTableRowMemberExpanded",
        memberId: eastId,
        expanded: true,
      },
    });
    expect(session.pivotTables.dispatchCommand(eastExpansion.command))
      .toEqual({
        ok: true,
        changed: false,
        pivotTableId: created.pivotTable.id,
      });

    session.undo();
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout)
      .toMatchObject({ width: 3, height: 5 });
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 1))
      .toBe("Cambridge");
    session.redo();
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout)
      .toMatchObject({ width: 3, height: 4 });

    engine.setCellInput(sourceSheetId, 1, 2, "25");
    expect(session.pivotTables.dispatchCommand({
      kind: "refreshPivotTable",
      pivotTableId: created.pivotTable.id,
    })).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTableResultState(created.pivotTable.id)
        ?.result?.rowTree[0]?.id,
    ).toBe(eastId);
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 2)).toBe(35);
    expect(
      engine.getPivotTable(created.pivotTable.id)
        ?.definition.collapsedRowMemberIds,
    ).toEqual([eastId]);

    const expandCommand = session.pivotTables
      .getGridOverlayReadModel()
      ?.cells.find((cell) => cell.memberId === eastId)
      ?.memberExpansion?.command;
    if (!expandCommand) throw new Error("Expected East expand command");
    engine.setCellInput(created.pivotTable.sheetId, 4, 0, "Blocker");
    expect(session.pivotTables.dispatchCommand(expandCommand))
      .toMatchObject({ ok: false, code: "updateFailed" });
    expect(
      engine.getPivotTable(created.pivotTable.id)
        ?.definition.collapsedRowMemberIds,
    ).toEqual([eastId]);
    engine.setCellInput(created.pivotTable.sheetId, 4, 0, "");
    expect(session.pivotTables.dispatchCommand(expandCommand))
      .toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout)
      .toMatchObject({ width: 3, height: 5 });

    expect(session.pivotTables.dispatchCommand({
      kind: "setPivotTableRowMemberExpanded",
      pivotTableId: created.pivotTable.id,
      memberId: "missing-member",
      expanded: false,
    })).toEqual({ ok: false, code: "missingMember" });
  });

  it("collapses column hierarchy members through stable grid commands", () => {
    [
      ["Region", "Year", "Quarter", "Sales"],
      ["East", "FY25", "Q1", "20"],
      ["East", "FY25", "Q2", "10"],
      ["West", "FY25", "Q1", "5"],
      ["West", "FY26", "Q1", "7"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sourceSheetId, rowIndex, colIndex, value);
      });
    });
    session.selection.setRange({ row: 0, col: 0 }, { row: 4, col: 3 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let fieldList = session.pivotTables.getFieldListReadModel()!;
    const yearMove = fieldList.areas.rows
      .find((item) => item.fieldId === "pivot-source-1:field:2")!
      .moveCommands.find((option) => option.area === "columns")!.command;
    expect(session.pivotTables.dispatchFieldCommand(yearMove))
      .toMatchObject({ ok: true, changed: true });
    fieldList = session.pivotTables.getFieldListReadModel()!;
    const quarterMove = fieldList.areas.rows
      .find((item) => item.fieldId === "pivot-source-1:field:3")!
      .moveCommands.find((option) => option.area === "columns")!.command;
    expect(session.pivotTables.dispatchFieldCommand(quarterMove))
      .toMatchObject({ ok: true, changed: true });

    const expandedResult = engine.getPivotTableResultState(
      created.pivotTable.id,
    );
    const fy25Id = expandedResult?.result?.columnTree[0]?.id;
    expect(fy25Id).toBeTruthy();
    expect(expandedResult?.layout).toMatchObject({ width: 5, height: 6 });
    const fy25Expansion = session.pivotTables
      .getGridOverlayReadModel()
      ?.cells.find((cell) => (
        cell.memberExpansion?.axis === "column"
        && cell.memberExpansion.label === "FY25"
      ))
      ?.memberExpansion;
    expect(fy25Expansion).toMatchObject({
      axis: "column",
      isExpanded: true,
      command: {
        kind: "setPivotTableColumnMemberExpanded",
        memberId: fy25Id,
        expanded: false,
      },
    });
    if (!fy25Expansion) throw new Error("Expected FY25 expansion command");

    expect(session.pivotTables.dispatchCommand(fy25Expansion.command))
      .toEqual({
        ok: true,
        changed: true,
        pivotTableId: created.pivotTable.id,
      });
    expect(
      engine.getPivotTable(created.pivotTable.id)
        ?.definition.collapsedColumnMemberIds,
    ).toEqual([fy25Id]);
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout)
      .toMatchObject({ width: 4, height: 6 });
    expect(cellValue(engine, created.pivotTable.sheetId, 0, 1)).toBe("FY25");
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 1)).toBeNull();
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 0)).toBe("East");
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 1)).toBe(30);

    const collapsedExpansion = session.pivotTables
      .getGridOverlayReadModel()
      ?.cells.find((cell) => cell.memberId === fy25Id)
      ?.memberExpansion;
    expect(collapsedExpansion).toMatchObject({
      axis: "column",
      isExpanded: false,
      command: {
        kind: "setPivotTableColumnMemberExpanded",
        memberId: fy25Id,
        expanded: true,
      },
    });
    expect(session.pivotTables.dispatchCommand(fy25Expansion.command))
      .toEqual({
        ok: true,
        changed: false,
        pivotTableId: created.pivotTable.id,
      });

    session.undo();
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout)
      .toMatchObject({ width: 5, height: 6 });
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 1)).toBe("Q1");
    session.redo();
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout)
      .toMatchObject({ width: 4, height: 6 });

    engine.setCellInput(sourceSheetId, 1, 3, "25");
    expect(session.pivotTables.dispatchCommand({
      kind: "refreshPivotTable",
      pivotTableId: created.pivotTable.id,
    })).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTableResultState(created.pivotTable.id)
        ?.result?.columnTree[0]?.id,
    ).toBe(fy25Id);
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 1)).toBe(35);
    expect(
      engine.getPivotTable(created.pivotTable.id)
        ?.definition.collapsedColumnMemberIds,
    ).toEqual([fy25Id]);

    const expandCommand = session.pivotTables
      .getGridOverlayReadModel()
      ?.cells.find((cell) => cell.memberId === fy25Id)
      ?.memberExpansion?.command;
    if (!expandCommand) throw new Error("Expected FY25 expand command");
    engine.setCellInput(created.pivotTable.sheetId, 0, 4, "Blocker");
    expect(session.pivotTables.dispatchCommand(expandCommand))
      .toMatchObject({ ok: false, code: "updateFailed" });
    expect(
      engine.getPivotTable(created.pivotTable.id)
        ?.definition.collapsedColumnMemberIds,
    ).toEqual([fy25Id]);
    engine.setCellInput(created.pivotTable.sheetId, 0, 4, "");
    expect(session.pivotTables.dispatchCommand(expandCommand))
      .toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout)
      .toMatchObject({ width: 5, height: 6 });

    expect(session.pivotTables.dispatchCommand({
      kind: "setPivotTableColumnMemberExpanded",
      pivotTableId: created.pivotTable.id,
      memberId: "missing-member",
      expanded: false,
    })).toEqual({ ok: false, code: "missingMember" });
    expect(session.pivotTables.dispatchCommand({
      kind: "setPivotTableRowMemberExpanded",
      pivotTableId: created.pivotTable.id,
      memberId: fy25Id,
      expanded: false,
    })).toEqual({ ok: false, code: "missingMember" });
  });

  it("controls automatic field subtotals through durable undoable commands", () => {
    [
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["West", "Miami", "30"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sourceSheetId, rowIndex, colIndex, value);
      });
    });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let model = session.pivotTables.getFieldListReadModel()!;
    const region = model.areas.rows[0]!;
    expect(region.subtotal).toMatchObject({
      mode: "none",
      options: [{ mode: "none" }, { mode: "automatic" }],
    });
    expect(model.areas.rows[1]?.subtotal?.mode).toBe("none");
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 0))
      .toBe("Grand Total");

    const automatic = region.subtotal!.options.find(
      (option) => option.mode === "automatic",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(automatic)).toMatchObject({
      ok: true,
      changed: true,
    });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.subtotals)
      .toEqual([{
        fieldId: "pivot-source-1:field:1",
        mode: "automatic",
      }]);
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout)
      .toMatchObject({ width: 3, height: 6 });
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 0))
      .toBe("East Total");
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 2)).toBe(20);
    expect(cellValue(engine, created.pivotTable.sheetId, 4, 0))
      .toBe("West Total");
    expect(cellValue(engine, created.pivotTable.sheetId, 4, 2)).toBe(30);

    model = session.pivotTables.getFieldListReadModel()!;
    expect(model.areas.rows[0]?.subtotal?.mode).toBe("automatic");
    expect(session.pivotTables.dispatchFieldCommand(
      model.areas.rows[0]!.subtotal!.options.find(
        (option) => option.mode === "automatic",
      )!.command,
    )).toMatchObject({ ok: true, changed: false });

    session.undo();
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.subtotals)
      .toEqual([]);
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 0)).toBe("West");
    session.redo();
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 0))
      .toBe("East Total");

    const moved = session.pivotTables.dispatchFieldCommand({
      kind: "movePivotTableField",
      pivotTableId: created.pivotTable.id,
      itemId: "pivot-source-1:field:1",
      fromArea: "rows",
      toArea: "filters",
    });
    expect(moved).toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.subtotals)
      .toEqual([]);

    expect(session.pivotTables.dispatchFieldCommand({
      kind: "setPivotTableFieldSubtotal",
      pivotTableId: created.pivotTable.id,
      fieldId: "pivot-source-1:field:1",
      mode: "automatic",
    })).toEqual({ ok: false, code: "invalidSubtotal" });
    expect(session.pivotTables.dispatchFieldCommand({
      kind: "setPivotTableFieldSubtotal",
      pivotTableId: created.pivotTable.id,
      fieldId: "pivot-source-1:field:2",
      mode: "sometimes",
    })).toEqual({ ok: false, code: "invalidCommand" });
  });

  it("shows filtered-out source items as durable blank axis members", () => {
    [
      ["Region", "Channel", "Sales"],
      ["East", "Online", "10"],
      ["West", "Retail", "20"],
      ["North", "Online", "30"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sourceSheetId, rowIndex, colIndex, value);
      });
    });
    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    const regionFieldId = "pivot-source-1:field:1";
    const channelFieldId = "pivot-source-1:field:2";
    expect(engine.updatePivotTableDefinition(created.pivotTable.id, {
      ...created.pivotTable.definition,
      rowFieldIds: [regionFieldId],
      filters: [{
        id: `${created.pivotTable.id}:filter:1`,
        kind: "items",
        fieldId: channelFieldId,
        mode: "include",
        items: ["Online"],
      }],
    })).toMatchObject({ ok: true });

    let model = session.pivotTables.getFieldListReadModel()!;
    const region = model.areas.rows[0]!;
    expect(region.showItemsWithNoData).toMatchObject({
      checked: false,
      command: {
        kind: "setPivotTableFieldShowItemsWithNoData",
        pivotTableId: created.pivotTable.id,
        fieldId: regionFieldId,
        value: true,
      },
    });
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 0)).toBe("East");
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 0)).toBe("North");
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 0))
      .toBe("Grand Total");

    expect(session.pivotTables.dispatchFieldCommand(
      region.showItemsWithNoData!.command,
    )).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTable(created.pivotTable.id)
        ?.definition.showItemsWithNoDataFieldIds,
    ).toEqual([regionFieldId]);
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 0)).toBe("East");
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 1)).toBe(10);
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 0)).toBe("West");
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 1)).toBeNull();
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 0)).toBe("North");
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 1)).toBe(30);
    expect(cellValue(engine, created.pivotTable.sheetId, 4, 0))
      .toBe("Grand Total");
    expect(cellValue(engine, created.pivotTable.sheetId, 4, 1)).toBe(40);

    expect(session.pivotTables.dispatchFieldCommand(
      region.showItemsWithNoData!.command,
    )).toMatchObject({ ok: true, changed: false });

    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)
        ?.definition.showItemsWithNoDataFieldIds,
    ).toEqual([]);
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 0)).toBe("North");
    session.redo();
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 0)).toBe("West");

    model = session.pivotTables.getFieldListReadModel()!;
    expect(model.areas.rows[0]?.showItemsWithNoData?.checked).toBe(true);
    expect(session.pivotTables.dispatchFieldCommand({
      kind: "movePivotTableField",
      pivotTableId: created.pivotTable.id,
      itemId: regionFieldId,
      fromArea: "rows",
      toArea: "filters",
    })).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTable(created.pivotTable.id)
        ?.definition.showItemsWithNoDataFieldIds,
    ).toEqual([]);
    expect(session.pivotTables.dispatchFieldCommand({
      kind: "setPivotTableFieldShowItemsWithNoData",
      pivotTableId: created.pivotTable.id,
      fieldId: regionFieldId,
      value: true,
    })).toEqual({ ok: false, code: "invalidShowItemsWithNoData" });
  });

  it("uses the containing table as the durable source", () => {
    const table = engine.createTableFromRange(sourceSheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 2 },
    }, { hasHeaders: true });
    expect(table).not.toBeNull();

    expect(session.pivotTables.getInsertReadModel()).toMatchObject({
      canCreate: true,
      source: {
        kind: "table",
        label: table!.name,
      },
      fields: [
        { id: table!.columns[0]!.id, name: "Region" },
        { id: table!.columns[1]!.id, name: "Units" },
        { id: table!.columns[2]!.id, name: "Sales" },
      ],
    });

    const result = createAutomaticPivot(session);
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.source).toEqual({
      id: "pivot-source-1",
      kind: "table",
      refreshPolicy: "manual",
      revision: 1,
      tableId: table!.id,
    });
    const model = session.pivotTables.getFieldListReadModel()!;
    expect(model.changeSourceCommand).toEqual({
      kind: "changePivotTableSource",
      pivotTableId: result.pivotTable.id,
      source: {
        kind: "range",
        sheetId: sourceSheetId,
        range: "A1:C3",
      },
    });
    expect(
      session.pivotTables.dispatchCommand(model.changeSourceCommand),
    ).toEqual({
      ok: true,
      changed: false,
      pivotTableId: result.pivotTable.id,
    });
    expect(engine.getPivotSource(result.source.id)).toEqual(result.source);
    expect(session.getState().undoStack).toHaveLength(1);
  });

  it("records creation as one undoable document change", () => {
    const result = createAutomaticPivot(session);
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const destinationSheetId = result.pivotTable.sheetId;

    expect(session.getState().undoStack).toHaveLength(1);
    session.undo();
    expect(engine.getPivotTables()).toEqual({});
    expect(engine.getPivotSources()).toEqual({});
    expect(engine.getState().sheetOrder).toEqual([sourceSheetId]);

    session.redo();
    expect(engine.getPivotTable(result.pivotTable.id)).toMatchObject({
      sheetId: destinationSheetId,
      sourceId: result.source.id,
    });
    expect(engine.getPivotSource(result.source.id)).toEqual(result.source);
    expect(engine.getState().sheetOrder).toContain(destinationSheetId);
  });

  it("creates on an existing sheet and preserves that sheet across undo and redo", () => {
    const result = session.pivotTables.dispatchCreateCommand({
      kind: "createPivotTableFromSelection",
      initialFieldPlacement: "automatic",
      destination: {
        kind: "existingSheet",
        sheetId: sourceSheetId,
        anchor: "$E$1",
      },
    });

    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(engine.getState().sheetOrder).toEqual([sourceSheetId]);
    expect(result.pivotTable).toMatchObject({
      sheetId: sourceSheetId,
      anchor: { row: 0, col: 4 },
    });
    expect(session.getState()).toMatchObject({
      activeSheetId: sourceSheetId,
      selection: {
        activeCell: { row: 0, col: 4 },
      },
    });
    expect(cellValue(engine, sourceSheetId, 0, 4)).toBe("Region");
    expect(cellValue(engine, sourceSheetId, 1, 6)).toBe(20);
    expect(session.getState().undoStack).toHaveLength(1);

    session.undo();
    expect(engine.getPivotTable(result.pivotTable.id)).toBeUndefined();
    expect(engine.getPivotSources()).toEqual({});
    expect(engine.getState().sheetOrder).toEqual([sourceSheetId]);
    expect(cellValue(engine, sourceSheetId, 0, 0)).toBe("Region");
    expect(engine.getCellData(sourceSheetId, 0, 4)).toBeUndefined();

    session.redo();
    expect(engine.getPivotTable(result.pivotTable.id)).toMatchObject({
      sheetId: sourceSheetId,
      anchor: { row: 0, col: 4 },
    });
    expect(cellValue(engine, sourceSheetId, 1, 6)).toBe(20);
  });

  it("rejects invalid and colliding existing-sheet creation without history", () => {
    expect(session.pivotTables.dispatchCreateCommand({
      kind: "createPivotTableFromSelection",
      destination: {
        kind: "existingSheet",
        sheetId: sourceSheetId,
        anchor: "A0",
      },
    })).toEqual({
      ok: false,
      code: "invalidDestination",
    });
    expect(session.pivotTables.dispatchCreateCommand({
      kind: "createPivotTableFromSelection",
      destination: {
        kind: "existingSheet",
        sheetId: sourceSheetId,
        anchor: "",
      },
    })).toEqual({
      ok: false,
      code: "invalidDestination",
    });
    expect(session.pivotTables.dispatchCreateCommand({
      kind: "createPivotTableFromSelection",
      destination: {
        kind: "existingSheet",
        sheetId: "missing-sheet",
        anchor: "E1",
      },
    })).toEqual({
      ok: false,
      code: "invalidDestination",
    });

    const collision = session.pivotTables.dispatchCreateCommand({
      kind: "createPivotTableFromSelection",
      destination: {
        kind: "existingSheet",
        sheetId: sourceSheetId,
        anchor: "A1",
      },
    });
    expect(collision).toMatchObject({
      ok: false,
      code: "creationFailed",
      error: {
        code: "collision",
        blockingRegion: { kind: "source" },
      },
    });
    expect(engine.getPivotTables()).toEqual({});
    expect(engine.getPivotSources()).toEqual({});
    expect(session.getState().undoStack).toHaveLength(0);
  });

  it("moves a PivotTable with retained results and one undoable command", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const originalSheetId = created.pivotTable.sheetId;
    const model = session.pivotTables.getFieldListReadModel()!;

    expect(model.moveCommand).toEqual({
      kind: "movePivotTable",
      pivotTableId: created.pivotTable.id,
      destination: {
        kind: "existingSheet",
        sheetId: originalSheetId,
        anchor: "A1",
      },
    });
    expect(model.destinationSheets).toEqual([
      { id: sourceSheetId, name: "Sheet1" },
      { id: originalSheetId, name: "Sheet2" },
    ]);

    expect(session.pivotTables.dispatchCommand({
      ...model.moveCommand,
      destination: {
        kind: "existingSheet",
        sheetId: sourceSheetId,
        anchor: "E6",
      },
    })).toEqual({
      ok: true,
      changed: true,
      pivotTableId: created.pivotTable.id,
    });
    expect(engine.getPivotTable(created.pivotTable.id)).toMatchObject({
      sheetId: sourceSheetId,
      anchor: { row: 5, col: 4 },
      resultRevision: 1,
    });
    expect(engine.getCellData(originalSheetId, 0, 0)).toBeUndefined();
    expect(cellValue(engine, sourceSheetId, 5, 4)).toBe("Region");
    expect(cellValue(engine, sourceSheetId, 6, 6)).toBe(20);
    expect(session.getState()).toMatchObject({
      activeSheetId: sourceSheetId,
      selection: {
        activeCell: { row: 5, col: 4 },
      },
    });
    expect(session.getState().undoStack).toHaveLength(2);

    session.undo();
    expect(engine.getPivotTable(created.pivotTable.id)).toMatchObject({
      sheetId: originalSheetId,
      anchor: { row: 0, col: 0 },
      resultRevision: 1,
    });
    expect(cellValue(engine, originalSheetId, 1, 2)).toBe(20);
    expect(engine.getCellData(sourceSheetId, 5, 4)).toBeUndefined();

    session.redo();
    expect(engine.getPivotTable(created.pivotTable.id)).toMatchObject({
      sheetId: sourceSheetId,
      anchor: { row: 5, col: 4 },
    });
    expect(cellValue(engine, sourceSheetId, 6, 6)).toBe(20);
  });

  it("duplicates a PivotTable beside the report with shared source and undo", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const destinationSheetId = created.pivotTable.sheetId;
    const model = session.pivotTables.getFieldListReadModel()!;

    expect(model.duplicateCommand).toEqual({
      kind: "duplicatePivotTable",
      pivotTableId: created.pivotTable.id,
      destination: {
        kind: "existingSheet",
        sheetId: destinationSheetId,
        anchor: "A6",
      },
    });

    engine.setCellInput(sourceSheetId, 1, 2, "25");
    expect(session.pivotTables.dispatchCommand(model.duplicateCommand)).toEqual({
      ok: true,
      changed: true,
      pivotTableId: "pivot-table-2",
    });
    expect(engine.getPivotTable("pivot-table-2")).toMatchObject({
      name: "PivotTable2",
      sourceId: created.source.id,
      sheetId: destinationSheetId,
      anchor: { row: 5, col: 0 },
      resultRevision: 1,
    });
    expect(Object.keys(engine.getPivotSources())).toEqual([created.source.id]);
    expect(cellValue(engine, destinationSheetId, 6, 2)).toBe(20);
    expect(session.getState()).toMatchObject({
      activeSheetId: destinationSheetId,
      selection: {
        activeCell: { row: 5, col: 0 },
      },
    });
    expect(session.pivotTables.getFieldListReadModel()?.pivotTableId)
      .toBe("pivot-table-2");
    expect(session.getState().undoStack).toHaveLength(2);

    session.undo();
    expect(engine.getPivotTable("pivot-table-2")).toBeUndefined();
    expect(engine.getPivotTable(created.pivotTable.id)).toBeDefined();
    expect(engine.getPivotSource(created.source.id)).toBeDefined();
    expect(engine.getCellData(destinationSheetId, 5, 0)).toBeUndefined();

    session.redo();
    expect(engine.getPivotTable("pivot-table-2")).toMatchObject({
      sourceId: created.source.id,
      anchor: { row: 5, col: 0 },
    });
    expect(cellValue(engine, destinationSheetId, 6, 2)).toBe(25);
  });

  it("keeps duplicate failures out of session history", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const model = session.pivotTables.getFieldListReadModel()!;
    const historyLength = session.getState().undoStack.length;

    expect(session.pivotTables.dispatchCommand({
      ...model.duplicateCommand,
      destination: {
        kind: "existingSheet",
        sheetId: created.pivotTable.sheetId,
        anchor: "A1",
      },
    })).toMatchObject({
      ok: false,
      code: "duplicateFailed",
      error: { code: "collision" },
    });
    expect(session.pivotTables.dispatchCommand({
      ...model.duplicateCommand,
      destination: {
        kind: "existingSheet",
        sheetId: "missing-sheet",
        anchor: "A1",
      },
    })).toEqual({
      ok: false,
      code: "invalidDestination",
    });
    expect(Object.keys(engine.getPivotTables())).toEqual([
      created.pivotTable.id,
    ]);
    expect(session.getState().undoStack).toHaveLength(historyLength);
  });

  it("retains the prior placement when moving fails and skips no-op history", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const originalSheetId = created.pivotTable.sheetId;
    const model = session.pivotTables.getFieldListReadModel()!;
    const historyLength = session.getState().undoStack.length;

    expect(session.pivotTables.dispatchCommand(model.moveCommand)).toEqual({
      ok: true,
      changed: false,
      pivotTableId: created.pivotTable.id,
    });
    expect(session.getState().undoStack).toHaveLength(historyLength);

    engine.setCellInput(sourceSheetId, 5, 4, "blocker");
    const failed = session.pivotTables.dispatchCommand({
      ...model.moveCommand,
      destination: {
        kind: "existingSheet",
        sheetId: sourceSheetId,
        anchor: "E6",
      },
    });
    expect(failed).toMatchObject({
      ok: false,
      code: "moveFailed",
      error: {
        code: "collision",
        blockingRegion: { kind: "cell" },
      },
    });
    expect(engine.getPivotTable(created.pivotTable.id)).toMatchObject({
      sheetId: originalSheetId,
      anchor: { row: 0, col: 0 },
    });
    expect(cellValue(engine, originalSheetId, 1, 2)).toBe(20);
    expect(cellValue(engine, sourceSheetId, 5, 4)).toBe("blocker");
    expect(session.getState().undoStack).toHaveLength(historyLength);

    expect(session.pivotTables.dispatchCommand({
      ...model.moveCommand,
      destination: {
        kind: "existingSheet",
        sheetId: sourceSheetId,
        anchor: "A0",
      },
    })).toEqual({
      ok: false,
      code: "invalidDestination",
    });
    expect(session.getState().undoStack).toHaveLength(historyLength);
  });

  it("changes a range source transactionally while retaining field identity", () => {
    const replacementRows = [
      ["Sales", "Region", "Units"],
      ["40", "East", "4"],
      ["60", "West", "6"],
      ["80", "East", "8"],
    ];
    replacementRows.forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sourceSheetId, rowIndex, colIndex + 4, value);
      });
    });

    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const destinationSheetId = created.pivotTable.sheetId;
    const model = session.pivotTables.getFieldListReadModel()!;
    expect(model.changeSourceCommand).toEqual({
      kind: "changePivotTableSource",
      pivotTableId: created.pivotTable.id,
      source: {
        kind: "range",
        sheetId: sourceSheetId,
        range: "A1:C3",
      },
    });

    expect(session.pivotTables.dispatchCommand({
      ...model.changeSourceCommand,
      source: {
        kind: "range",
        sheetId: sourceSheetId,
        range: "$E$1:$G$4",
      },
    })).toEqual({
      ok: true,
      changed: true,
      pivotTableId: created.pivotTable.id,
    });
    expect(engine.getPivotSource(created.source.id)).toMatchObject({
      kind: "range",
      sheetId: sourceSheetId,
      revision: 2,
      range: {
        start: { row: 0, col: 4 },
        end: { row: 3, col: 6 },
      },
      fieldIds: [
        "pivot-source-1:field:3",
        "pivot-source-1:field:1",
        "pivot-source-1:field:2",
      ],
    });
    expect(engine.getPivotTable(created.pivotTable.id)).toMatchObject({
      resultRevision: 2,
      definition: {
        rowFieldIds: ["pivot-source-1:field:1"],
        measures: [
          { sourceFieldId: "pivot-source-1:field:2" },
          { sourceFieldId: "pivot-source-1:field:3" },
        ],
      },
    });
    expect(cellValue(engine, destinationSheetId, 0, 0)).toBe("Region");
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("East");
    expect(cellValue(engine, destinationSheetId, 1, 1)).toBe(12);
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(120);
    expect(cellValue(engine, destinationSheetId, 3, 1)).toBe(18);
    expect(cellValue(engine, destinationSheetId, 3, 2)).toBe(180);
    expect(session.pivotTables.getFieldListReadModel()?.sourceLabel).toBe(
      "=Sheet1!$E$1:$G$4",
    );
    expect(session.getState().undoStack).toHaveLength(2);

    session.undo();
    expect(engine.getPivotSource(created.source.id)).toMatchObject({
      revision: 1,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 2 },
      },
      fieldIds: [
        "pivot-source-1:field:1",
        "pivot-source-1:field:2",
        "pivot-source-1:field:3",
      ],
    });
    expect(cellValue(engine, destinationSheetId, 1, 1)).toBe(2);
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(20);

    session.redo();
    expect(engine.getPivotSource(created.source.id)).toMatchObject({
      revision: 2,
      range: {
        start: { row: 0, col: 4 },
        end: { row: 3, col: 6 },
      },
    });
    expect(cellValue(engine, destinationSheetId, 1, 1)).toBe(12);
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(120);
  });

  it("preserves automatic refresh when changing a range source", async () => {
    const replacementRows = [
      ["Sales", "Region", "Units"],
      ["40", "East", "4"],
      ["60", "West", "6"],
      ["80", "East", "8"],
    ];
    replacementRows.forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sourceSheetId, rowIndex, colIndex + 4, value);
      });
    });

    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const destinationSheetId = created.pivotTable.sheetId;
    let model = session.pivotTables.getFieldListReadModel()!;
    expect(session.pivotTables.dispatchCommand(
      model.refreshPolicy.setOnSourceChangeCommand,
    )).toMatchObject({ ok: true, changed: true });

    const resolvePivotSource = vi.spyOn(engine, "resolvePivotSource");
    expect(session.pivotTables.dispatchCommand({
      ...model.changeSourceCommand,
      source: {
        kind: "range",
        sheetId: sourceSheetId,
        range: "$E$1:$G$4",
      },
    })).toMatchObject({ ok: true, changed: true });

    expect(resolvePivotSource).toHaveBeenCalledWith(expect.objectContaining({
      id: created.source.id,
      refreshPolicy: "onSourceChange",
      fieldIds: [
        `${created.source.id}:candidate:1`,
        `${created.source.id}:candidate:2`,
        `${created.source.id}:candidate:3`,
      ],
    }));
    expect(engine.getPivotSource(created.source.id)?.refreshPolicy)
      .toBe("onSourceChange");

    engine.setCellInput(sourceSheetId, 1, 4, "50");
    await vi.waitFor(() => {
      expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(130);
    });
    model = session.pivotTables.getFieldListReadModel()!;
    expect(model.refreshPolicy.policy).toBe("onSourceChange");
  });

  it("retains the prior report when a source change is invalid or incompatible", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const destinationSheetId = created.pivotTable.sheetId;
    const model = session.pivotTables.getFieldListReadModel()!;
    const historyLength = session.getState().undoStack.length;

    for (const source of [
      { kind: "range" as const, sheetId: "missing-sheet", range: "A1:C3" },
      { kind: "range" as const, sheetId: sourceSheetId, range: "" },
      { kind: "range" as const, sheetId: sourceSheetId, range: "A0:C3" },
    ]) {
      expect(session.pivotTables.dispatchCommand({
        ...model.changeSourceCommand,
        source,
      })).toEqual({
        ok: false,
        code: "invalidSource",
      });
    }

    engine.setCellInput(sourceSheetId, 0, 4, "Region");
    engine.setCellInput(sourceSheetId, 0, 5, "Units");
    expect(session.pivotTables.dispatchCommand({
      ...model.changeSourceCommand,
      source: {
        kind: "range",
        sheetId: sourceSheetId,
        range: "E1:F1",
      },
    })).toEqual({
      ok: false,
      code: "invalidSource",
    });
    engine.setCellInput(sourceSheetId, 1, 4, "East");
    engine.setCellInput(sourceSheetId, 1, 5, "9");
    engine.setCellInput(sourceSheetId, 2, 4, "West");
    engine.setCellInput(sourceSheetId, 2, 5, "10");

    expect(session.pivotTables.dispatchCommand({
      ...model.changeSourceCommand,
      source: {
        kind: "range",
        sheetId: sourceSheetId,
        range: "E1:F3",
      },
    })).toMatchObject({
      ok: false,
      code: "changeSourceFailed",
      error: {
        code: "computation",
        detailCode: "unknownField",
      },
    });
    expect(engine.getPivotSource(created.source.id)).toEqual(created.source);
    expect(engine.getPivotTable(created.pivotTable.id)).toMatchObject({
      resultRevision: 1,
    });
    expect(cellValue(engine, destinationSheetId, 1, 1)).toBe(2);
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(20);
    expect(session.getState().undoStack).toHaveLength(historyLength);

    expect(
      session.pivotTables.dispatchCommand(model.changeSourceCommand),
    ).toEqual({
      ok: true,
      changed: false,
      pivotTableId: created.pivotTable.id,
    });
    expect(session.getState().undoStack).toHaveLength(historyLength);
  });

  it("refreshes retained results and deletes PivotTables through contextual commands", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const destinationSheetId = created.pivotTable.sheetId;

    let model = session.pivotTables.getFieldListReadModel()!;
    expect(model.refreshCommand).toEqual({
      kind: "refreshPivotTable",
      pivotTableId: created.pivotTable.id,
    });
    expect(model.deleteCommand).toEqual({
      kind: "deletePivotTable",
      pivotTableId: created.pivotTable.id,
    });

    engine.setCellInput(sourceSheetId, 1, 2, "25");
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(20);
    const historyLengthBeforeRefresh = session.getState().undoStack.length;
    expect(session.pivotTables.dispatchCommand(model.refreshCommand)).toEqual({
      ok: true,
      changed: true,
      pivotTableId: created.pivotTable.id,
    });
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(25);
    expect(engine.getPivotTable(created.pivotTable.id)).toMatchObject({
      resultRevision: 2,
    });
    expect(engine.getPivotSource(created.source.id)).toMatchObject({
      revision: 2,
    });
    expect(session.getState().undoStack).toHaveLength(historyLengthBeforeRefresh);

    expect(session.pivotTables.dispatchCommand({ kind: "nope" })).toEqual({
      ok: false,
      code: "invalidCommand",
    });

    model = session.pivotTables.getFieldListReadModel()!;
    expect(session.pivotTables.dispatchCommand(model.deleteCommand)).toEqual({
      ok: true,
      changed: true,
      pivotTableId: created.pivotTable.id,
    });
    expect(engine.getPivotTable(created.pivotTable.id)).toBeUndefined();
    expect(engine.getPivotSource(created.source.id)).toBeUndefined();
    expect(session.pivotTables.getFieldListReadModel()).toBeNull();

    session.undo();
    expect(engine.getPivotTable(created.pivotTable.id)).toMatchObject({
      resultRevision: 2,
    });
    expect(engine.getPivotSource(created.source.id)).toMatchObject({
      revision: 2,
    });
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(25);
    expect(session.pivotTables.getFieldListReadModel()).not.toBeNull();

    session.redo();
    expect(engine.getPivotTable(created.pivotTable.id)).toBeUndefined();
    expect(engine.getPivotSource(created.source.id)).toBeUndefined();
    expect(
      session.pivotTables.dispatchCommand(model.deleteCommand),
    ).toEqual({
      ok: false,
      code: "missingPivotTable",
    });
  });

  it("owns refresh-all and shared-source automatic refresh policy commands", async () => {
    const created = createAutomaticPivot(session);
    if (!created.ok) throw new Error("Expected PivotTable creation");
    const destinationSheetId = created.pivotTable.sheetId;
    let model = session.pivotTables.getFieldListReadModel()!;

    expect(model.refreshAllCommand).toEqual({
      kind: "refreshAllPivotTables",
      pivotTableId: created.pivotTable.id,
    });
    expect(model.refreshPolicy).toEqual({
      policy: "manual",
      setManualCommand: {
        kind: "setPivotSourceRefreshPolicy",
        pivotTableId: created.pivotTable.id,
        policy: "manual",
      },
      setOnSourceChangeCommand: {
        kind: "setPivotSourceRefreshPolicy",
        pivotTableId: created.pivotTable.id,
        policy: "onSourceChange",
      },
    });

    const historyLength = session.getState().undoStack.length;
    expect(await session.pivotTables.dispatchCommandAsync(
      model.refreshPolicy.setOnSourceChangeCommand,
    )).toEqual({
      ok: true,
      changed: true,
      pivotTableId: created.pivotTable.id,
    });
    expect(session.getState().undoStack).toHaveLength(historyLength + 1);
    expect(engine.getPivotSource(created.source.id)?.refreshPolicy)
      .toBe("onSourceChange");
    session.undo();
    expect(engine.getPivotSource(created.source.id)?.refreshPolicy).toBe("manual");
    session.redo();
    expect(engine.getPivotSource(created.source.id)?.refreshPolicy)
      .toBe("onSourceChange");

    engine.setCellInput(sourceSheetId, 1, 2, "25");
    await vi.waitFor(() => {
      expect(engine.getPivotSource(created.source.id)?.revision).toBe(2);
    });
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(25);

    model = session.pivotTables.getFieldListReadModel()!;
    expect(model.refreshPolicy.policy).toBe("onSourceChange");
    expect(await session.pivotTables.dispatchCommandAsync(
      model.refreshPolicy.setManualCommand,
    )).toMatchObject({ ok: true, changed: true });
    engine.setCellInput(sourceSheetId, 1, 2, "27");
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(25);

    model = session.pivotTables.getFieldListReadModel()!;
    const historyBeforeRefreshAll = session.getState().undoStack.length;
    expect(await session.pivotTables.dispatchCommandAsync(
      model.refreshAllCommand,
    )).toEqual({
      ok: true,
      changed: true,
      pivotTableId: created.pivotTable.id,
    });
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(27);
    expect(engine.getPivotSource(created.source.id)?.revision).toBe(3);
    expect(session.getState().undoStack).toHaveLength(historyBeforeRefreshAll);
  });

  it("routes Refresh All through the async batch executor", async () => {
    const deferred = createDeferredPivotExecutor();
    ({ engine, session } = createHarness(20, 10, deferred.executor));
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = createAutomaticPivot(session);
    if (!created.ok) throw new Error("Expected PivotTable creation");
    const beforeRevision = created.pivotTable.resultRevision;

    engine.setCellInput(sourceSheetId, 1, 2, "25");
    const command = session.pivotTables.getFieldListReadModel()!
      .refreshAllCommand;
    const pending = session.pivotTables.dispatchCommandAsync(command);

    expect(deferred.executions).toHaveLength(0);
    expect(engine.getPivotTable(created.pivotTable.id)?.resultRevision)
      .toBe(beforeRevision);
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(1));
    const execution = deferred.executions[0]!;
    execution.resolve(computePivotOutput(execution.input));

    await expect(pending).resolves.toEqual({
      ok: true,
      changed: true,
      pivotTableId: created.pivotTable.id,
    });
    expect(engine.getPivotTable(created.pivotTable.id)?.resultRevision)
      .toBe(beforeRevision + 1);
  });

  it("prepares field commands from the resolved source cache", async () => {
    const deferred = createDeferredPivotExecutor();
    ({ engine, session } = createHarness(20, 10, deferred.executor));
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    const removeSales = session.pivotTables.getFieldListReadModel()!
      .areas.values[1]?.removeCommand;
    if (!removeSales) throw new Error("Expected removable Sales measure.");
    const resolveSource = vi.spyOn(engine, "resolvePivotSource");

    const commandResult =
      session.pivotTables.dispatchFieldCommandAsync(removeSales);

    expect(resolveSource).not.toHaveBeenCalled();
    expect(deferred.executions).toHaveLength(1);
    const execution = deferred.executions[0]!;
    execution.resolve(computePivotOutput(execution.input));
    await expect(commandResult).resolves.toMatchObject({
      ok: true,
      changed: true,
    });
  });

  it("prioritizes a field command over an in-flight automatic refresh", async () => {
    const deferred = createDeferredPivotExecutor();
    ({ engine, session } = createHarness(20, 10, deferred.executor));
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    engine.setPivotSourceRefreshPolicy(
      created.source.id,
      "onSourceChange",
    );
    await Promise.resolve();
    await Promise.resolve();
    expect(deferred.executions).toHaveLength(0);

    engine.setCellInput(sourceSheetId, 1, 2, "25");
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(1));
    const automaticExecution = deferred.executions[0]!;
    const removeSales = session.pivotTables.getFieldListReadModel()!
      .areas.values[1]?.removeCommand;
    if (!removeSales) throw new Error("Expected removable Sales measure.");

    const commandResult =
      session.pivotTables.dispatchFieldCommandAsync(removeSales);
    expect(automaticExecution.canceled).toBe(true);
    expect(deferred.executions).toHaveLength(2);
    const commandExecution = deferred.executions[1]!;

    automaticExecution.resolve(computePivotOutput(automaticExecution.input));
    await Promise.resolve();
    commandExecution.resolve(computePivotOutput(commandExecution.input));

    await expect(commandResult).resolves.toMatchObject({
      ok: true,
      changed: true,
    });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures,
    ).toHaveLength(1);
  });

  it("observes and cancels engine-owned automatic refresh computation", async () => {
    const deferred = createDeferredPivotExecutor();
    ({ engine, session } = createHarness(20, 10, deferred.executor));
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    engine.setPivotSourceRefreshPolicy(
      created.source.id,
      "onSourceChange",
    );
    await Promise.resolve();
    await Promise.resolve();
    expect(deferred.executions).toHaveLength(0);

    engine.setCellInput(sourceSheetId, 1, 2, "25");

    expect(engine.isPivotTableComputing(created.pivotTable.id)).toBe(true);
    expect(session.pivotTables.getFieldListReadModel()?.isComputing).toBe(true);
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(1));
    const automaticExecution = deferred.executions[0]!;

    expect(
      session.pivotTables.cancelComputation(created.pivotTable.id),
    ).toBe(true);
    expect(automaticExecution.canceled).toBe(true);
    automaticExecution.resolve(computePivotOutput(automaticExecution.input));

    await vi.waitFor(() => {
      expect(engine.isPivotTableComputing(created.pivotTable.id)).toBe(false);
      expect(session.pivotTables.getFieldListReadModel()?.isComputing)
        .toBe(false);
    });
    expect(engine.getPivotTable(created.pivotTable.id)?.resultRevision)
      .toBe(created.pivotTable.resultRevision);
  });

  it("commits worker-backed field commands as one atomic history entry", async () => {
    const deferred = createDeferredPivotExecutor();
    ({ engine, session } = createHarness(20, 10, deferred.executor));
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    const model = session.pivotTables.getFieldListReadModel()!;
    const removeSales = model.areas.values[1]?.removeCommand;
    if (!removeSales) throw new Error("Expected removable Sales measure.");
    const historyLength = session.getState().undoStack.length;
    const commandResult =
      session.pivotTables.dispatchFieldCommandAsync(removeSales);

    expect(deferred.executions).toHaveLength(1);
    expect(session.pivotTables.getFieldListReadModel()?.isComputing).toBe(true);
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures,
    ).toHaveLength(2);
    expect(session.getState().undoStack).toHaveLength(historyLength);

    const execution = deferred.executions[0]!;
    execution.resolve(computePivotOutput(execution.input));
    await expect(commandResult).resolves.toMatchObject({
      ok: true,
      changed: true,
    });

    expect(session.pivotTables.getFieldListReadModel()?.isComputing).toBe(false);
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures,
    ).toHaveLength(1);
    expect(session.getState().undoStack).toHaveLength(historyLength + 1);

    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures,
    ).toHaveLength(2);
  });

  it("publishes concurrent PivotTable commands separately at history capacity", async () => {
    const deferred = createDeferredPivotExecutor();
    ({ engine, session } = createHarness(30, 14, deferred.executor));
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const second = engine.createPivotTable({
      sourceId: created.source.id,
      sheetId: created.pivotTable.sheetId,
      anchor: { row: created.pivotTable.anchor.row, col: 6 },
      definition: created.pivotTable.definition,
    });
    expect(second.ok).toBe(true);
    if (!second.ok) return;

    for (let index = 0; index < 50; index += 1) {
      expect(session.pivotTables.dispatchCommand({
        kind: "setPivotTableGrandTotalMode",
        pivotTableId: created.pivotTable.id,
        mode: index % 2 === 0 ? "off" : "rowsOnly",
      })).toMatchObject({ ok: true, changed: true });
    }
    expect(session.getState().undoStack).toHaveLength(50);

    const firstResult = session.pivotTables.dispatchCommandAsync({
      kind: "setPivotTableGrandTotalMode",
      pivotTableId: created.pivotTable.id,
      mode: "off",
    });
    const secondResult = session.pivotTables.dispatchCommandAsync({
      kind: "setPivotTableGrandTotalMode",
      pivotTableId: second.pivotTable.id,
      mode: "off",
    });
    expect(deferred.executions).toHaveLength(2);

    deferred.executions[0]!.resolve(
      computePivotOutput(deferred.executions[0]!.input),
    );
    await expect(firstResult).resolves.toMatchObject({
      ok: true,
      changed: true,
    });
    deferred.executions[1]!.resolve(
      computePivotOutput(deferred.executions[1]!.input),
    );
    await expect(secondResult).resolves.toMatchObject({
      ok: true,
      changed: true,
    });
    expect(session.getState().undoStack).toHaveLength(50);

    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.grandTotalMode,
    ).toBe("off");
    expect(
      engine.getPivotTable(second.pivotTable.id)?.definition.grandTotalMode,
    ).toBe("rowsAndColumns");

    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.grandTotalMode,
    ).toBe("rowsOnly");
  });

  it("rebases in-flight PivotTable history after undoing an unrelated chart", async () => {
    const deferred = createDeferredPivotExecutor();
    ({ engine, session } = createHarness(20, 10, deferred.executor));
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    const chart = session.sheetObjects.createChartObject();
    if (!chart) throw new Error("Expected chart creation to succeed");
    const commandResult = session.pivotTables.dispatchCommandAsync({
      kind: "setPivotTableGrandTotalMode",
      pivotTableId: created.pivotTable.id,
      mode: "off",
    });
    expect(deferred.executions).toHaveLength(1);

    session.undo();
    expect(engine.getSheetObject(chart.id)).toBeUndefined();

    deferred.executions[0]!.resolve(
      computePivotOutput(deferred.executions[0]!.input),
    );
    await expect(commandResult).resolves.toMatchObject({
      ok: true,
      changed: true,
    });
    expect(engine.getSheetObject(chart.id)).toBeUndefined();

    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.grandTotalMode,
    ).toBe("rowsAndColumns");
    expect(engine.getSheetObject(chart.id)).toBeUndefined();

    session.redo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.grandTotalMode,
    ).toBe("off");
    expect(engine.getSheetObject(chart.id)).toBeUndefined();
  });

  it("rebases in-flight PivotTable history after undoing a lightweight cell edit", async () => {
    const deferred = createDeferredPivotExecutor();
    ({ engine, session } = createHarness(20, 10, deferred.executor));
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    session.sheets.setActiveSheet(sourceSheetId);
    session.selection.setActiveCell({ row: 10, col: 9 });
    session.editor.startEditing("temporary");
    session.editor.commitEdit();
    expect(session.getState().undoStack.slice(-1)[0]?.kind).toBe("cell");

    const commandResult = session.pivotTables.dispatchCommandAsync({
      kind: "setPivotTableGrandTotalMode",
      pivotTableId: created.pivotTable.id,
      mode: "off",
    });
    expect(deferred.executions).toHaveLength(1);

    session.undo();
    expect(cellValue(engine, sourceSheetId, 10, 9)).toBeNull();

    deferred.executions[0]!.resolve(
      computePivotOutput(deferred.executions[0]!.input),
    );
    await expect(commandResult).resolves.toMatchObject({
      ok: true,
      changed: true,
    });

    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.grandTotalMode,
    ).toBe("rowsAndColumns");
    expect(cellValue(engine, sourceSheetId, 10, 9)).toBeNull();

    session.redo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.grandTotalMode,
    ).toBe("off");
    expect(cellValue(engine, sourceSheetId, 10, 9)).toBeNull();
  });

  it("rebases in-flight PivotTable history after redoing an unrelated chart", async () => {
    const deferred = createDeferredPivotExecutor();
    ({ engine, session } = createHarness(20, 10, deferred.executor));
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    const chart = session.sheetObjects.createChartObject();
    if (!chart) throw new Error("Expected chart creation to succeed");
    session.undo();
    expect(engine.getSheetObject(chart.id)).toBeUndefined();

    const commandResult = session.pivotTables.dispatchCommandAsync({
      kind: "setPivotTableGrandTotalMode",
      pivotTableId: created.pivotTable.id,
      mode: "off",
    });
    expect(deferred.executions).toHaveLength(1);

    session.redo();
    expect(engine.getSheetObject(chart.id)).toBeDefined();

    deferred.executions[0]!.resolve(
      computePivotOutput(deferred.executions[0]!.input),
    );
    await expect(commandResult).resolves.toMatchObject({
      ok: true,
      changed: true,
    });
    expect(engine.getSheetObject(chart.id)).toBeDefined();

    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.grandTotalMode,
    ).toBe("rowsAndColumns");
    expect(engine.getSheetObject(chart.id)).toBeDefined();

    session.redo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.grandTotalMode,
    ).toBe("off");
    expect(engine.getSheetObject(chart.id)).toBeDefined();
  });

  it("cancels an in-flight field computation without publishing or recording it", async () => {
    const deferred = createDeferredPivotExecutor();
    ({ engine, session } = createHarness(20, 10, deferred.executor));
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    const model = session.pivotTables.getFieldListReadModel()!;
    const removeSales = model.areas.values[1]?.removeCommand;
    if (!removeSales) throw new Error("Expected removable Sales measure.");
    const historyLength = session.getState().undoStack.length;
    const commandResult =
      session.pivotTables.dispatchFieldCommandAsync(removeSales);
    const execution = deferred.executions[0]!;

    expect(
      session.pivotTables.cancelComputation(created.pivotTable.id),
    ).toBe(true);
    expect(execution.canceled).toBe(true);
    execution.resolve(computePivotOutput(execution.input));

    await expect(commandResult).resolves.toMatchObject({
      ok: true,
      changed: false,
    });
    expect(session.pivotTables.getFieldListReadModel()?.isComputing).toBe(false);
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures,
    ).toHaveLength(2);
    expect(session.getState().undoStack).toHaveLength(historyLength);
  });

  it("reports stale worker-backed commands instead of silently accepting them", async () => {
    const deferred = createDeferredPivotExecutor();
    ({ engine, session } = createHarness(20, 10, deferred.executor));
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    const removeSales = session.pivotTables.getFieldListReadModel()!
      .areas.values[1]?.removeCommand;
    if (!removeSales) throw new Error("Expected removable Sales measure.");
    const commandResult =
      session.pivotTables.dispatchFieldCommandAsync(removeSales);
    const execution = deferred.executions[0]!;
    expect(engine.renamePivotTable(created.pivotTable.id, "Externally Renamed"))
      .toBe(true);
    execution.resolve(computePivotOutput(execution.input));

    await expect(commandResult).resolves.toMatchObject({
      ok: false,
      code: "updateFailed",
      error: { code: "staleComputation" },
    });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures,
    ).toHaveLength(2);
    expect(engine.getPivotTable(created.pivotTable.id)?.name)
      .toBe("Externally Renamed");
  });

  it("serializes rapid field commands and rebases each on the prior commit", async () => {
    const deferred = createDeferredPivotExecutor();
    ({ engine, session } = createHarness(20, 10, deferred.executor));
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    const model = session.pivotTables.getFieldListReadModel()!;
    const removeSales = model.areas.values[1]?.removeCommand;
    const averageUnits = model.areas.values[0]?.aggregationCommands?.find(
      (option) => option.aggregation === "average",
    )?.command;
    if (!removeSales || !averageUnits) {
      throw new Error("Expected queued measure commands.");
    }

    const firstResult =
      session.pivotTables.dispatchFieldCommandAsync(removeSales);
    const secondResult =
      session.pivotTables.dispatchFieldCommandAsync(averageUnits);
    expect(deferred.executions).toHaveLength(1);

    const firstExecution = deferred.executions[0]!;
    firstExecution.resolve(computePivotOutput(firstExecution.input));
    await expect(firstResult).resolves.toMatchObject({
      ok: true,
      changed: true,
    });
    await vi.waitFor(() => {
      expect(deferred.executions).toHaveLength(2);
    });

    const secondExecution = deferred.executions[1]!;
    expect(secondExecution.input.definition.measures).toMatchObject([{
      id: "pivot-source-1:measure:1",
      summarizeBy: "average",
    }]);
    secondExecution.resolve(computePivotOutput(secondExecution.input));
    await expect(secondResult).resolves.toMatchObject({
      ok: true,
      changed: true,
    });

    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures,
    ).toMatchObject([{
      id: "pivot-source-1:measure:1",
      summarizeBy: "average",
    }]);
    expect(session.pivotTables.getFieldListReadModel()?.isComputing).toBe(false);
  });

  it("runs every presentation definition command through the queued worker path", async () => {
    const deferred = createDeferredPivotExecutor();
    ({ engine, session } = createHarness(20, 10, deferred.executor));
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    const pivotTableId = created.pivotTable.id;
    const historyLength = session.getState().undoStack.length;
    const commands = [
      {
        kind: "setPivotTableGrandTotalMode",
        pivotTableId,
        mode: "off",
      },
      {
        kind: "setPivotTableReportLayout",
        pivotTableId,
        layout: "compact",
      },
      {
        kind: "setPivotTableRepeatItemLabels",
        pivotTableId,
        repeat: false,
      },
      {
        kind: "setPivotTableStyle",
        pivotTableId,
        styleId: "mediumGreen",
      },
      {
        kind: "setPivotTableStyleOption",
        pivotTableId,
        option: "bandedColumns",
        value: true,
      },
    ] as const;
    const results = commands.map((command) =>
      session.pivotTables.dispatchCommandAsync(command)
    );

    expect(deferred.executions).toHaveLength(1);
    expect(
      engine.getPivotTable(pivotTableId)?.definition.grandTotalMode,
    ).toBe("rowsAndColumns");

    for (let index = 0; index < commands.length; index += 1) {
      const execution = deferred.executions[index]!;
      expect(execution.input.definition).toMatchObject({
        grandTotalMode: "off",
        ...(index >= 1 ? { reportLayout: "compact" } : {}),
        ...(index >= 2 ? { repeatItemLabels: false } : {}),
        ...(index >= 3
          ? { style: { styleId: "mediumGreen" } }
          : {}),
        ...(index >= 4
          ? { style: { styleId: "mediumGreen", bandedColumns: true } }
          : {}),
      });
      execution.resolve(computePivotOutput(execution.input));
      await expect(results[index]).resolves.toMatchObject({
        ok: true,
        changed: true,
      });
      if (index < commands.length - 1) {
        await vi.waitFor(() => {
          expect(deferred.executions).toHaveLength(index + 2);
        });
      }
    }

    expect(engine.getPivotTable(pivotTableId)?.definition).toMatchObject({
      grandTotalMode: "off",
      reportLayout: "compact",
      repeatItemLabels: false,
      style: {
        styleId: "mediumGreen",
        bandedColumns: true,
      },
    });
    expect(session.getState().undoStack)
      .toHaveLength(historyLength + commands.length);

    session.undo();
    expect(
      engine.getPivotTable(pivotTableId)?.definition.style?.bandedColumns,
    ).toBe(false);
  });

  it("collapses hierarchy members through an atomic worker-backed definition update", async () => {
    const deferred = createDeferredPivotExecutor();
    ({ engine, session } = createHarness(20, 10, deferred.executor));
    sourceSheetId = session.getState().activeSheetId;
    [
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["East", "Cambridge", "10"],
      ["West", "Miami", "30"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sourceSheetId, rowIndex, colIndex, value);
      });
    });
    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    const pivotTableId = created.pivotTable.id;
    const eastMemberId = engine
      .getPivotTableResultState(pivotTableId)?.result?.rowTree[0]?.id;
    if (!eastMemberId) throw new Error("Expected nested East row member.");
    const historyLength = session.getState().undoStack.length;
    const result = session.pivotTables.dispatchCommandAsync({
      kind: "setPivotTableRowMemberExpanded",
      pivotTableId,
      memberId: eastMemberId,
      expanded: false,
    });

    const execution = deferred.executions[0]!;
    expect(execution.input.definition.collapsedRowMemberIds)
      .toEqual([eastMemberId]);
    expect(
      engine.getPivotTable(pivotTableId)?.definition.collapsedRowMemberIds,
    ).toEqual([]);

    execution.resolve(computePivotOutput(execution.input));
    await expect(result).resolves.toMatchObject({
      ok: true,
      changed: true,
    });
    expect(
      engine.getPivotTable(pivotTableId)?.definition.collapsedRowMemberIds,
    ).toEqual([eastMemberId]);
    expect(session.getState().undoStack).toHaveLength(historyLength + 1);

    session.undo();
    expect(
      engine.getPivotTable(pivotTableId)?.definition.collapsedRowMemberIds,
    ).toEqual([]);
  });

  it("refreshes every duplicated report through one shared-source command", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const destinationSheetId = created.pivotTable.sheetId;
    const firstModel = session.pivotTables.getFieldListReadModel()!;
    expect(session.pivotTables.dispatchCommand(firstModel.duplicateCommand))
      .toMatchObject({ ok: true, changed: true, pivotTableId: "pivot-table-2" });

    engine.setCellInput(sourceSheetId, 1, 2, "25");
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(20);
    expect(cellValue(engine, destinationSheetId, 6, 2)).toBe(20);
    const historyLength = session.getState().undoStack.length;
    const duplicateModel = session.pivotTables.getFieldListReadModel()!;

    expect(session.pivotTables.dispatchCommand(duplicateModel.refreshCommand))
      .toEqual({
        ok: true,
        changed: true,
        pivotTableId: "pivot-table-2",
      });
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(25);
    expect(cellValue(engine, destinationSheetId, 6, 2)).toBe(25);
    expect(engine.getPivotTable(created.pivotTable.id)?.resultRevision).toBe(2);
    expect(engine.getPivotTable("pivot-table-2")?.resultRevision).toBe(2);
    expect(engine.getPivotSource(created.source.id)?.revision).toBe(2);
    expect(session.getState().undoStack).toHaveLength(historyLength);
  });

  it("retains the previous report when a contextual refresh fails", () => {
    engine.setCellInput(sourceSheetId, 2, 0, "East");
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const destinationSheetId = created.pivotTable.sheetId;

    expect(cellValue(engine, destinationSheetId, 1, 1)).toBe(5);
    engine.setCellInput(destinationSheetId, 3, 0, "blocker");
    engine.setCellInput(sourceSheetId, 2, 0, "West");

    const model = session.pivotTables.getFieldListReadModel()!;
    expect(session.pivotTables.dispatchCommand(model.refreshCommand))
      .toMatchObject({
        ok: false,
        code: "refreshFailed",
        error: { code: "collision" },
      });
    expect(engine.getPivotTable(created.pivotTable.id)).toMatchObject({
      resultRevision: 1,
    });
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("East");
    expect(cellValue(engine, destinationSheetId, 1, 1)).toBe(5);
    expect(cellValue(engine, destinationSheetId, 3, 0)).toBe("blocker");
    expect(session.getState().undoStack).toHaveLength(1);
  });

  it("moves, reorders, removes, and aggregates fields through undoable session commands", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    const initialModel = session.pivotTables.getFieldListReadModel();
    expect(initialModel).not.toBeNull();
    const regionField = initialModel!.fields.find(
      (field) => field.name === "Region",
    )!;
    const salesField = initialModel!.fields.find(
      (field) => field.name === "Sales",
    )!;
    expect(regionField.areas).toEqual(["rows"]);
    expect(salesField.areas).toEqual(["values"]);
    expect(regionField.addCommands.map((option) => option.area)).toEqual([
      "filters",
      "values",
    ]);

    const regionRow = initialModel!.areas.rows[0]!;
    const moveRegionToColumns = regionRow.moveCommands.find(
      (option) => option.area === "columns",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(moveRegionToColumns))
      .toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition)
      .toMatchObject({
        rowFieldIds: [],
        columnFieldIds: [regionField.id],
      });

    session.undo();
    expect(engine.getPivotTable(created.pivotTable.id)?.definition)
      .toMatchObject({
        rowFieldIds: [regionField.id],
        columnFieldIds: [],
      });
    session.redo();

    let model = session.pivotTables.getFieldListReadModel()!;
    const salesMeasure = model.areas.values.find(
      (item) => item.fieldId === salesField.id,
    )!;
    expect(salesMeasure.moveUpCommand).toBeDefined();
    expect(session.pivotTables.dispatchFieldCommand(salesMeasure.moveUpCommand))
      .toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures
        .map((measure) => measure.sourceFieldId),
    ).toEqual([
      salesField.id,
      initialModel!.fields.find((field) => field.name === "Units")!.id,
    ]);

    model = session.pivotTables.getFieldListReadModel()!;
    const reorderedSales = model.areas.values[0]!;
    const averageSales = reorderedSales.aggregationCommands!.find(
      (option) => option.aggregation === "average",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(averageSales))
      .toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.measures[0])
      .toMatchObject({
        caption: "Average of Sales",
        summarizeBy: "average",
      });
    expect(
      engine.getPivotTableResultState(created.pivotTable.id)?.result?.cells.some(
        (cell) => (
          cell.coordinates.measureId === reorderedSales.id
          && isNumericValue(cell.value)
          && numericToApproxNumber(cell.value) === 25
        ),
      ),
    ).toBe(true);

    model = session.pivotTables.getFieldListReadModel()!;
    const addRegionFilter = model.fields
      .find((field) => field.id === regionField.id)!
      .addCommands.find((option) => option.area === "filters")!.command;
    expect(session.pivotTables.dispatchFieldCommand(addRegionFilter))
      .toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters)
      .toMatchObject([
        {
          fieldId: regionField.id,
          kind: "items",
          mode: "exclude",
          items: [],
        },
      ]);

    model = session.pivotTables.getFieldListReadModel()!;
    expect(
      session.pivotTables.dispatchFieldCommand(
        model.areas.filters[0]!.removeCommand,
      ),
    ).toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters)
      .toEqual([]);
    session.undo();
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters)
      .toHaveLength(1);
    session.redo();
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters)
      .toEqual([]);

    model = session.pivotTables.getFieldListReadModel()!;
    const unitsMeasure = model.areas.values.find(
      (item) => item.label === "Sum of Units",
    )!;
    const moveUnitsToRows = unitsMeasure.moveCommands.find(
      (option) => option.area === "rows",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(moveUnitsToRows))
      .toMatchObject({ ok: true, changed: true });

    model = session.pivotTables.getFieldListReadModel()!;
    expect(model.areas.rows.map((item) => item.label)).toEqual(["Units"]);
    expect(model.areas.values).toHaveLength(1);
    expect(model.areas.values[0]!.removeCommand).toBeDefined();
    expect(
      session.pivotTables.dispatchFieldCommand({
        kind: "removePivotTableField",
        pivotTableId: created.pivotTable.id,
        itemId: model.areas.values[0]!.id,
        area: "values",
      }),
    ).toMatchObject({ ok: true, changed: true });
    expect(session.pivotTables.getFieldListReadModel()?.areas.values).toEqual([]);
  });

  it("sorts axis fields by labels or selected measures through undoable commands", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const destinationSheetId = created.pivotTable.sheetId;

    let model = session.pivotTables.getFieldListReadModel()!;
    let region = model.areas.rows[0]!;
    expect(region.sortOptionId).toBe("none");
    expect(region.sortOptions?.map((option) => option.id)).toEqual([
      "none",
      "label:ascending",
      "label:descending",
      "value:pivot-source-1:measure:1:descending",
      "value:pivot-source-1:measure:1:ascending",
      "value:pivot-source-1:measure:2:descending",
      "value:pivot-source-1:measure:2:ascending",
    ]);
    expect(region.sortOptions?.find(
      (option) => option.id === "value:pivot-source-1:measure:2:descending",
    )).toMatchObject({
      kind: "value",
      direction: "descending",
      measureCaption: "Sum of Sales",
      measureId: "pivot-source-1:measure:2",
    });

    const labelDescending = region.sortOptions!.find(
      (option) => option.id === "label:descending",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(labelDescending))
      .toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.sort)
      .toEqual([{
        fieldId: region.fieldId,
        direction: "descending",
        by: { kind: "label" },
      }]);
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("West");
    expect(cellValue(engine, destinationSheetId, 2, 0)).toBe("East");
    expect(session.getState().undoStack).toHaveLength(2);

    expect(session.pivotTables.dispatchFieldCommand(labelDescending))
      .toMatchObject({ ok: true, changed: false });
    expect(session.getState().undoStack).toHaveLength(2);

    model = session.pivotTables.getFieldListReadModel()!;
    region = model.areas.rows[0]!;
    expect(region.sortOptionId).toBe("label:descending");
    const salesAscending = region.sortOptions!.find(
      (option) => (
        option.kind === "value"
        && option.measureCaption === "Sum of Sales"
        && option.direction === "ascending"
      ),
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(salesAscending))
      .toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.sort)
      .toEqual([{
        fieldId: region.fieldId,
        direction: "ascending",
        by: {
          kind: "value",
          measureId: "pivot-source-1:measure:2",
        },
      }]);
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("East");
    expect(cellValue(engine, destinationSheetId, 2, 0)).toBe("West");

    session.undo();
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.sort)
      .toEqual([{
        fieldId: region.fieldId,
        direction: "descending",
        by: { kind: "label" },
      }]);
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("West");
    session.redo();
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.sort)
      .toEqual([{
        fieldId: region.fieldId,
        direction: "ascending",
        by: {
          kind: "value",
          measureId: "pivot-source-1:measure:2",
        },
      }]);

    model = session.pivotTables.getFieldListReadModel()!;
    region = model.areas.rows[0]!;
    expect(region.sortOptionId)
      .toBe("value:pivot-source-1:measure:2:ascending");
    expect(session.pivotTables.dispatchFieldCommand(
      region.sortOptions!.find((option) => option.kind === "none")!.command,
    )).toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.sort)
      .toEqual([]);

    expect(session.pivotTables.dispatchFieldCommand({
      kind: "setPivotTableFieldSort",
      pivotTableId: created.pivotTable.id,
      fieldId: "pivot-source-1:field:2",
      direction: "ascending",
      by: { kind: "label" },
    })).toEqual({ ok: false, code: "invalidSort" });
    expect(session.pivotTables.dispatchFieldCommand({
      kind: "setPivotTableFieldSort",
      pivotTableId: created.pivotTable.id,
      fieldId: region.fieldId,
      direction: "descending",
      by: { kind: "value", measureId: "missing" },
    })).toEqual({ ok: false, code: "invalidSort" });
  });

  it("filters row and column members from the axis dropdown without creating a report filter", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const destinationSheetId = created.pivotTable.sheetId;

    let axisField = session.pivotTables.getGridOverlayReadModel()
      ?.headers.find((header) => header.axisField)?.axisField;
    expect(axisField?.itemFilter).toMatchObject({
      isActive: false,
      members: [
        { label: "East", count: 1 },
        { label: "West", count: 1 },
      ],
      applyCommand: {
        kind: "setPivotTableFieldItemFilterSelection",
        fieldId: "pivot-source-1:field:1",
      },
      clearCommand: {
        kind: "clearPivotTableFieldItemFilter",
        fieldId: "pivot-source-1:field:1",
      },
    });
    const westKey = axisField!.itemFilter!.members.find(
      (member) => member.label === "West",
    )!.key;
    const applyWest = {
      ...axisField!.itemFilter!.applyCommand,
      selectedMemberKeys: [westKey],
    };

    expect(session.pivotTables.dispatchFieldCommand(applyWest))
      .toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters)
      .toEqual([expect.objectContaining({
        kind: "axisItems",
        fieldId: "pivot-source-1:field:1",
        mode: "include",
        items: ["West"],
      })]);
    const filteredFieldList =
      session.pivotTables.getFieldListReadModel()!;
    expect(filteredFieldList.areas.filters).toEqual([]);
    expect(filteredFieldList.areas.rows[0]).toMatchObject({
      isFiltered: true,
      itemFilter: {
        isActive: true,
        selectedMemberKeys: [westKey],
      },
    });
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("West");
    expect(cellValue(engine, destinationSheetId, 2, 0)).toBe("Grand Total");

    const undoCount = session.getState().undoStack.length;
    expect(session.pivotTables.dispatchFieldCommand(applyWest))
      .toMatchObject({ ok: true, changed: false });
    expect(session.getState().undoStack).toHaveLength(undoCount);
    session.undo();
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("East");
    session.redo();
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("West");

    axisField = session.pivotTables.getGridOverlayReadModel()
      ?.headers.find((header) => header.axisField)?.axisField;
    expect(axisField).toMatchObject({
      isFiltered: true,
      itemFilter: {
        isActive: true,
        selectedMemberKeys: [westKey],
      },
    });

    let fieldList = session.pivotTables.getFieldListReadModel()!;
    expect(session.pivotTables.dispatchFieldCommand(
      fieldList.areas.rows[0]!.moveCommands.find(
        (option) => option.area === "columns",
      )!.command,
    )).toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters)
      .toEqual([expect.objectContaining({ kind: "axisItems" })]);

    fieldList = session.pivotTables.getFieldListReadModel()!;
    expect(session.pivotTables.dispatchFieldCommand(
      fieldList.areas.columns[0]!.moveCommands.find(
        (option) => option.area === "filters",
      )!.command,
    )).toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters)
      .toEqual([expect.objectContaining({
        kind: "items",
        fieldId: "pivot-source-1:field:1",
      })]);
  });

  it("filters axis labels before aggregation and sorting through undoable commands", () => {
    engine.setCellInput(sourceSheetId, 1, 0, "North");
    engine.setCellInput(sourceSheetId, 1, 2, "10");
    engine.setCellInput(sourceSheetId, 2, 0, "Northeast");
    engine.setCellInput(sourceSheetId, 2, 2, "30");
    engine.setCellInput(sourceSheetId, 3, 0, "South");
    engine.setCellInput(sourceSheetId, 3, 1, "4");
    engine.setCellInput(sourceSheetId, 3, 2, "100");
    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 2 });

    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const destinationSheetId = created.pivotTable.sheetId;

    let model = session.pivotTables.getFieldListReadModel()!;
    let region = model.areas.rows[0]!;
    expect(region.labelFilter).toMatchObject({
      isActive: false,
      operator: "contains",
      value: "",
      applyCommand: {
        kind: "setPivotTableFieldLabelFilter",
        fieldId: region.fieldId,
      },
      clearCommand: {
        kind: "clearPivotTableFieldLabelFilter",
        fieldId: region.fieldId,
      },
    });

    expect(session.pivotTables.dispatchFieldCommand({
      ...region.labelFilter!.applyCommand,
      operator: "beginsWith",
      value: " n ",
    })).toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters)
      .toEqual([expect.objectContaining({
        kind: "label",
        fieldId: region.fieldId,
        operator: "beginsWith",
        value: "n",
      })]);
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("North");
    expect(cellValue(engine, destinationSheetId, 2, 0)).toBe("Northeast");
    expect(cellValue(engine, destinationSheetId, 3, 0)).toBe("Grand Total");
    expect(model.areas.filters).toEqual([]);
    expect(session.pivotTables.getGridOverlayReadModel()?.filters).toEqual([]);

    model = session.pivotTables.getFieldListReadModel()!;
    region = model.areas.rows[0]!;
    expect(region.labelFilter).toMatchObject({
      isActive: true,
      operator: "beginsWith",
      value: "n",
    });
    const undoCount = session.getState().undoStack.length;
    expect(session.pivotTables.dispatchFieldCommand({
      ...region.labelFilter!.applyCommand,
      value: " n ",
    })).toMatchObject({ ok: true, changed: false });
    expect(session.getState().undoStack).toHaveLength(undoCount);

    const salesDescending = region.sortOptions!.find((option) => (
      option.kind === "value"
      && option.measureCaption === "Sum of Sales"
      && option.direction === "descending"
    ))!.command;
    expect(session.pivotTables.dispatchFieldCommand(salesDescending))
      .toMatchObject({ ok: true, changed: true });
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("Northeast");
    expect(cellValue(engine, destinationSheetId, 2, 0)).toBe("North");
    expect(
      session.pivotTables.getGridOverlayReadModel()?.headers[0]?.axisField,
    ).toMatchObject({
      labelFilter: {
        isActive: true,
        operator: "beginsWith",
        value: "n",
      },
      sortOptionId: "value:pivot-source-1:measure:2:descending",
    });

    session.undo();
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("North");
    session.undo();
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters)
      .toEqual([]);
    expect(cellValue(engine, destinationSheetId, 3, 0)).toBe("South");
    session.redo();
    session.redo();
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("Northeast");

    model = session.pivotTables.getFieldListReadModel()!;
    region = model.areas.rows[0]!;
    expect(session.pivotTables.dispatchFieldCommand(
      region.labelFilter!.clearCommand,
    )).toMatchObject({ ok: true, changed: true });
    expect(session.pivotTables.dispatchFieldCommand(
      region.labelFilter!.clearCommand,
    )).toMatchObject({ ok: true, changed: false });

    expect(session.pivotTables.dispatchFieldCommand({
      ...region.labelFilter!.applyCommand,
      value: " ",
    })).toEqual({ ok: false, code: "invalidLabelFilter" });
    expect(session.pivotTables.dispatchFieldCommand({
      ...region.labelFilter!.applyCommand,
      fieldId: "pivot-source-1:field:2",
      value: "2",
    })).toEqual({ ok: false, code: "invalidLabelFilter" });
  });

  it("retains label filters across axes and prunes them when leaving the axes", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let model = session.pivotTables.getFieldListReadModel()!;
    let region = model.areas.rows[0]!;
    expect(session.pivotTables.dispatchFieldCommand({
      ...region.labelFilter!.applyCommand,
      operator: "equals",
      value: "East",
    })).toMatchObject({ ok: true, changed: true });

    model = session.pivotTables.getFieldListReadModel()!;
    region = model.areas.rows[0]!;
    expect(session.pivotTables.dispatchFieldCommand(
      region.moveCommands.find((option) => option.area === "columns")!.command,
    )).toMatchObject({ ok: true, changed: true });
    model = session.pivotTables.getFieldListReadModel()!;
    const regionColumn = model.areas.columns[0]!;
    expect(regionColumn.labelFilter).toMatchObject({
      isActive: true,
      operator: "equals",
      value: "East",
    });

    expect(session.pivotTables.dispatchFieldCommand(
      regionColumn.moveCommands.find(
        (option) => option.area === "filters",
      )!.command,
    )).toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters)
      .toEqual([expect.objectContaining({
        kind: "items",
        fieldId: region.fieldId,
      })]);
    model = session.pivotTables.getFieldListReadModel()!;
    expect(model.areas.columns).toEqual([]);
    expect(model.areas.filters).toHaveLength(1);
  });

  it("filters axis items by aggregated values through durable undoable commands", () => {
    engine.setCellInput(sourceSheetId, 1, 0, "North");
    engine.setCellInput(sourceSheetId, 1, 2, "10");
    engine.setCellInput(sourceSheetId, 2, 0, "Northeast");
    engine.setCellInput(sourceSheetId, 2, 2, "30");
    engine.setCellInput(sourceSheetId, 3, 0, "South");
    engine.setCellInput(sourceSheetId, 3, 1, "4");
    engine.setCellInput(sourceSheetId, 3, 2, "100");
    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 2 });

    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const destinationSheetId = created.pivotTable.sheetId;

    let model = session.pivotTables.getFieldListReadModel()!;
    let region = model.areas.rows[0]!;
    const salesMeasure = region.valueFilter!.measures.find(
      (measure) => measure.label === "Sum of Sales",
    )!;
    expect(region.valueFilter).toMatchObject({
      isActive: false,
      operator: "greaterThan",
      secondValue: "",
      value: "",
      applyCommand: {
        kind: "setPivotTableFieldValueFilter",
        fieldId: region.fieldId,
      },
      clearCommand: {
        kind: "clearPivotTableFieldValueFilter",
        fieldId: region.fieldId,
      },
    });

    expect(session.pivotTables.dispatchFieldCommand({
      ...region.valueFilter!.applyCommand,
      measureId: salesMeasure.id,
      operator: "greaterThan",
      value: "25",
    })).toMatchObject({ ok: true, changed: true });
    const storedFilter = engine.getPivotTable(
      created.pivotTable.id,
    )?.definition.filters.find((filter) => filter.kind === "value");
    expect(storedFilter).toMatchObject({
      kind: "value",
      fieldId: region.fieldId,
      measureId: salesMeasure.id,
      operator: "greaterThan",
    });
    if (!storedFilter || storedFilter.kind !== "value") return;
    expect(numericToApproxNumber(storedFilter.value)).toBe(25);
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("Northeast");
    expect(cellValue(engine, destinationSheetId, 2, 0)).toBe("South");
    expect(cellValue(engine, destinationSheetId, 3, 0)).toBe("Grand Total");
    expect(cellValue(engine, destinationSheetId, 3, 2)).toBe(130);

    model = session.pivotTables.getFieldListReadModel()!;
    region = model.areas.rows[0]!;
    expect(region.valueFilter).toMatchObject({
      isActive: true,
      measureId: salesMeasure.id,
      operator: "greaterThan",
      value: "25",
    });
    expect(
      session.pivotTables.getGridOverlayReadModel()?.headers[0]?.axisField,
    ).toMatchObject({
      isFiltered: true,
      valueFilter: {
        isActive: true,
        measureId: salesMeasure.id,
        operator: "greaterThan",
        value: "25",
      },
    });

    const undoCount = session.getState().undoStack.length;
    expect(session.pivotTables.dispatchFieldCommand({
      ...region.valueFilter!.applyCommand,
      value: "25.0",
    })).toMatchObject({ ok: true, changed: false });
    expect(session.getState().undoStack).toHaveLength(undoCount);

    session.undo();
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("North");
    expect(cellValue(engine, destinationSheetId, 3, 0)).toBe("South");
    session.redo();
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("Northeast");

    model = session.pivotTables.getFieldListReadModel()!;
    region = model.areas.rows[0]!;
    expect(session.pivotTables.dispatchFieldCommand({
      ...region.labelFilter!.applyCommand,
      operator: "contains",
      value: "th",
    })).toMatchObject({ ok: true, changed: true });
    model = session.pivotTables.getFieldListReadModel()!;
    region = model.areas.rows[0]!;
    expect(region.isFiltered).toBe(true);
    expect(region.labelFilter?.isActive).toBe(true);
    expect(region.valueFilter?.isActive).toBe(true);
    expect(session.pivotTables.dispatchFieldCommand(
      region.clearFiltersCommand!,
    )).toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters)
      .toEqual([]);

    expect(session.pivotTables.dispatchFieldCommand({
      ...region.valueFilter!.applyCommand,
      measureId: salesMeasure.id,
      value: "not a number",
    })).toEqual({ ok: false, code: "invalidValueFilter" });
    expect(session.pivotTables.dispatchFieldCommand({
      ...region.valueFilter!.applyCommand,
      measureId: "missing",
      value: "25",
    })).toEqual({ ok: false, code: "invalidValueFilter" });
    expect(session.pivotTables.dispatchFieldCommand({
      ...region.valueFilter!.applyCommand,
      measureId: salesMeasure.id,
      operator: "between",
      value: "100",
      secondValue: "25",
    })).toEqual({ ok: false, code: "invalidValueFilter" });
  });

  it("retains value filters across axes and prunes them with their measure", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let model = session.pivotTables.getFieldListReadModel()!;
    let region = model.areas.rows[0]!;
    const salesMeasureId = region.valueFilter!.measures.find(
      (measure) => measure.label === "Sum of Sales",
    )!.id;
    expect(session.pivotTables.dispatchFieldCommand({
      ...region.valueFilter!.applyCommand,
      measureId: salesMeasureId,
      operator: "greaterThanOrEqual",
      value: "20",
    })).toMatchObject({ ok: true, changed: true });

    expect(session.pivotTables.dispatchFieldCommand(
      region.moveCommands.find((option) => option.area === "columns")!.command,
    )).toMatchObject({ ok: true, changed: true });
    model = session.pivotTables.getFieldListReadModel()!;
    const regionColumn = model.areas.columns[0]!;
    expect(regionColumn.valueFilter).toMatchObject({
      isActive: true,
      measureId: salesMeasureId,
      operator: "greaterThanOrEqual",
      value: "20",
    });

    const salesMeasure = model.areas.values.find(
      (item) => item.label === "Sum of Sales",
    )!;
    expect(session.pivotTables.dispatchFieldCommand(salesMeasure.removeCommand))
      .toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters)
      .toEqual([]);

  });

  it("keeps Top or Bottom N items through durable undoable rank commands", () => {
    engine.setCellInput(sourceSheetId, 1, 0, "North");
    engine.setCellInput(sourceSheetId, 1, 2, "10");
    engine.setCellInput(sourceSheetId, 2, 0, "Northeast");
    engine.setCellInput(sourceSheetId, 2, 2, "30");
    engine.setCellInput(sourceSheetId, 3, 0, "South");
    engine.setCellInput(sourceSheetId, 3, 1, "4");
    engine.setCellInput(sourceSheetId, 3, 2, "100");
    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 2 });

    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const destinationSheetId = created.pivotTable.sheetId;

    let model = session.pivotTables.getFieldListReadModel()!;
    let region = model.areas.rows[0]!;
    const salesMeasure = region.rankFilter!.measures.find(
      (measure) => measure.label === "Sum of Sales",
    )!;
    expect(region.rankFilter).toMatchObject({
      count: 10,
      direction: "top",
      isActive: false,
      applyCommand: {
        fieldId: region.fieldId,
        kind: "setPivotTableFieldRankFilter",
      },
      clearCommand: {
        fieldId: region.fieldId,
        kind: "clearPivotTableFieldRankFilter",
      },
    });

    expect(session.pivotTables.dispatchFieldCommand({
      ...region.rankFilter!.applyCommand,
      measureId: salesMeasure.id,
      direction: "top",
      count: "2",
    })).toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters)
      .toEqual([expect.objectContaining({
        kind: "rank",
        fieldId: region.fieldId,
        measureId: salesMeasure.id,
        direction: "top",
        count: 2,
      })]);
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("Northeast");
    expect(cellValue(engine, destinationSheetId, 2, 0)).toBe("South");
    expect(cellValue(engine, destinationSheetId, 3, 0)).toBe("Grand Total");
    expect(cellValue(engine, destinationSheetId, 3, 2)).toBe(130);

    model = session.pivotTables.getFieldListReadModel()!;
    region = model.areas.rows[0]!;
    expect(region.rankFilter).toMatchObject({
      count: 2,
      direction: "top",
      isActive: true,
      measureId: salesMeasure.id,
    });
    expect(
      session.pivotTables.getGridOverlayReadModel()?.headers[0]?.axisField,
    ).toMatchObject({
      isFiltered: true,
      rankFilter: {
        count: 2,
        direction: "top",
        isActive: true,
        measureId: salesMeasure.id,
      },
    });

    const undoCount = session.getState().undoStack.length;
    expect(session.pivotTables.dispatchFieldCommand({
      ...region.rankFilter!.applyCommand,
      count: "02",
    })).toMatchObject({ ok: true, changed: false });
    expect(session.getState().undoStack).toHaveLength(undoCount);
    session.undo();
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("North");
    session.redo();
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("Northeast");

    expect(session.pivotTables.dispatchFieldCommand({
      ...region.rankFilter!.applyCommand,
      count: "0",
    })).toEqual({ ok: false, code: "invalidRankFilter" });
    expect(session.pivotTables.dispatchFieldCommand({
      ...region.rankFilter!.applyCommand,
      count: "2.5",
    })).toEqual({ ok: false, code: "invalidRankFilter" });
    expect(session.pivotTables.dispatchFieldCommand({
      ...region.rankFilter!.applyCommand,
      count: "1001",
    })).toEqual({ ok: false, code: "invalidRankFilter" });
    expect(session.pivotTables.dispatchFieldCommand({
      ...region.rankFilter!.applyCommand,
      measureId: "missing",
      count: "2",
    })).toEqual({ ok: false, code: "invalidRankFilter" });

    expect(session.pivotTables.dispatchFieldCommand(
      region.rankFilter!.clearCommand,
    )).toMatchObject({ ok: true, changed: true });
    expect(session.pivotTables.dispatchFieldCommand(
      region.rankFilter!.clearCommand,
    )).toMatchObject({ ok: true, changed: false });
  });

  it("retains rank filters across axes and prunes them with their measure", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let model = session.pivotTables.getFieldListReadModel()!;
    const region = model.areas.rows[0]!;
    const salesMeasureId = region.rankFilter!.measures.find(
      (measure) => measure.label === "Sum of Sales",
    )!.id;
    expect(session.pivotTables.dispatchFieldCommand({
      ...region.rankFilter!.applyCommand,
      measureId: salesMeasureId,
      direction: "bottom",
      count: "1",
    })).toMatchObject({ ok: true, changed: true });

    expect(session.pivotTables.dispatchFieldCommand(
      region.moveCommands.find((option) => option.area === "columns")!.command,
    )).toMatchObject({ ok: true, changed: true });
    model = session.pivotTables.getFieldListReadModel()!;
    const regionColumn = model.areas.columns[0]!;
    expect(regionColumn.rankFilter).toMatchObject({
      count: 1,
      direction: "bottom",
      isActive: true,
      measureId: salesMeasureId,
    });

    const salesMeasure = model.areas.values.find(
      (item) => item.label === "Sum of Sales",
    )!;
    expect(session.pivotTables.dispatchFieldCommand(salesMeasure.removeCommand))
      .toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters)
      .toEqual([]);

    session.undo();
    model = session.pivotTables.getFieldListReadModel()!;
    const restoredRegionColumn = model.areas.columns[0]!;
    expect(restoredRegionColumn.rankFilter?.isActive).toBe(true);
    expect(session.pivotTables.dispatchFieldCommand(
      restoredRegionColumn.moveCommands.find(
        (option) => option.area === "filters",
      )!.command,
    )).toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters)
      .toEqual([expect.objectContaining({
        kind: "items",
        fieldId: restoredRegionColumn.fieldId,
      })]);
  });

  it("removes sort rules whose axis field or selected measure is removed", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let model = session.pivotTables.getFieldListReadModel()!;
    let region = model.areas.rows[0]!;
    const salesSort = region.sortOptions!.find(
      (option) => option.measureCaption === "Sum of Sales",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(salesSort))
      .toMatchObject({ ok: true, changed: true });

    model = session.pivotTables.getFieldListReadModel()!;
    const salesMeasure = model.areas.values.find(
      (item) => item.label === "Sum of Sales",
    )!;
    expect(session.pivotTables.dispatchFieldCommand(salesMeasure.removeCommand))
      .toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.sort)
      .toEqual([]);

    model = session.pivotTables.getFieldListReadModel()!;
    region = model.areas.rows[0]!;
    const labelSort = region.sortOptions!.find(
      (option) => option.id === "label:ascending",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(labelSort))
      .toMatchObject({ ok: true, changed: true });
    model = session.pivotTables.getFieldListReadModel()!;
    region = model.areas.rows[0]!;
    const moveToFilters = region.moveCommands.find(
      (option) => option.area === "filters",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(moveToFilters))
      .toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.sort)
      .toEqual([]);
  });

  it("places added and moved fields at exact drop indexes in one history step", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let model = session.pivotTables.getFieldListReadModel()!;
    const salesField = model.fields.find((field) => field.name === "Sales")!;
    const addSalesValue = salesField.addCommands.find(
      (option) => option.area === "values",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand({
      ...addSalesValue,
      toIndex: 0,
    })).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures
        .map((measure) => [measure.id, measure.sourceFieldId]),
    ).toEqual([
      ["pivot-source-1:measure:3", salesField.id],
      ["pivot-source-1:measure:1", "pivot-source-1:field:2"],
      ["pivot-source-1:measure:2", salesField.id],
    ]);
    expect(session.getState().undoStack).toHaveLength(2);

    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures
        .map((measure) => measure.id),
    ).toEqual([
      "pivot-source-1:measure:1",
      "pivot-source-1:measure:2",
    ]);

    model = session.pivotTables.getFieldListReadModel()!;
    const salesMeasure = model.areas.values.find(
      (item) => item.fieldId === salesField.id,
    )!;
    const moveSalesToRows = salesMeasure.moveCommands.find(
      (option) => option.area === "rows",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand({
      ...moveSalesToRows,
      toIndex: 0,
    })).toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition)
      .toMatchObject({
        rowFieldIds: [
          salesField.id,
          "pivot-source-1:field:1",
        ],
        measures: [
          { id: "pivot-source-1:measure:1" },
        ],
      });
    expect(session.getState().undoStack).toHaveLength(2);

    session.undo();
    expect(engine.getPivotTable(created.pivotTable.id)?.definition)
      .toMatchObject({
        rowFieldIds: ["pivot-source-1:field:1"],
        measures: [
          { id: "pivot-source-1:measure:1" },
          { id: "pivot-source-1:measure:2" },
        ],
      });
    expect(session.pivotTables.dispatchFieldCommand({
      ...addSalesValue,
      toIndex: -1,
    })).toEqual({
      ok: false,
      code: "invalidCommand",
    });
  });

  it("keeps repeated value-field instances independently addressable", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const destinationSheetId = created.pivotTable.sheetId;

    let model = session.pivotTables.getFieldListReadModel()!;
    const salesField = model.fields.find((field) => field.name === "Sales")!;
    const addAnotherSales = salesField.addCommands.find(
      (option) => option.area === "values",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(addAnotherSales))
      .toMatchObject({ ok: true, changed: true });

    let measures = engine
      .getPivotTable(created.pivotTable.id)!.definition.measures;
    expect(measures).toMatchObject([
      {
        id: "pivot-source-1:measure:1",
        caption: "Sum of Units",
      },
      {
        id: "pivot-source-1:measure:2",
        sourceFieldId: salesField.id,
        caption: "Sum of Sales",
        summarizeBy: "sum",
      },
      {
        id: "pivot-source-1:measure:3",
        sourceFieldId: salesField.id,
        caption: "Sum of Sales2",
        summarizeBy: "sum",
      },
    ]);
    expect(cellValue(engine, destinationSheetId, 0, 2)).toBe("Sum of Sales");
    expect(cellValue(engine, destinationSheetId, 0, 3)).toBe("Sum of Sales2");
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(20);
    expect(cellValue(engine, destinationSheetId, 1, 3)).toBe(20);

    model = session.pivotTables.getFieldListReadModel()!;
    const duplicateSales = model.areas.values.find(
      (item) => item.id === "pivot-source-1:measure:3",
    )!;
    expect(session.pivotTables.dispatchFieldCommand({
      ...duplicateSales.settingsCommand!,
      caption: "sum of sales",
    })).toEqual({
      ok: false,
      code: "duplicateCaption",
    });
    expect(session.pivotTables.dispatchFieldCommand({
      ...duplicateSales.settingsCommand!,
      caption: "Sales Copy",
      displayFormat: "0.00",
    })).toMatchObject({ ok: true, changed: true });

    model = session.pivotTables.getFieldListReadModel()!;
    const salesCopy = model.areas.values.find(
      (item) => item.id === duplicateSales.id,
    )!;
    const countSalesCopy = salesCopy.aggregationCommands!.find(
      (option) => option.aggregation === "count",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(countSalesCopy))
      .toMatchObject({ ok: true, changed: true });

    measures = engine
      .getPivotTable(created.pivotTable.id)!.definition.measures;
    expect(measures[1]).toMatchObject({
      id: "pivot-source-1:measure:2",
      caption: "Sum of Sales",
      summarizeBy: "sum",
    });
    expect(measures[1]).not.toHaveProperty("displayFormat");
    expect(measures[2]).toMatchObject({
      id: "pivot-source-1:measure:3",
      caption: "Sales Copy",
      summarizeBy: "count",
      displayFormat: "0.00",
    });
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(20);
    expect(cellValue(engine, destinationSheetId, 1, 3)).toBe(1);

    engine.setCellInput(sourceSheetId, 1, 2, "40");
    expect(engine.refreshPivotTable(created.pivotTable.id).ok).toBe(true);
    measures = engine
      .getPivotTable(created.pivotTable.id)!.definition.measures;
    expect(measures.map((measure) => measure.id)).toEqual([
      "pivot-source-1:measure:1",
      "pivot-source-1:measure:2",
      "pivot-source-1:measure:3",
    ]);
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(40);
    expect(cellValue(engine, destinationSheetId, 1, 3)).toBe(1);

    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures[2],
    ).toMatchObject({
      id: "pivot-source-1:measure:3",
      caption: "Sales Copy",
      summarizeBy: "sum",
    });
    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures[2],
    ).toMatchObject({
      id: "pivot-source-1:measure:3",
      caption: "Sum of Sales2",
      summarizeBy: "sum",
    });
    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures
        .map((measure) => measure.id),
    ).toEqual([
      "pivot-source-1:measure:1",
      "pivot-source-1:measure:2",
    ]);

    session.redo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures[2],
    ).toMatchObject({
      id: "pivot-source-1:measure:3",
      caption: "Sum of Sales2",
    });
  });

  it("keeps generated captions unique as repeated measures change aggregation", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let model = session.pivotTables.getFieldListReadModel()!;
    const salesField = model.fields.find((field) => field.name === "Sales")!;
    const addAnotherSales = salesField.addCommands.find(
      (option) => option.area === "values",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(addAnotherSales))
      .toMatchObject({ ok: true, changed: true });

    model = session.pivotTables.getFieldListReadModel()!;
    let duplicateSales = model.areas.values.find(
      (item) => item.id === "pivot-source-1:measure:3",
    )!;
    expect(session.pivotTables.dispatchFieldCommand(
      duplicateSales.aggregationCommands!.find(
        (option) => option.aggregation === "average",
      )!.command,
    )).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures[2],
    ).toMatchObject({
      id: "pivot-source-1:measure:3",
      caption: "Average of Sales",
      summarizeBy: "average",
    });

    expect(session.pivotTables.dispatchFieldCommand(addAnotherSales))
      .toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures[3],
    ).toMatchObject({
      id: "pivot-source-1:measure:4",
      caption: "Sum of Sales2",
      summarizeBy: "sum",
    });

    model = session.pivotTables.getFieldListReadModel()!;
    duplicateSales = model.areas.values.find(
      (item) => item.id === "pivot-source-1:measure:3",
    )!;
    expect(session.pivotTables.dispatchFieldCommand(
      duplicateSales.aggregationCommands!.find(
        (option) => option.aggregation === "sum",
      )!.command,
    )).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures[2],
    ).toMatchObject({
      id: "pivot-source-1:measure:3",
      caption: "Sum of Sales3",
      summarizeBy: "sum",
    });
  });

  it("renames measures and preserves custom captions across aggregation changes", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const destinationSheetId = created.pivotTable.sheetId;
    let model = session.pivotTables.getFieldListReadModel()!;
    const salesMeasure = model.areas.values.find(
      (item) => item.label === "Sum of Sales",
    )!;

    expect(salesMeasure.captionCommand).toEqual({
      kind: "setPivotTableMeasureCaption",
      pivotTableId: created.pivotTable.id,
      measureId: salesMeasure.id,
      caption: "Sum of Sales",
    });
    expect(session.pivotTables.dispatchFieldCommand({
      ...salesMeasure.captionCommand!,
      measureId: "missing-measure",
      caption: "Net Sales",
    })).toEqual({
      ok: false,
      code: "missingItem",
    });
    expect(session.pivotTables.dispatchFieldCommand({
      ...salesMeasure.captionCommand!,
      caption: "   ",
    })).toEqual({
      ok: false,
      code: "invalidCaption",
    });
    expect(session.pivotTables.dispatchFieldCommand({
      ...salesMeasure.captionCommand!,
      caption: "x".repeat(256),
    })).toEqual({
      ok: false,
      code: "invalidCaption",
    });
    expect(session.getState().undoStack).toHaveLength(1);

    expect(session.pivotTables.dispatchFieldCommand({
      ...salesMeasure.captionCommand!,
      caption: "  Net Sales  ",
    })).toMatchObject({
      ok: true,
      changed: true,
    });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.measures)
      .toContainEqual({
        id: salesMeasure.id,
        sourceFieldId: salesMeasure.fieldId,
        caption: "Net Sales",
        summarizeBy: "sum",
      });
    expect(cellValue(engine, destinationSheetId, 0, 2)).toBe("Net Sales");
    expect(session.getState().undoStack).toHaveLength(2);

    model = session.pivotTables.getFieldListReadModel()!;
    const renamedSales = model.areas.values.find(
      (item) => item.id === salesMeasure.id,
    )!;
    expect(renamedSales.captionCommand?.caption).toBe("Net Sales");
    expect(session.pivotTables.dispatchFieldCommand({
      ...renamedSales.captionCommand!,
      caption: " Net Sales ",
    })).toMatchObject({
      ok: true,
      changed: false,
    });
    expect(session.getState().undoStack).toHaveLength(2);

    const averageCommand = renamedSales.aggregationCommands!.find(
      (option) => option.aggregation === "average",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(averageCommand))
      .toMatchObject({
        ok: true,
        changed: true,
      });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.measures)
      .toContainEqual({
        id: salesMeasure.id,
        sourceFieldId: salesMeasure.fieldId,
        caption: "Net Sales",
        summarizeBy: "average",
      });
    expect(cellValue(engine, destinationSheetId, 0, 2)).toBe("Net Sales");
    expect(session.getState().undoStack).toHaveLength(3);

    session.undo();
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.measures)
      .toContainEqual({
        id: salesMeasure.id,
        sourceFieldId: salesMeasure.fieldId,
        caption: "Net Sales",
        summarizeBy: "sum",
      });
    session.undo();
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.measures)
      .toContainEqual({
        id: salesMeasure.id,
        sourceFieldId: salesMeasure.fieldId,
        caption: "Sum of Sales",
        summarizeBy: "sum",
      });
    expect(cellValue(engine, destinationSheetId, 0, 2)).toBe("Sum of Sales");

    session.redo();
    session.redo();
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.measures)
      .toContainEqual({
        id: salesMeasure.id,
        sourceFieldId: salesMeasure.fieldId,
        caption: "Net Sales",
        summarizeBy: "average",
      });
  });

  it("updates a measure caption and number format atomically", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    const model = session.pivotTables.getFieldListReadModel()!;
    const salesMeasure = model.areas.values.find(
      (item) => item.label === "Sum of Sales",
    )!;
    expect(salesMeasure.settingsCommand).toEqual({
      kind: "setPivotTableMeasureSettings",
      pivotTableId: created.pivotTable.id,
      measureId: salesMeasure.id,
      caption: "Sum of Sales",
      valueCalculation: { kind: "normal" },
    });
    expect(model.numberFormatSettings).toMatchObject({
      currencySymbol: expect.any(String),
      decimalSeparator: expect.any(String),
      thousandsSeparator: expect.any(String),
    });

    expect(session.pivotTables.dispatchFieldCommand({
      ...salesMeasure.settingsCommand!,
      displayFormat: "x".repeat(256),
    })).toEqual({
      ok: false,
      code: "invalidNumberFormat",
    });
    expect(session.getState().undoStack).toHaveLength(1);

    expect(session.pivotTables.dispatchFieldCommand({
      ...salesMeasure.settingsCommand!,
      caption: "  Net Sales  ",
      displayFormat: "  \"$\"#,##0.00  ",
    })).toMatchObject({
      ok: true,
      changed: true,
    });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.measures)
      .toContainEqual({
        id: salesMeasure.id,
        sourceFieldId: salesMeasure.fieldId,
        caption: "Net Sales",
        summarizeBy: "sum",
        displayFormat: "\"$\"#,##0.00",
      });
    expect(session.getState().undoStack).toHaveLength(2);

    const resultState = engine.getPivotTableResultState(
      created.pivotTable.id,
    )!;
    const valueCell = resultState.layout!.cells.find((candidate) => (
      candidate.measureId === salesMeasure.id
      && candidate.role === "value"
    ))!;
    expect(engine.getCellData(
      created.pivotTable.sheetId,
      created.pivotTable.anchor.row + valueCell.offset.row,
      created.pivotTable.anchor.col + valueCell.offset.col,
    )?.format?.displayFormat).toBe("\"$\"#,##0.00");

    const updatedMeasure = session.pivotTables
      .getFieldListReadModel()!
      .areas.values.find((item) => item.id === salesMeasure.id)!;
    expect(updatedMeasure.settingsCommand).toMatchObject({
      caption: "Net Sales",
      displayFormat: "\"$\"#,##0.00",
    });
    expect(session.pivotTables.dispatchFieldCommand({
      ...updatedMeasure.settingsCommand!,
      displayFormat: undefined,
    })).toMatchObject({
      ok: true,
      changed: true,
    });
    expect(
      engine.getPivotTable(created.pivotTable.id)
        ?.definition.measures.find((measure) => measure.id === salesMeasure.id)
        ?.displayFormat,
    ).toBeUndefined();
    expect(session.getState().undoStack).toHaveLength(3);

    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)
        ?.definition.measures.find((measure) => measure.id === salesMeasure.id)
        ?.displayFormat,
    ).toBe("\"$\"#,##0.00");
  });

  it("applies percentage calculations to a repeated value measure", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const destinationSheetId = created.pivotTable.sheetId;

    let model = session.pivotTables.getFieldListReadModel()!;
    const salesField = model.fields.find((field) => field.name === "Sales")!;
    const addAnotherSales = salesField.addCommands.find(
      (option) => option.area === "values",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(addAnotherSales))
      .toMatchObject({ ok: true, changed: true });

    model = session.pivotTables.getFieldListReadModel()!;
    const duplicateSales = model.areas.values.find(
      (item) => item.label === "Sum of Sales2",
    )!;
    expect(duplicateSales.settingsCommand).toMatchObject({
      caption: "Sum of Sales2",
      valueCalculation: { kind: "normal" },
    });
    expect(session.pivotTables.dispatchFieldCommand({
      ...duplicateSales.settingsCommand!,
      caption: "% of Grand Total",
      valueCalculation: { kind: "percentOfGrandTotal" },
    })).toMatchObject({ ok: true, changed: true });

    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures[2],
    ).toEqual({
      id: duplicateSales.id,
      sourceFieldId: salesField.id,
      caption: "% of Grand Total",
      summarizeBy: "sum",
      valueCalculation: { kind: "percentOfGrandTotal" },
    });
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(20);
    expect(cellValue(engine, destinationSheetId, 1, 3)).toBeCloseTo(0.4);
    expect(cellValue(engine, destinationSheetId, 2, 3)).toBeCloseTo(0.6);
    expect(cellValue(engine, destinationSheetId, 3, 3)).toBeCloseTo(1);
    expect(
      engine.getCellData(destinationSheetId, 1, 3)?.format?.displayFormat,
    ).toBe("0.00%");

    let percentMeasure = session.pivotTables
      .getFieldListReadModel()!
      .areas.values.find((item) => item.id === duplicateSales.id)!;
    expect(percentMeasure).toMatchObject({
      label: "% of Grand Total",
      valueCalculation: {
        value: { kind: "percentOfGrandTotal" },
      },
      settingsCommand: {
        caption: "% of Grand Total",
        displayFormat: "0.00%",
        valueCalculation: { kind: "percentOfGrandTotal" },
      },
    });

    expect(session.pivotTables.dispatchFieldCommand({
      ...percentMeasure.settingsCommand!,
      caption: "% of Row Total",
      displayFormat: undefined,
      valueCalculation: { kind: "percentOfRowTotal" },
    })).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures[2],
    ).toEqual({
      id: duplicateSales.id,
      sourceFieldId: salesField.id,
      caption: "% of Row Total",
      summarizeBy: "sum",
      valueCalculation: { kind: "percentOfRowTotal" },
    });
    expect(cellValue(engine, destinationSheetId, 1, 3)).toBe(1);
    expect(cellValue(engine, destinationSheetId, 2, 3)).toBe(1);
    expect(cellValue(engine, destinationSheetId, 3, 3)).toBe(1);

    percentMeasure = session.pivotTables
      .getFieldListReadModel()!
      .areas.values.find((item) => item.id === duplicateSales.id)!;
    expect(percentMeasure.settingsCommand).toMatchObject({
      caption: "% of Row Total",
      displayFormat: "0.00%",
      valueCalculation: { kind: "percentOfRowTotal" },
    });
    expect(session.pivotTables.dispatchFieldCommand({
      ...percentMeasure.settingsCommand!,
      caption: "% of Column Total",
      displayFormat: undefined,
      valueCalculation: { kind: "percentOfColumnTotal" },
    })).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures[2],
    ).toEqual({
      id: duplicateSales.id,
      sourceFieldId: salesField.id,
      caption: "% of Column Total",
      summarizeBy: "sum",
      valueCalculation: { kind: "percentOfColumnTotal" },
    });
    expect(cellValue(engine, destinationSheetId, 1, 3)).toBeCloseTo(0.4);
    expect(cellValue(engine, destinationSheetId, 2, 3)).toBeCloseTo(0.6);
    expect(cellValue(engine, destinationSheetId, 3, 3)).toBe(1);

    percentMeasure = session.pivotTables
      .getFieldListReadModel()!
      .areas.values.find((item) => item.id === duplicateSales.id)!;
    expect(session.pivotTables.dispatchFieldCommand({
      ...percentMeasure.settingsCommand!,
      caption: "% of Parent Row Total",
      displayFormat: undefined,
      valueCalculation: { kind: "percentOfParentRowTotal" },
    })).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures[2],
    ).toEqual({
      id: duplicateSales.id,
      sourceFieldId: salesField.id,
      caption: "% of Parent Row Total",
      summarizeBy: "sum",
      valueCalculation: { kind: "percentOfParentRowTotal" },
    });
    expect(cellValue(engine, destinationSheetId, 1, 3)).toBeCloseTo(0.4);
    expect(cellValue(engine, destinationSheetId, 2, 3)).toBeCloseTo(0.6);

    percentMeasure = session.pivotTables
      .getFieldListReadModel()!
      .areas.values.find((item) => item.id === duplicateSales.id)!;
    expect(session.pivotTables.dispatchFieldCommand({
      ...percentMeasure.settingsCommand!,
      caption: "% of Parent Column Total",
      displayFormat: undefined,
      valueCalculation: { kind: "percentOfParentColumnTotal" },
    })).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures[2],
    ).toEqual({
      id: duplicateSales.id,
      sourceFieldId: salesField.id,
      caption: "% of Parent Column Total",
      summarizeBy: "sum",
      valueCalculation: { kind: "percentOfParentColumnTotal" },
    });
    expect(cellValue(engine, destinationSheetId, 1, 3)).toBe(1);
    expect(cellValue(engine, destinationSheetId, 2, 3)).toBe(1);

    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures[2],
    ).toMatchObject({
      caption: "% of Parent Row Total",
      valueCalculation: { kind: "percentOfParentRowTotal" },
    });
    expect(cellValue(engine, destinationSheetId, 1, 3)).toBeCloseTo(0.4);
    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures[2],
    ).toMatchObject({
      caption: "% of Column Total",
      valueCalculation: { kind: "percentOfColumnTotal" },
    });
    expect(cellValue(engine, destinationSheetId, 1, 3)).toBeCloseTo(0.4);
    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures[2],
    ).toMatchObject({
      caption: "% of Row Total",
      valueCalculation: { kind: "percentOfRowTotal" },
    });
    expect(cellValue(engine, destinationSheetId, 1, 3)).toBe(1);
    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures[2],
    ).toMatchObject({
      caption: "% of Grand Total",
      valueCalculation: { kind: "percentOfGrandTotal" },
    });
    expect(cellValue(engine, destinationSheetId, 1, 3)).toBeCloseTo(0.4);
    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures[2],
    ).toEqual({
      id: duplicateSales.id,
      sourceFieldId: salesField.id,
      caption: "Sum of Sales2",
      summarizeBy: "sum",
    });
    expect(cellValue(engine, destinationSheetId, 1, 3)).toBe(20);
  });

  it("exposes and applies base-field value calculation settings", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let model = session.pivotTables.getFieldListReadModel()!;
    const salesField = model.fields.find((field) => field.name === "Sales")!;
    expect(session.pivotTables.dispatchFieldCommand(
      salesField.addCommands.find((option) => option.area === "values")!.command,
    )).toMatchObject({ ok: true, changed: true });

    model = session.pivotTables.getFieldListReadModel()!;
    const duplicateSales = model.areas.values.find(
      (item) => item.label === "Sum of Sales2",
    )!;
    const region = model.areas.rows[0]!;
    expect(duplicateSales.valueCalculation).toMatchObject({
      value: { kind: "normal" },
      selectedBaseItemKey: "previous",
      baseFields: [{
        fieldId: region.fieldId,
        label: "Region",
        items: [
          { label: "East", value: "East" },
          { label: "West", value: "West" },
        ],
      }],
    });

    expect(session.pivotTables.dispatchFieldCommand({
      ...duplicateSales.settingsCommand!,
      caption: "Difference From Previous",
      valueCalculation: {
        kind: "differenceFrom",
        baseFieldId: region.fieldId,
        baseItem: { kind: "previous" },
      },
    })).toMatchObject({ ok: true, changed: true });
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 3)).toBeNull();
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 3)).toBe(10);
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 3)).toBeNull();

    const differenceMeasure = session.pivotTables
      .getFieldListReadModel()!
      .areas.values.find((item) => item.id === duplicateSales.id)!;
    expect(differenceMeasure).toMatchObject({
      valueCalculation: {
        value: {
          kind: "differenceFrom",
          baseFieldId: region.fieldId,
          baseItem: { kind: "previous" },
        },
        selectedBaseItemKey: "previous",
      },
      settingsCommand: {
        valueCalculation: {
          kind: "differenceFrom",
          baseFieldId: region.fieldId,
          baseItem: { kind: "previous" },
        },
      },
    });
    expect(differenceMeasure.settingsCommand).not.toHaveProperty(
      "displayFormat",
    );

    const east = differenceMeasure.valueCalculation!.baseFields[0]!.items
      .find((item) => item.label === "East")!;
    expect(session.pivotTables.dispatchFieldCommand({
      ...differenceMeasure.settingsCommand!,
      caption: "Difference From East",
      valueCalculation: {
        kind: "differenceFrom",
        baseFieldId: region.fieldId,
        baseItem: { kind: "item", value: east.value },
      },
    })).toMatchObject({ ok: true, changed: true });
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 3)).toBe(0);
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 3)).toBe(10);

    const explicitDifferenceMeasure = session.pivotTables
      .getFieldListReadModel()!
      .areas.values.find((item) => item.id === duplicateSales.id)!;
    expect(session.pivotTables.dispatchFieldCommand({
      ...explicitDifferenceMeasure.settingsCommand!,
      caption: "% Difference From Previous",
      displayFormat: undefined,
      valueCalculation: {
        kind: "percentDifferenceFrom",
        baseFieldId: region.fieldId,
        baseItem: { kind: "previous" },
      },
    })).toMatchObject({ ok: true, changed: true });
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 3)).toBeNull();
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 3)).toBeCloseTo(0.5);
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 3)).toBeNull();
    expect(
      engine.getCellData(created.pivotTable.sheetId, 2, 3)
        ?.format?.displayFormat,
    ).toBe("0.00%");
    expect(
      session.pivotTables
        .getFieldListReadModel()!
        .areas.values.find((item) => item.id === duplicateSales.id),
    ).toMatchObject({
      valueCalculation: {
        value: {
          kind: "percentDifferenceFrom",
          baseFieldId: region.fieldId,
          baseItem: { kind: "previous" },
        },
        selectedBaseItemKey: "previous",
      },
      settingsCommand: {
        displayFormat: "0.00%",
        valueCalculation: {
          kind: "percentDifferenceFrom",
          baseFieldId: region.fieldId,
          baseItem: { kind: "previous" },
        },
      },
    });

    const percentDifferenceMeasure = session.pivotTables
      .getFieldListReadModel()!
      .areas.values.find((item) => item.id === duplicateSales.id)!;
    expect(session.pivotTables.dispatchFieldCommand({
      ...percentDifferenceMeasure.settingsCommand!,
      caption: "Running Total",
      displayFormat: undefined,
      valueCalculation: {
        kind: "runningTotal",
        baseFieldId: region.fieldId,
      },
    })).toMatchObject({ ok: true, changed: true });
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 3)).toBe(20);
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 3)).toBe(50);
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 3)).toBe(50);
    expect(
      engine.getCellData(created.pivotTable.sheetId, 2, 3)
        ?.format?.displayFormat,
    ).toBeUndefined();
    expect(
      session.pivotTables
        .getFieldListReadModel()!
        .areas.values.find((item) => item.id === duplicateSales.id),
    ).toMatchObject({
      valueCalculation: {
        value: {
          kind: "runningTotal",
          baseFieldId: region.fieldId,
        },
        selectedBaseItemKey: "previous",
      },
      settingsCommand: {
        valueCalculation: {
          kind: "runningTotal",
          baseFieldId: region.fieldId,
        },
      },
    });

    const runningMeasure = session.pivotTables
      .getFieldListReadModel()!
      .areas.values.find((item) => item.id === duplicateSales.id)!;
    expect(session.pivotTables.dispatchFieldCommand({
      ...runningMeasure.settingsCommand!,
      caption: "% Running Total",
      displayFormat: undefined,
      valueCalculation: {
        kind: "percentRunningTotal",
        baseFieldId: region.fieldId,
      },
    })).toMatchObject({ ok: true, changed: true });
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 3))
      .toBeCloseTo(0.4);
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 3))
      .toBeCloseTo(1);
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 3))
      .toBeCloseTo(1);
    expect(
      engine.getCellData(created.pivotTable.sheetId, 2, 3)
        ?.format?.displayFormat,
    ).toBe("0.00%");
    expect(
      session.pivotTables
        .getFieldListReadModel()!
        .areas.values.find((item) => item.id === duplicateSales.id),
    ).toMatchObject({
      valueCalculation: {
        value: {
          kind: "percentRunningTotal",
          baseFieldId: region.fieldId,
        },
        selectedBaseItemKey: "previous",
      },
      settingsCommand: {
        displayFormat: "0.00%",
        valueCalculation: {
          kind: "percentRunningTotal",
          baseFieldId: region.fieldId,
        },
      },
    });

    const percentRunningMeasure = session.pivotTables
      .getFieldListReadModel()!
      .areas.values.find((item) => item.id === duplicateSales.id)!;
    expect(session.pivotTables.dispatchFieldCommand({
      ...percentRunningMeasure.settingsCommand!,
      caption: "Rank Smallest to Largest",
      displayFormat: undefined,
      valueCalculation: {
        kind: "rankSmallestToLargest",
        baseFieldId: region.fieldId,
      },
    })).toMatchObject({ ok: true, changed: true });
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 3)).toBe(1);
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 3)).toBe(2);
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 3)).toBeNull();
    expect(
      engine.getCellData(created.pivotTable.sheetId, 2, 3)
        ?.format?.displayFormat,
    ).toBeUndefined();
    expect(
      session.pivotTables
        .getFieldListReadModel()!
        .areas.values.find((item) => item.id === duplicateSales.id),
    ).toMatchObject({
      valueCalculation: {
        value: {
          kind: "rankSmallestToLargest",
          baseFieldId: region.fieldId,
        },
        selectedBaseItemKey: "previous",
      },
      settingsCommand: {
        valueCalculation: {
          kind: "rankSmallestToLargest",
          baseFieldId: region.fieldId,
        },
      },
    });

    const rankSmallestMeasure = session.pivotTables
      .getFieldListReadModel()!
      .areas.values.find((item) => item.id === duplicateSales.id)!;
    expect(session.pivotTables.dispatchFieldCommand({
      ...rankSmallestMeasure.settingsCommand!,
      caption: "Rank Largest to Smallest",
      displayFormat: undefined,
      valueCalculation: {
        kind: "rankLargestToSmallest",
        baseFieldId: region.fieldId,
      },
    })).toMatchObject({ ok: true, changed: true });
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 3)).toBe(2);
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 3)).toBe(1);
    expect(cellValue(engine, created.pivotTable.sheetId, 3, 3)).toBeNull();
    expect(
      session.pivotTables
        .getFieldListReadModel()!
        .areas.values.find((item) => item.id === duplicateSales.id),
    ).toMatchObject({
      valueCalculation: {
        value: {
          kind: "rankLargestToSmallest",
          baseFieldId: region.fieldId,
        },
        selectedBaseItemKey: "previous",
      },
      settingsCommand: {
        valueCalculation: {
          kind: "rankLargestToSmallest",
          baseFieldId: region.fieldId,
        },
      },
    });

    session.undo();
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 3)).toBe(1);
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 3)).toBe(2);
    session.redo();
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 3)).toBe(2);
    expect(cellValue(engine, created.pivotTable.sheetId, 2, 3)).toBe(1);
  });

  it("keeps formula-backed dates out of Values and formats their filters semantically", () => {
    const datedRows = [
      ["Date", "Product", "Region", "Units", "Sales", "Raw Date"],
      ["=F2", "A", "East", "2", "20", "2026-01-01"],
      ["=F3", "B", "West", "3", "30", "2026-01-02"],
    ];
    datedRows.forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sourceSheetId, rowIndex, colIndex, value);
      });
    });
    engine.formatCells(sourceSheetId, [
      { row: 1, col: 0 },
      { row: 2, col: 0 },
    ], {
      displayFormat: "yyyy-mm-dd",
    });
    engine.setSettings({ dateOrderPreference: "ymd" });
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 4 });
    expect(engine.getCellData(sourceSheetId, 1, 0)?.source)
      .toEqual({ kind: "formula" });

    const insertModel = session.pivotTables.getInsertReadModel();
    expect(insertModel.fields).toMatchObject([
      {
        kind: "date",
        name: "Date",
        isNumeric: false,
        defaultAreas: [],
      },
      {
        kind: "text",
        name: "Product",
        isNumeric: false,
        defaultAreas: [],
      },
      {
        kind: "text",
        name: "Region",
        isNumeric: false,
        defaultAreas: [],
      },
      {
        kind: "number",
        name: "Units",
        isNumeric: true,
        defaultAreas: [],
      },
      {
        kind: "number",
        name: "Sales",
        isNumeric: true,
        defaultAreas: [],
      },
    ]);

    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    expect(created.pivotTable.definition.measures.map(
      (measure) => measure.caption,
    )).toEqual(["Sum of Units", "Sum of Sales"]);
    expect(
      engine.getCellData(created.pivotTable.sheetId, 1, 0)?.source,
    ).toEqual({
      kind: "temporal",
      temporalKind: "date",
    });

    let model = session.pivotTables.getFieldListReadModel()!;
    const dateField = model.fields.find((field) => field.name === "Date")!;
    const dateRow = model.areas.rows.find(
      (item) => item.fieldId === dateField.id,
    )!;
    const moveToFilters = dateRow.moveCommands.find(
      (option) => option.area === "filters",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(moveToFilters))
      .toMatchObject({ ok: true, changed: true });

    model = session.pivotTables.getFieldListReadModel()!;
    expect(
      model.areas.filters[0]!.filter!.members.map((member) => member.label),
    ).toEqual(["2026-01-01", "2026-01-02"]);
  });

  it("groups numeric axes into durable intervals with validation and undo", () => {
    [
      ["Amount", "Sales"],
      ["-5", "10"],
      ["0", "20"],
      ["9.5", "30"],
      ["10", "40"],
      ["19.99", "50"],
      ["20", "60"],
      ["30", "70"],
      ["35", "80"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sourceSheetId, rowIndex, colIndex, value);
      });
    });
    session.selection.setRange({ row: 0, col: 0 }, { row: 8, col: 1 });

    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let model = session.pivotTables.getFieldListReadModel()!;
    const amountField = model.fields.find((field) => field.name === "Amount")!;
    const addToRows = amountField.addCommands.find(
      (option) => option.area === "rows",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(addToRows))
      .toMatchObject({ ok: true, changed: true });

    model = session.pivotTables.getFieldListReadModel()!;
    let amountRow = model.areas.rows.find(
      (item) => item.fieldId === amountField.id,
    )!;
    expect(amountRow.numericGrouping).toMatchObject({
      isActive: false,
      start: "-5",
      end: "35",
      step: "5",
    });

    expect(session.pivotTables.dispatchFieldCommand({
      ...amountRow.numericGrouping!.applyCommand,
      start: "0",
      end: "30",
      step: "10",
    })).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.numericGroupings,
    ).toEqual([{
      fieldId: amountField.id,
      start: { kind: "number", value: 0 },
      end: { kind: "number", value: 30 },
      step: { kind: "number", value: 10 },
    }]);

    const resultState = engine.getPivotTableResultState(created.pivotTable.id)!;
    expect(
      resultState.sourceFields?.[resultState.sourceFields.length - 1],
    ).toMatchObject({
      name: "Amount Groups",
      numericGrouping: {
        sourceFieldId: amountField.id,
      },
    });
    expect(resultState.result?.rowTree.map((group) => group.value)).toEqual([
      "<0",
      "0–<10",
      "10–<20",
      "20–30",
      ">30",
    ]);

    model = session.pivotTables.getFieldListReadModel()!;
    amountRow = model.areas.rows.find(
      (item) => item.fieldId === amountField.id,
    )!;
    expect(amountRow.numericGrouping).toMatchObject({
      isActive: true,
      start: "0",
      end: "30",
      step: "10",
    });
    expect(amountRow.sortOptions?.[0]?.command).toMatchObject({
      kind: "clearPivotTableFieldSort",
      fieldId: getPivotNumericGroupingFieldId(amountField.id),
    });
    const salesMeasure = model.areas.values.find(
      (item) => item.label === "Sum of Sales",
    )!;
    expect(salesMeasure.valueCalculation?.baseFields.map(
      (field) => ({ fieldId: field.fieldId, label: field.label }),
    )).toEqual([{
      fieldId: getPivotNumericGroupingFieldId(amountField.id),
      label: "Amount Groups",
    }]);
    expect(session.pivotTables.dispatchFieldCommand({
      ...salesMeasure.settingsCommand!,
      valueCalculation: {
        kind: "runningTotal",
        baseFieldId: getPivotNumericGroupingFieldId(amountField.id),
      },
    })).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures
        .find((measure) => measure.id === salesMeasure.id)
        ?.valueCalculation,
    ).toEqual({
      kind: "runningTotal",
      baseFieldId: getPivotNumericGroupingFieldId(amountField.id),
    });
    session.undo();

    expect(session.pivotTables.dispatchFieldCommand({
      ...amountRow.numericGrouping!.applyCommand,
      start: "30",
      end: "0",
      step: "10",
    })).toEqual({ ok: false, code: "invalidNumericGrouping" });

    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.numericGroupings,
    ).toEqual([]);
    session.redo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.numericGroupings,
    ).toHaveLength(1);

    model = session.pivotTables.getFieldListReadModel()!;
    amountRow = model.areas.rows.find(
      (item) => item.fieldId === amountField.id,
    )!;
    const groupedSalesMeasure = model.areas.values.find(
      (item) => item.label === "Sum of Sales",
    )!;
    const zeroBucket = groupedSalesMeasure.valueCalculation!.baseFields[0]!
      .items.find((item) => item.label === "0–<10")!;
    expect(session.pivotTables.dispatchFieldCommand({
      ...groupedSalesMeasure.settingsCommand!,
      valueCalculation: {
        kind: "differenceFrom",
        baseFieldId: getPivotNumericGroupingFieldId(amountField.id),
        baseItem: { kind: "item", value: zeroBucket.value },
      },
    })).toMatchObject({ ok: true, changed: true });
    model = session.pivotTables.getFieldListReadModel()!;
    amountRow = model.areas.rows.find(
      (item) => item.fieldId === amountField.id,
    )!;
    expect(session.pivotTables.dispatchFieldCommand(
      amountRow.numericGrouping!.clearCommand,
    )).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.numericGroupings,
    ).toEqual([]);
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures
        .find((measure) => measure.id === groupedSalesMeasure.id)
        ?.valueCalculation,
    ).toBeUndefined();
  });

  it("retains effective grouped-axis features when an unrelated axis is removed", () => {
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let model = session.pivotTables.getFieldListReadModel()!;
    const unitsField = model.fields.find((field) => field.name === "Units")!;
    expect(session.pivotTables.dispatchFieldCommand(
      unitsField.addCommands.find((option) => option.area === "rows")!.command,
    )).toMatchObject({ ok: true, changed: true });
    model = session.pivotTables.getFieldListReadModel()!;
    let unitsRow = model.areas.rows.find(
      (item) => item.fieldId === unitsField.id,
    )!;
    expect(session.pivotTables.dispatchFieldCommand({
      ...unitsRow.numericGrouping!.applyCommand,
      start: "0",
      end: "5",
      step: "1",
    })).toMatchObject({ ok: true, changed: true });

    const groupedFieldId = getPivotNumericGroupingFieldId(unitsField.id);
    const commands = [
      {
        kind: "setPivotTableFieldSort",
        pivotTableId: created.pivotTable.id,
        fieldId: groupedFieldId,
        direction: "descending",
        by: { kind: "label" },
      },
      {
        kind: "setPivotTableFieldSubtotal",
        pivotTableId: created.pivotTable.id,
        fieldId: groupedFieldId,
        mode: "automatic",
      },
      {
        kind: "setPivotTableFieldShowItemsWithNoData",
        pivotTableId: created.pivotTable.id,
        fieldId: groupedFieldId,
        value: true,
      },
      {
        kind: "setPivotTableFieldLabelFilter",
        pivotTableId: created.pivotTable.id,
        fieldId: groupedFieldId,
        operator: "contains",
        value: "2",
      },
    ] as const;
    for (const command of commands) {
      expect(session.pivotTables.dispatchFieldCommand(command))
        .toMatchObject({ ok: true, changed: true });
    }

    model = session.pivotTables.getFieldListReadModel()!;
    const salesMeasure = model.areas.values.find(
      (item) => item.label === "Sum of Sales",
    )!;
    expect(session.pivotTables.dispatchFieldCommand({
      ...salesMeasure.settingsCommand!,
      valueCalculation: {
        kind: "runningTotal",
        baseFieldId: groupedFieldId,
      },
    })).toMatchObject({ ok: true, changed: true });

    model = session.pivotTables.getFieldListReadModel()!;
    const regionRow = model.areas.rows.find(
      (item) => item.label === "Region",
    )!;
    expect(session.pivotTables.dispatchFieldCommand(regionRow.removeCommand))
      .toMatchObject({ ok: true, changed: true });

    const definition = engine.getPivotTable(created.pivotTable.id)!.definition;
    expect(definition.numericGroupings).toHaveLength(1);
    expect(definition.sort).toMatchObject([{ fieldId: groupedFieldId }]);
    expect(definition.subtotals).toMatchObject([{ fieldId: groupedFieldId }]);
    expect(definition.showItemsWithNoDataFieldIds).toContain(groupedFieldId);
    expect(definition.filters).toMatchObject([{ fieldId: groupedFieldId }]);
    expect(definition.measures.find((measure) => (
      measure.id === salesMeasure.id
    ))?.valueCalculation).toEqual({
      kind: "runningTotal",
      baseFieldId: groupedFieldId,
    });
  });

  it("groups selected PivotTable members from the grid context menu", async () => {
    [
      ["Region", "Sales"],
      ["East", "10"],
      ["North", "20"],
      ["South", "30"],
      ["West", "40"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sourceSheetId, rowIndex, colIndex, value);
      });
    });
    session.selection.setRange({ row: 0, col: 0 }, { row: 4, col: 1 });

    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    session.selection.setRange({ row: 1, col: 0 }, { row: 2, col: 0 });
    const grouping = session.pivotTables.getManualGroupingReadModel();
    expect(grouping).toMatchObject({
      groupCommand: {
        kind: "groupPivotTableItems",
        pivotTableId: created.pivotTable.id,
        fieldId: `${created.source.id}:field:1`,
        groupId: `${created.source.id}:field:1:manual-group:1`,
        name: "Group1",
        items: ["East", "North"],
      },
    });
    const contextMenu = session.gridContextMenu.getModel("cell");
    expect(contextMenu.sections.find((section) => section.kind === "pivot")?.items)
      .toEqual(expect.arrayContaining([
        expect.objectContaining({
          kind: "groupPivotTableItems",
          enabled: true,
        }),
      ]));
    expect(contextMenu.dispatchCommand(grouping!.groupCommand!)).toBe(true);

    await vi.waitFor(() => {
      expect(
        engine.getPivotTable(created.pivotTable.id)?.definition.manualGroupings,
      ).toHaveLength(1);
    });
    expect(
      engine.getPivotTableResultState(created.pivotTable.id)
        ?.result?.rowTree.map((member) => member.value),
    ).toEqual([
      getPivotManualGroupingMemberValue(
        `${created.source.id}:field:1:manual-group:1`,
      ),
      "South",
      "West",
    ]);
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 0)).toBe("Group1");
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 1)).toBe(30);

    const originalGroupMemberId = engine
      .getPivotTableResultState(created.pivotTable.id)
      ?.result?.rowTree[0]?.id;
    let fieldList = session.pivotTables.getFieldListReadModel()!;
    let regionRow = fieldList.areas.rows.find(
      (item) => item.fieldId === `${created.source.id}:field:1`,
    )!;
    const groupedFieldId = getPivotManualGroupingFieldId(
      `${created.source.id}:field:1`,
    );
    expect(regionRow.itemFilter?.members.map((member) => member.label))
      .toEqual(["Group1", "South", "West"]);
    expect(regionRow.itemFilter?.applyCommand).toMatchObject({
      fieldId: groupedFieldId,
    });
    const groupMemberKey = regionRow.itemFilter!.members.find(
      (member) => member.label === "Group1",
    )!.key;
    expect(session.pivotTables.dispatchFieldCommand({
      ...regionRow.itemFilter!.applyCommand,
      selectedMemberKeys: [groupMemberKey],
    })).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.filters,
    ).toEqual([{
      id: expect.any(String),
      kind: "axisItems",
      fieldId: groupedFieldId,
      mode: "include",
      items: [
        getPivotManualGroupingMemberValue(
          `${created.source.id}:field:1:manual-group:1`,
        ),
      ],
    }]);
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 0)).toBe("Group1");
    expect(cellValue(engine, created.pivotTable.sheetId, 1, 1)).toBe(30);
    expect(session.pivotTables.dispatchFieldCommand(
      regionRow.itemFilter!.clearCommand,
    )).toMatchObject({ ok: true, changed: true });
    fieldList = session.pivotTables.getFieldListReadModel()!;
    regionRow = fieldList.areas.rows.find(
      (item) => item.fieldId === `${created.source.id}:field:1`,
    )!;
    expect(regionRow.manualGrouping).toMatchObject({
      fieldName: "Region Groups",
      groups: [{
        id: `${created.source.id}:field:1:manual-group:1`,
        name: "Group1",
        itemLabels: ["East", "North"],
      }],
      applyCommand: {
        kind: "configurePivotTableManualGrouping",
      },
    });
    expect(await session.pivotTables.dispatchCommand({
      ...regionRow.manualGrouping!.applyCommand,
    })).toMatchObject({ ok: true, changed: false });
    expect(await session.pivotTables.dispatchCommand({
      ...regionRow.manualGrouping!.applyCommand,
      groups: [{
        id: `${created.source.id}:field:1:manual-group:1`,
        name: "West",
      }],
    })).toEqual({ ok: false, code: "invalidGrouping" });
    expect(await session.pivotTables.dispatchCommand({
      ...regionRow.manualGrouping!.applyCommand,
      fieldName: "Territories",
      groups: [{
        id: `${created.source.id}:field:1:manual-group:1`,
        name: "Atlantic",
      }],
    })).toMatchObject({ ok: true, changed: true });

    await vi.waitFor(() => {
      expect(
        engine.getPivotTable(created.pivotTable.id)?.definition.manualGroupings,
      ).toEqual([{
        fieldId: `${created.source.id}:field:1`,
        fieldName: "Territories",
        groups: [{
          id: `${created.source.id}:field:1:manual-group:1`,
          name: "Atlantic",
          items: ["East", "North"],
        }],
      }]);
      expect(
        engine.getPivotTableResultState(created.pivotTable.id)
          ?.result?.rowTree[0],
      ).toMatchObject({
        id: originalGroupMemberId,
        value: getPivotManualGroupingMemberValue(
          `${created.source.id}:field:1:manual-group:1`,
        ),
      });
      expect(cellValue(engine, created.pivotTable.sheetId, 0, 0))
        .toBe("Territories");
    });

    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)
        ?.definition.manualGroupings[0],
    ).toMatchObject({
      fieldName: "Region Groups",
      groups: [{ name: "Group1" }],
    });
    session.redo();
    expect(
      engine.getPivotTable(created.pivotTable.id)
        ?.definition.manualGroupings[0],
    ).toMatchObject({
      fieldName: "Territories",
      groups: [{ name: "Atlantic" }],
    });

    fieldList = session.pivotTables.getFieldListReadModel()!;
    const groupedSales = fieldList.areas.values.find(
      (item) => item.label === "Sum of Sales",
    )!;
    const atlantic = groupedSales.valueCalculation!.baseFields[0]!.items.find(
      (item) => item.label === "Atlantic",
    )!;
    expect(session.pivotTables.dispatchFieldCommand({
      ...groupedSales.settingsCommand!,
      valueCalculation: {
        kind: "differenceFrom",
        baseFieldId: groupedFieldId,
        baseItem: { kind: "item", value: atlantic.value },
      },
    })).toMatchObject({ ok: true, changed: true });

    session.selection.setActiveCell({ row: 1, col: 0 });
    const ungrouping = session.pivotTables.getManualGroupingReadModel();
    expect(ungrouping).toMatchObject({
      ungroupCommand: {
        kind: "ungroupPivotTableItems",
        groupIds: [`${created.source.id}:field:1:manual-group:1`],
      },
    });
    expect(
      session.gridContextMenu.getModel("cell").sections.find(
        (section) => section.kind === "pivot",
      )?.items,
    ).toEqual(expect.arrayContaining([
      expect.objectContaining({
        kind: "ungroupPivotTableItems",
        enabled: true,
      }),
    ]));
    expect(
      session.gridContextMenu
        .getModel("cell")
        .dispatchCommand(ungrouping!.ungroupCommand!),
    ).toBe(true);

    await vi.waitFor(() => {
      expect(
        engine.getPivotTable(created.pivotTable.id)?.definition.manualGroupings,
      ).toEqual([]);
    });
    expect(
      engine.getPivotTableResultState(created.pivotTable.id)
        ?.result?.rowTree.map((member) => member.value),
    ).toEqual(["East", "North", "South", "West"]);
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures
        .find((measure) => measure.id === groupedSales.id)
        ?.valueCalculation,
    ).toBeUndefined();

    session.undo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.manualGroupings,
    ).toMatchObject([{
      fieldName: "Territories",
      groups: [{ name: "Atlantic" }],
    }]);
    session.redo();
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.manualGroupings,
    ).toEqual([]);
  });

  it("groups date axes into durable calendar hierarchies with undo and redo", () => {
    [
      ["Date", "Sales"],
      [String(buildDateSerial(2024, 1, 5)), "10"],
      [String(buildDateSerial(2024, 3, 15)), "20"],
      [String(buildDateSerial(2025, 1, 10)), "30"],
      [String(buildDateSerial(2025, 4, 2)), "40"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sourceSheetId, rowIndex, colIndex, value);
      });
    });
    engine.formatCells(sourceSheetId, [
      { row: 1, col: 0 },
      { row: 2, col: 0 },
      { row: 3, col: 0 },
      { row: 4, col: 0 },
    ], {
      displayFormat: "yyyy-mm-dd",
    });
    session.selection.setRange({ row: 0, col: 0 }, { row: 4, col: 1 });

    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let model = session.pivotTables.getFieldListReadModel()!;
    const dateField = model.fields.find((field) => field.name === "Date")!;
    let dateRow = model.areas.rows.find(
      (item) => item.fieldId === dateField.id,
    )!;
    expect(dateRow.dateGrouping?.presetId).toBe("none");
    expect(dateRow.dateGrouping?.options.slice(0, 4)).toMatchObject([
        { id: "none", levels: [] },
        { id: "years", levels: ["year"] },
        { id: "quarters", levels: ["quarter"] },
        { id: "months", levels: ["month"] },
    ]);

    const groupCommand = dateRow.dateGrouping!.options.find(
      (option) => option.id === "yearsQuartersMonths",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(groupCommand))
      .toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.dateGroupings)
      .toEqual([{
        fieldId: dateField.id,
        levels: ["year", "quarter", "month"],
      }]);

    const resultState = engine.getPivotTableResultState(created.pivotTable.id)!;
    expect(resultState.sourceFields?.slice(-3)).toMatchObject([
      { name: "Years", dateGrouping: { level: "year" } },
      { name: "Quarters", dateGrouping: { level: "quarter" } },
      { name: "Months", dateGrouping: { level: "month" } },
    ]);
    expect(resultState.result?.rowTree.map((year) => ({
      value: year.value,
      quarters: year.children.map((quarter) => quarter.value),
    }))).toEqual([
      { value: "2024", quarters: ["Q1"] },
      { value: "2025", quarters: ["Q1", "Q2"] },
    ]);

    model = session.pivotTables.getFieldListReadModel()!;
    dateRow = model.areas.rows.find((item) => item.fieldId === dateField.id)!;
    expect(dateRow.dateGrouping?.presetId).toBe("yearsQuartersMonths");
    expect(dateRow.sortOptions).toBeUndefined();
    expect(model.areas.values[0]?.valueCalculation?.baseFields.map(
      (field) => ({ fieldId: field.fieldId, label: field.label }),
    )).toEqual([
      {
        fieldId: getPivotDateGroupingFieldId(dateField.id, "year"),
        label: "Years",
      },
      {
        fieldId: getPivotDateGroupingFieldId(dateField.id, "quarter"),
        label: "Quarters",
      },
      {
        fieldId: getPivotDateGroupingFieldId(dateField.id, "month"),
        label: "Months",
      },
    ]);

    session.undo();
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.dateGroupings)
      .toEqual([]);
    session.redo();
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.dateGroupings)
      .toEqual([{
        fieldId: dateField.id,
        levels: ["year", "quarter", "month"],
      }]);

    expect(session.pivotTables.dispatchFieldCommand({
      kind: "setPivotTableFieldDateGrouping",
      pivotTableId: created.pivotTable.id,
      fieldId: "pivot-source-1:field:2",
      levels: ["year"],
    })).toEqual({ ok: false, code: "invalidDateGrouping" });

    model = session.pivotTables.getFieldListReadModel()!;
    const salesMeasure = model.areas.values.find(
      (item) => item.label === "Sum of Sales",
    )!;
    const monthBaseField = salesMeasure.valueCalculation!.baseFields.find(
      (field) => field.fieldId === getPivotDateGroupingFieldId(
        dateField.id,
        "month",
      ),
    )!;
    const january = monthBaseField.items.find(
      (item) => item.label === "January",
    )!;
    expect(session.pivotTables.dispatchFieldCommand({
      ...salesMeasure.settingsCommand!,
      valueCalculation: {
        kind: "differenceFrom",
        baseFieldId: monthBaseField.fieldId,
        baseItem: { kind: "item", value: january.value },
      },
    })).toMatchObject({ ok: true, changed: true });
    expect(session.pivotTables.dispatchFieldCommand({
      kind: "setPivotTableFieldDateGrouping",
      pivotTableId: created.pivotTable.id,
      fieldId: dateField.id,
      levels: [],
    })).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTable(created.pivotTable.id)?.definition.measures
        .find((measure) => measure.id === salesMeasure.id)
        ?.valueCalculation,
    ).toBeUndefined();
    expect(session.pivotTables.dispatchFieldCommand(groupCommand))
      .toMatchObject({ ok: true, changed: true });

    expect(session.pivotTables.dispatchFieldCommand({
      kind: "movePivotTableField",
      pivotTableId: created.pivotTable.id,
      itemId: dateField.id,
      fromArea: "rows",
      toArea: "filters",
    })).toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.dateGroupings)
      .toEqual([]);
  });

  it("returns only semantic cells inside requested grid windows", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    const resolveSource = vi.spyOn(engine, "resolvePivotSource");
    const model = session.pivotTables.getGridOverlayReadModel({
      windows: [{
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 1, col: 2 },
      }, {
        topLeft: { row: 1, col: 2 },
        bottomRight: { row: 1, col: 2 },
      }],
    });
    expect(resolveSource).not.toHaveBeenCalled();
    resolveSource.mockRestore();

    expect(model?.cells.map((cell) => cell.coord)).toEqual([
      { row: 1, col: 1 },
      { row: 1, col: 2 },
    ]);
    expect(model?.headers).toEqual([]);
    expect(model?.bounds).toEqual({
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 2 },
    });
  });

  it("labels grid filters from the cached result schema", () => {
    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let model = session.pivotTables.getFieldListReadModel()!;
    const region = model.fields.find((field) => field.name === "Region")!;
    const addFilter = region.addCommands.find(
      (option) => option.area === "filters",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(addFilter))
      .toMatchObject({ ok: true, changed: true });
    expect(session.pivotTables.getGridOverlayReadModel()?.filters[0]?.label)
      .toBe("Region");

    engine.setCellInput(sourceSheetId, 0, 0, "Area");
    expect(session.pivotTables.getGridOverlayReadModel()?.filters[0]?.label)
      .toBe("Region");
    expect(engine.refreshPivotTable(created.pivotTable.id).ok).toBe(true);

    const resolveSource = vi.spyOn(engine, "resolvePivotSource");
    model = session.pivotTables.getFieldListReadModel()!;
    expect(model.areas.filters[0]?.label).toBe("Area");
    resolveSource.mockClear();
    expect(session.pivotTables.getGridOverlayReadModel()?.filters[0]?.label)
      .toBe("Area");
    expect(resolveSource).not.toHaveBeenCalled();
    resolveSource.mockRestore();
  });

  it("builds member options and applies undoable PivotTable filter selections", () => {
    engine.setCellInput(sourceSheetId, 3, 0, "East");
    engine.setCellInput(sourceSheetId, 3, 1, "4");
    engine.setCellInput(sourceSheetId, 3, 2, "40");
    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 2 });

    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;

    let model = session.pivotTables.getFieldListReadModel()!;
    const regionField = model.fields.find((field) => field.name === "Region")!;
    const addRegionFilter = regionField.addCommands.find(
      (option) => option.area === "filters",
    )!.command;
    expect(session.pivotTables.dispatchFieldCommand(addRegionFilter))
      .toMatchObject({ ok: true, changed: true });

    model = session.pivotTables.getFieldListReadModel()!;
    const regionFilter = model.areas.filters[0]!.filter!;
    expect(regionFilter).toMatchObject({
      isActive: false,
      members: [
        { label: "East", count: 2, isBlank: false },
        { label: "West", count: 1, isBlank: false },
      ],
    });
    expect(regionFilter.selectedMemberKeys).toEqual(
      regionFilter.members.map((member) => member.key),
    );
    const gridFilterTarget = {
      fieldId: regionField.id,
      filterId: model.areas.filters[0]!.id,
      pivotTableId: created.pivotTable.id,
    };
    expect(session.pivotTables.setActiveGridFilterMenuTarget({
      ...gridFilterTarget,
      filterId: "missing-filter",
    })).toBe(false);
    expect(session.pivotTables.getActiveGridFilterMenuTarget()).toBeNull();
    expect(
      session.pivotTables.setActiveGridFilterMenuTarget(gridFilterTarget),
    ).toBe(true);
    expect(session.pivotTables.getActiveGridFilterMenuReadModel())
      .toMatchObject({
        fieldLabel: "Region",
        filter: {
          members: [
            { label: "East", count: 2 },
            { label: "West", count: 1 },
          ],
        },
        target: gridFilterTarget,
      });
    const returnedTarget =
      session.pivotTables.getActiveGridFilterMenuTarget()!;
    returnedTarget.filterId = "mutated";
    expect(session.pivotTables.getActiveGridFilterMenuTarget())
      .toEqual(gridFilterTarget);
    session.pivotTables.clearActiveGridFilterMenuTarget();
    expect(session.pivotTables.getActiveGridFilterMenuReadModel()).toBeNull();

    const eastKey = regionFilter.members.find(
      (member) => member.label === "East",
    )!.key;
    expect(
      session.pivotTables.dispatchFieldCommand({
        ...regionFilter.applyCommand,
        selectedMemberKeys: [eastKey],
      }),
    ).toMatchObject({ ok: true, changed: true });
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters[0])
      .toMatchObject({
        mode: "include",
        items: ["East"],
      });
    expect(
      engine.getPivotTableResultState(created.pivotTable.id)
        ?.result?.includedRecordCount,
    ).toBe(2);
    expect(
      engine.getPivotTableResultState(created.pivotTable.id)?.result?.cells.some(
        (cell) => (
          cell.coordinates.measureId === "pivot-source-1:measure:2"
          && isNumericValue(cell.value)
          && numericToApproxNumber(cell.value) === 60
        ),
      ),
    ).toBe(true);

    model = session.pivotTables.getFieldListReadModel()!;
    expect(model.areas.filters[0]!.filter).toMatchObject({
      isActive: true,
      selectedMemberKeys: [eastKey],
    });
    const resolveSource = vi.spyOn(engine, "resolvePivotSource");
    expect(session.pivotTables.getGridOverlayReadModel()?.filters).toEqual([{
      fieldId: regionField.id,
      filterId: model.areas.filters[0]!.id,
      isActive: true,
      label: "Region",
    }]);
    expect(resolveSource).not.toHaveBeenCalled();
    resolveSource.mockRestore();

    session.undo();
    expect(
      engine.getPivotTableResultState(created.pivotTable.id)
        ?.result?.includedRecordCount,
    ).toBe(3);
    session.redo();
    expect(
      engine.getPivotTableResultState(created.pivotTable.id)
        ?.result?.includedRecordCount,
    ).toBe(2);

    model = session.pivotTables.getFieldListReadModel()!;
    expect(
      session.pivotTables.dispatchFieldCommand(
        model.areas.filters[0]!.filter!.clearCommand,
      ),
    ).toMatchObject({ ok: true, changed: true });
    expect(
      engine.getPivotTableResultState(created.pivotTable.id)
        ?.result?.includedRecordCount,
    ).toBe(3);

    model = session.pivotTables.getFieldListReadModel()!;
    const clearedFilter = model.areas.filters[0]!.filter!;
    expect(
      session.pivotTables.dispatchFieldCommand({
        ...clearedFilter.applyCommand,
        selectedMemberKeys: [],
      }),
    ).toEqual({ ok: false, code: "invalidFilterSelection" });
    expect(
      session.pivotTables.dispatchFieldCommand({
        ...clearedFilter.applyCommand,
        selectedMemberKeys: ["missing-member"],
      }),
    ).toEqual({ ok: false, code: "invalidFilterSelection" });
  });

  it("rejects malformed and stale PivotTable field commands", () => {
    expect(session.pivotTables.dispatchFieldCommand({ kind: "nope" })).toEqual({
      ok: false,
      code: "invalidCommand",
    });
    expect(
      session.pivotTables.dispatchFieldCommand({
        kind: "addPivotTableField",
        pivotTableId: "missing",
        fieldId: "field",
        area: "rows",
      }),
    ).toEqual({ ok: false, code: "missingPivotTable" });

    const created = createAutomaticPivot(session);
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    expect(
      session.pivotTables.dispatchFieldCommand({
        kind: "removePivotTableField",
        pivotTableId: created.pivotTable.id,
        itemId: "missing",
        area: "rows",
      }),
    ).toEqual({ ok: false, code: "missingItem" });
  });

  it("expands a small destination sheet to fit an automatic PivotTable", () => {
    ({ engine, session } = createHarness(3, 3));
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });

    const result = createAutomaticPivot(session);

    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const destinationSheetId = result.pivotTable.sheetId;
    expect(engine.getPivotTableResultState(result.pivotTable.id)?.region?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 2 },
    });
    expect(engine.getSheetGridSize(sourceSheetId)).toEqual({ rows: 3, cols: 3 });
    expect(engine.getSheetGridSize(destinationSheetId)).toEqual({ rows: 4, cols: 3 });
    expect(session.getState().undoStack).toHaveLength(1);
  });

  it("reports invalid and empty authoring selections without mutating the workbook", () => {
    expect(session.pivotTables.dispatchCreateCommand({
      kind: "createPivotTableFromSelection",
      destination: { kind: "newSheet" },
      initialFieldPlacement: "invalid",
    })).toEqual({
      ok: false,
      code: "invalidSelection",
    });
    session.selection.addRange({ row: 4, col: 4 });
    expect(session.pivotTables.getInsertReadModel()).toEqual({
      canCreate: false,
      destination: { kind: "newSheet" },
      destinationSheets: [
        { id: sourceSheetId, name: "Sheet1" },
      ],
      source: null,
      fields: [],
      errorCode: "invalidSelection",
    });

    const { engine: emptyEngine, session: emptySession } = createHarness();
    expect(createAutomaticPivot(emptySession)).toEqual({
      ok: false,
      code: "emptySource",
    });
    expect(emptyEngine.getPivotSources()).toEqual({});
    expect(emptyEngine.getPivotTables()).toEqual({});
  });

  it("returns cloned generated-cell semantics from the workbook boundary", () => {
    const result = createAutomaticPivot(session);
    expect(result.ok).toBe(true);
    if (!result.ok) return;

    const first = engine.getPivotGeneratedCell(result.pivotTable.sheetId, 0, 0);
    expect(first).toMatchObject({
      pivotTableId: result.pivotTable.id,
      cell: {
        role: "rowFieldHeader",
        fieldId: "pivot-source-1:field:1",
      },
      region: {
        anchor: { row: 0, col: 0 },
      },
    });
    first!.region.anchor.row = 99;
    first!.cell.offset.row = 99;

    expect(engine.getPivotGeneratedCell(result.pivotTable.sheetId, 0, 0)).toMatchObject({
      cell: { offset: { row: 0, col: 0 } },
      region: { anchor: { row: 0, col: 0 } },
    });
  });
});
