import {expect, it, vi} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime, prepareWorkbookLoad} from "../index";
import {planDocumentFormulaCalculation} from "../prepare-document-formula-calculation";
import {createFormulaEnvironment} from "../formula-environment";
import {createCommandBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";
import {exportWorkbookDocument} from "../export-workbook-document";
import {CellStoreBuilder} from "../internal/cell-store-builder";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {PackedGraphCodec} from "../internal/packed-graph";
import {ownData} from "../internal/owned-data";
import {readStoredCell} from "../internal/cell-store";
import {FormulaProgramCompiler} from "../internal/formula-program-compiler";
import {InitialCalculatedProjection} from "../internal/initial-calculated-projection";
import * as feeds from "../internal/document-formula-feed";
import * as formulaOrder from "../features/formula-order";
import * as nameDependencies from "../features/name-dependencies";
import * as programRoots from "../internal/stored-program-root";
import * as programStorage from "../internal/stored-formula-program";
import {createDocumentFormulaFeed, documentFormulaSources, releaseDocumentFormulaFeed} from "../internal/document-formula-feed";
import type {AuthoredCell, CalculatedCell} from "../model/workbook";

const sheetId = "sheet-1", limits = DEFAULT_CALCULATION_LIMITS;
const budget = () => createCommandBudget(limits);
function finish<T, Yield, Next>(plan: Generator<Yield, T, Next>): T {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}

it.each(["sparse", "dense", "mixed"])("reconstructs %s field feeds with literal metadata and sparse saved blanks across 64-row boundaries", shape => {
  const runtime = new WorkbookRuntime({rows: 196, cols: 3}, () => {}), base = runtime.read().state;
  try {
    const authored = new CellStoreBuilder<AuthoredCell>(new PackedCellCodec()), saved = new CellStoreBuilder<CalculatedCell>(new PackedCellCodec());
    const rows = shape === "sparse" ? [0, 31, 32, 63, 64, 127, 128, 194] : Array.from({length: 195}, (_, row) => row);
    for (const row of rows) {
      authored.add(row, 0, {content: {kind: "literal", input: "12.50%", value: {kind: "number", value: 0.125},
        source: {kind: "number", fractionDigits: 2, isPercent: true}}, format: {bold: true}, note: {author: "Author", text: `kept ${row}`}});
      authored.add(row, 1, {content: {kind: "formula", formula: `=$A${row + 1}+$A$1+A${row + 1}`}});
    }
    if (shape === "mixed") {
      authored.add(31, 2, {content: {kind: "literal", input: "", value: null}, format: {italic: true}});
      authored.add(32, 2, {content: {kind: "literal", input: "", value: null}, note: {author: "A", text: "saved blank"}});
      saved.add(32, 2, {value: null});
      authored.add(63, 2, {content: {kind: "literal", input: "FALSE", value: false}});
      authored.add(64, 2, {content: {kind: "literal", input: "text", value: "text"}});
      authored.add(127, 2, {content: {kind: "literal", input: "error", value: {kind: "error", type: ErrorType.REF, message: ""}}});
      authored.add(128, 2, {content: {kind: "formula", formula: "=C128"}});
    }
    const cells = finish(authored.planFinish()), candidate = ownData({...base,
      document: {...base.document, sheets: {[sheetId]: {...base.document.sheets[sheetId], cells}}},
      calculation: {...base.calculation, cells: {[sheetId]: finish(saved.planFinish())}}});
    const result = finish(planDocumentFormulaCalculation(candidate, createFormulaEnvironment([]), limits, budget()));
    if (result.status !== "prepared") throw Error(`Unexpected ${result.status}`);
    expect(result.state.document.sheets[sheetId].cells).toBe(cells);
    const exported = exportWorkbookDocument(result.state, budget());
    expect(exported.sheets[sheetId].cells).toHaveLength(rows.length * 2 + (shape === "mixed" ? 6 : 0));
    for (const row of rows) {
      expect(readStoredCell(result.state.calculation.cells[sheetId], row, 1)).toEqual({present: true, value: {value: {kind: "number", value: 0.375}}});
      expect(readStoredCell(result.state.calculation.formulaEvaluations[sheetId], row, 1)).toEqual({present: true, value: candidate.evaluation});
    }
    if (shape === "mixed") {
      expect(readStoredCell(result.state.calculation.cells[sheetId], 31, 2)).toEqual({present: false});
      expect(readStoredCell(result.state.calculation.cells[sheetId], 32, 2)).toEqual({present: true, value: {value: null}});
      expect(readStoredCell(result.state.calculation.cells[sheetId], 63, 2)).toEqual({present: true, value: {value: false}});
      expect(readStoredCell(result.state.calculation.cells[sheetId], 64, 2)).toEqual({present: true, value: {value: "text"}});
      expect(readStoredCell(result.state.calculation.cells[sheetId], 128, 2)).toEqual({present: true, value: {value: {kind: "error", type: "#REF!", message: ""}}});
    }
    const loaded = loadWorkbookRuntime(exported, {resultAgreement: "strict"}, () => {});
    if (loaded.status !== "loaded") throw Error(`Unexpected ${loaded.status}`);
    try {expect(loaded.report.changedCells).toBe(0); expect(loaded.runtime.snapshot().document()).toEqual(exported);}
    finally {loaded.runtime.dispose();}
    expect(runtime.read().state).toBe(base);
  } finally {runtime.dispose();}
});

it("binds the document capability to exact authored and literal owners and revokes it", () => {
  const authored = new CellStoreBuilder<AuthoredCell>(new PackedCellCodec());
  authored.add(0, 0, {content: {kind: "formula", formula: "=1"}});
  const cells = finish(authored.planFinish()), sheets = {S: {cells}}, literals = {S: null}, coordinates = {S: null};
  const feed = createDocumentFormulaFeed(sheets, literals, coordinates);
  expect(documentFormulaSources(feed, sheets, literals)).toBe(coordinates);
  expect(() => documentFormulaSources(feed, {S: {cells: null}}, literals)).toThrow("sealed sources");
  const differentLiteral = new CellStoreBuilder<CalculatedCell>(new PackedCellCodec()); differentLiteral.add(0, 1, {value: null});
  expect(() => documentFormulaSources(feed, sheets, {S: finish(differentLiteral.planFinish())})).toThrow("sealed sources");
  expect(() => documentFormulaSources({kind: "document-formula-feed"}, sheets, literals)).toThrow("sealed sources");
  releaseDocumentFormulaFeed(feed);
  expect(() => documentFormulaSources(feed, sheets, literals)).toThrow("sealed sources");
});

it("keeps ordinary literal commands and the first formula on replay, with exact history after native loading", async () => {
  const source = new WorkbookRuntime({rows: 130, cols: 2}, () => {});
  try {
    expect((await source.execute({kind: "cells.write", sheetId, writes: [{row: 64, col: 0, input: "4"}]})).status).toBe("committed");
    const prepared = prepareWorkbookLoad(source.snapshot().document(), {resultAgreement: "strict"});
    if (prepared.status !== "prepared") throw Error(prepared.message);
    const loaded = WorkbookRuntime.fromPreparedLoad(prepared.prepared, {}, () => {});
    if (loaded.status !== "loaded") throw Error(`Unexpected ${loaded.status}`);
    try {
      const runtime = loaded.runtime, before = runtime.read().state;
      const access = vi.spyOn(programStorage, "evaluateStoredScalarAt"), direct = vi.spyOn(programStorage, "readStoredDirectReferencesAt");
      try {
        const literal = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 64, col: 0, input: "7"}]});
        if (literal.status !== "committed") throw Error(literal.status);
        const edited = runtime.read().state;
        const formula = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 64, col: 1, input: "=A65*2"}]});
        if (formula.status !== "committed") throw Error(formula.status);
        const after = runtime.read().state;
        expect(runtime.snapshot().cell(sheetId, {row: 64, col: 1})?.value).toEqual({kind: "number", value: 14});
        expect(access).not.toHaveBeenCalled(); expect(direct).not.toHaveBeenCalled();
        await runtime.restore(formula.commit.history, "undo"); expect(runtime.read().state).toBe(edited);
        await runtime.restore(literal.commit.history, "undo"); expect(runtime.read().state).toBe(before);
        await runtime.restore(literal.commit.history, "redo"); expect(runtime.read().state).toBe(edited);
        await runtime.restore(formula.commit.history, "redo"); expect(runtime.read().state).toBe(after);
      } finally {access.mockRestore(); direct.mockRestore();}
      const reopened = loadWorkbookRuntime(runtime.snapshot().document(), {resultAgreement: "strict"}, () => {});
      if (reopened.status !== "loaded") throw Error(reopened.message);
      try {expect(reopened.report.changedCells).toBe(0); expect(reopened.runtime.snapshot().cell(sheetId, {row: 64, col: 1})?.value).toEqual({kind: "number", value: 14});}
      finally {reopened.runtime.dispose();}
    } finally {loaded.runtime.dispose();}
  } finally {source.dispose();}
});

it("diagnoses no authored graph expansion or temporary program roots on the scalar document path", async () => {
  const runtime = new WorkbookRuntime({rows: 130, cols: 2}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: Array.from({length: 130}, (_, row) =>
      [{row, col: 0, input: "4"}, {row, col: 1, input: `=A${row + 1}+1`}]).flat()});
    const candidate = runtime.read().state, read = PackedGraphCodec.prototype.read;
    let authoredExpansions = 0;
    const rootSpy = vi.spyOn(programRoots, "createStoredProgramRoot");
    const graphSpy = vi.spyOn(PackedGraphCodec.prototype, "read").mockImplementation(function (this: PackedGraphCodec<unknown>, ...args) {
      const result = read.call(this, ...args);
      if (result && typeof result === "object" && "content" in result) authoredExpansions++;
      return result;
    });
    try {
      const result = finish(planDocumentFormulaCalculation(candidate, createFormulaEnvironment([]), limits, budget(), candidate.calculation.formulaEvaluations));
      expect(result.status).toBe("prepared"); expect(authoredExpansions).toBe(0); expect(rootSpy).not.toHaveBeenCalled();
    } finally {rootSpy.mockRestore(); graphSpy.mockRestore();}
  } finally {runtime.dispose();}
});

it.each(["compilation", "ordering", "evaluation", "sealing"])("revokes a suspended document feed during %s on return and throw", async phase => {
  const runtime = new WorkbookRuntime({rows: 300, cols: 2}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: Array.from({length: 300}, (_, row) => ({row, col: 0, input: `=${row}+1`}))});
    const candidate = runtime.read().state;
    for (const method of ["return", "throw"]) {
      let reached = false, captured: Parameters<typeof feeds.documentFormulaSources> | undefined;
      const create = feeds.createDocumentFormulaFeed, compile = FormulaProgramCompiler.prototype.compile,
        order = formulaOrder.planFormulaOrder, scalar = programStorage.evaluateStoredScalarAt, seal = InitialCalculatedProjection.prototype.planFinishCells;
      vi.spyOn(feeds, "createDocumentFormulaFeed").mockImplementation((...args) => {
        const feed = create(...args); captured = [feed, args[0], args[1]]; return feed;
      });
      vi.spyOn(FormulaProgramCompiler.prototype, "compile").mockImplementation(function (this: FormulaProgramCompiler, ...args) {
        if (phase === "compilation") reached = true; return compile.call(this, ...args);
      });
      vi.spyOn(formulaOrder, "planFormulaOrder").mockImplementation(input => {if (phase === "ordering") reached = true; return order(input);});
      vi.spyOn(programStorage, "evaluateStoredScalarAt").mockImplementation((...args) => {if (phase === "evaluation") reached = true; return scalar(...args);});
      vi.spyOn(InitialCalculatedProjection.prototype, "planFinishCells").mockImplementation(function (this: InitialCalculatedProjection) {
        if (phase === "sealing") reached = true; return seal.call(this);
      });
      const plan = planDocumentFormulaCalculation(candidate, createFormulaEnvironment([]), limits, budget(), candidate.calculation.formulaEvaluations);
      try {
        let step = plan.next(); while (!step.done && !reached) step = plan.next();
        expect(reached).toBe(true); expect(step.done).toBe(false);
        if (!captured) throw Error("Missing document feed");
        expect(documentFormulaSources(...captured)).toBeDefined();
        if (method === "return") plan.return(undefined as never); else expect(() => plan.throw(Error("cancel feed"))).toThrow("cancel feed");
        expect(() => documentFormulaSources(...captured!)).toThrow("sealed sources");
        expect(plan.next().done).toBe(true); expect(runtime.read().state).toBe(candidate);
        expect(runtime.snapshot().cell(sheetId, {row: 299, col: 0})?.value).toEqual({kind: "number", value: 300});
      } finally {plan.return(undefined as never); vi.restoreAllMocks();}
    }
  } finally {runtime.dispose();}
});

it("completes complex expansion inside the formula scope before charging any direct edge, preserving failure precedence", async () => {
  const runtime = new WorkbookRuntime({rows: 3, cols: 2}, () => {});
  try {
    await runtime.execute({kind: "name.setFormula", name: "Rate", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=2"});
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=B1+Rate"}, {row: 0, col: 1, input: "=1"}]});
    const candidate = runtime.read().state, events: string[] = [], failure = Error("complete expansion failed"), order = formulaOrder.planFormulaOrder;
    vi.spyOn(nameDependencies, "expandNameDependencies").mockImplementation(() => {events.push("expand"); throw failure;});
    vi.spyOn(formulaOrder, "planFormulaOrder").mockImplementation(input => order({...input,
      beginFormula: () => {
        const run = input.beginFormula!();
        return work => {events.push("enter"); try {return run(work);} finally {events.push("leave");}};
      }, chargeEdge: () => {events.push("edge"); input.chargeEdge();},
    }));
    try {
      expect(() => finish(planDocumentFormulaCalculation(candidate, createFormulaEnvironment([]), limits, budget(), candidate.calculation.formulaEvaluations))).toThrow(failure);
      expect(events).toEqual(["enter", "expand", "leave"]);
      expect(runtime.read().state).toBe(candidate);
      expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 3});
    } finally {vi.restoreAllMocks();}
  } finally {runtime.dispose();}
});
