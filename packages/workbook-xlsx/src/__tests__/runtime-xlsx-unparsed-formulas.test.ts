import {expect, it} from "vitest";
import {writeXlsx} from "@msheet/xlsx";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const sheet = (name: string, cells: {row: number; col: number; formula?: string; value?: number}[]) => ({
  name, visibility: "visible" as const, showGridlines: true, frozenRows: 0, frozenColumns: 0, columns: [], rows: [], merges: [],
  cells: cells.map(({row, col, formula, value}) => ({row, col,
    ...(formula === undefined ? {} : {formula: {kind: "ordinary" as const, expression: formula}}),
    value: {kind: "number" as const, value: value ?? 0}}))});
const formulas = [
  `SUMIF(S!$A:$A,"35*",S!H:H)`, "SUM(B:B)*2", "SUM('Q S'!A:B)",
  "SUM('S'!#REF!)", `SUM(A1:A3)+INDIRECT("A1:A3")`,
  `LEN("A:A")+(`, "Table1[[A]:[B]]+(", `'Q S'!B1&"10:30"+(`,
];

// A real tax workbook reported 4,926 whole-column SUMIF cells as implicit-intersection findings.
it("diagnoses unparseable cell formulas apart from implicit intersection and keeps their text", async () => {
  const bytes = await writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}], sheets: [
    sheet("Main", formulas.map((formula, row) => ({row, col: 1, formula}))),
    sheet("S", [{row: 0, col: 0, value: 35}, {row: 0, col: 7, value: 4}]), sheet("Q S", [{row: 0, col: 0, value: 1}])]});
  const imported = await new RuntimeWorkbookXlsxAdapter(options).import(bytes);
  expect(imported.diagnostics.filter(item => item.code === "unsupported-content" && item.sheetName === "Main").map(item => item.message)).toEqual([
    "3 formula(s) use whole-column references such as A:A, which msheet cannot calculate yet (for example B1, B2, B3); they and the cells that depend on them show #NAME?. Formulas were retained unchanged.",
    "3 formula(s) were not checked for legacy implicit intersection because the import could not parse them (for example B6, B7, B8); formulas were retained unchanged.",
    "1 legacy cell formula(s) use unverified implicit-intersection contexts (for example B5); formulas were retained unchanged and may calculate differently.",
  ]);
  const main = imported.document.sheets[imported.document.sheetOrder[0]].cells;
  expect(main.map(cell => cell.data.content)).toEqual(formulas.map(formula => ({kind: "formula", formula: `=${formula}`})));
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 3, col: 1})?.value).toMatchObject({kind: "error", type: "#REF!"});
  } finally {loaded.runtime.dispose();}
});
