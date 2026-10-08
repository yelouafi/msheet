import { expect, it } from "vitest";
import { prepareName } from "../features/names";
import { prepareStructuralNameBindings } from "../features/structural-name-bindings";
import { createNameFormulaReader } from "../features/name-formula-reader";
import { createFormulaEnvironment } from "../formula-environment";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const registry = createFormulaEnvironment([]);
const budget = () => createCalculationBudget(resolveCalculationLimits());
const sheets = [{id: "data", name: "Data", gridRows: 20, gridCols: 10}, {id: "report", name: "Report", gridRows: 20, gridCols: 10}];
const owners = Object.fromEntries(sheets.map(sheet => [sheet.id, sheet]));
const command = {kind: "name.setFormula" as const, name: "Relative", sheetId: "data", baseCell: {row: 0, col: 0}, refersTo: "=Data!$B6"};
function fixture() {
  const result = prepareName({}, owners, [], command, registry);
  if (result.status !== "prepared") throw Error(result.status);
  const [key, name] = Object.entries(result.names)[0];
  const formulaBindings = prepareStructuralNameBindings(name, sheets, sheets[1], "row", new AxisSplice("insert", 20, 5, 1), budget());
  return {key, names: ownData({...result.names, [key]: {...name, formulaBindings}})};
}
it("preserves a historical name on identical submissions and metadata edits", () => {
  const {key, names} = fixture();
  const same = prepareName(names, owners, [], command, registry);
  if (same.status !== "prepared") throw Error(same.status);
  expect(same.names).toBe(names);
  const edited = prepareName(names, owners, [], {...command, comment: "Updated explanation"}, registry);
  if (edited.status !== "prepared") throw Error(edited.status);
  expect(edited.names[key].formulaBindings).toEqual(names[key].formulaBindings);
  expect(edited.names[key].comment).toBe("Updated explanation");
  const reader = createNameFormulaReader(budget(), registry);
  expect(reader.resolve(edited.names[key], {sheetId: "report", cell: {row: 11, col: 0}})).toBe("=Data!$B16");
  expect(names[key].comment).toBeUndefined();
});
it.each([
  {refersTo: "=Data!$B7"}, {baseCell: {row: 1, col: 0}}, {sheetId: "report"},
])("authors fresh semantics when the definition changes: %j", change => {
  const {key, names} = fixture();
  const edited = prepareName(names, owners, [], {...command, ...change}, registry);
  if (edited.status !== "prepared") throw Error(edited.status);
  expect(edited.names[key].formulaBindings).toBeUndefined();
  expect(names[key].formulaBindings).toBeDefined();
});
it("drops formula history when replacing a name with a rectangular range", () => {
  const {key, names} = fixture();
  const edited = prepareName(names, owners, [], {kind: "name.setRange", name: command.name, sheetId: "data", start: {row: 3, col: 1}}, registry);
  if (edited.status !== "prepared") throw Error(edited.status);
  expect(edited.names[key].formulaBindings).toBeUndefined();
  expect(edited.names[key].refersTo).toBeUndefined();
});
