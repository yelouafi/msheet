import { expect, it } from "vitest";
import { readSlicerMembers } from "../features/slicer-members";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
it("bounds member reads and allocation while distinguishing blanks from text and numeric values", () => {
  const input: Parameters<typeof readSlicerMembers>[0] = {pivotId: "p", field: {id: "f", name: "Field"}, selectedMemberKeys: undefined,
    records: [{f: null}, {}, {f: undefined}, {f: "3"}, {f: {kind: "number" as const, value: 3}}]};
  const read = (limits = {}) => readSlicerMembers(input, createCalculationBudget(resolveCalculationLimits(limits)));
  expect(read().members.map(member => [member.value, member.count])).toEqual([[null, 3], ["3", 1], [{kind: "number", value: 3}, 1]]);
  expect(() => read({maxCellReads: 1})).toThrow("Calculation limit");
  expect(() => read({maxMaterializedCells: 1})).toThrow("Calculation limit");
});
