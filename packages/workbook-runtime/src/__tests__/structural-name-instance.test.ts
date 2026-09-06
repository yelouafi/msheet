import { expect, it } from "vitest";
import type { NamedRange } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { projectStructuralNameInstance } from "../features/structural-name-instance";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const sheets = {data: {id: "data", name: "Data"}, report: {id: "report", name: "Report"}};
const name = ownData<NamedRange>({name: "Relative", sheetId: "data", start: {row: 0, col: 0}, end: {row: 0, col: 0},
  baseCell: {row: 0, col: 0}, scope: {kind: "worksheet", sheetId: "data"}, refersTo: "=A6+Report!A6"});
it("rewrites a local name's source references without moving a caller on another sheet", () => {
  const result = projectStructuralNameInstance(name, {sheetId: "report", cell: {row: 10, col: 0}}, sheets,
    "data", "row", new AxisSplice("insert", 30, 5, 1), budget());
  expect(result).toEqual({cell: {row: 10, col: 0}, formula: "=A17+Report!A16"});
});
it("moves the caller independently from the local name's reference sheet", () => {
  const result = projectStructuralNameInstance(name, {sheetId: "report", cell: {row: 10, col: 0}}, sheets,
    "report", "row", new AxisSplice("insert", 30, 5, 1), budget());
  expect(result).toEqual({cell: {row: 11, col: 0}, formula: "=A16+Report!A17"});
  expect(projectStructuralNameInstance(name, {sheetId: "report", cell: {row: 5, col: 0}}, sheets,
    "report", "row", new AxisSplice("delete", 30, 5, 1), budget())).toBeNull();
  expect(projectStructuralNameInstance(name, {sheetId: "report", cell: {row: 5, col: 0}}, sheets,
    "data", "row", new AxisSplice("delete", 30, 5, 1), budget())?.cell.row).toBe(5);
});
it("resolves workbook-scoped names on each caller's own sheet", () => {
  const workbook = ownData({...name, scope: {kind: "workbook" as const}}), splice = new AxisSplice("insert", 30, 5, 1);
  const point = {row: 10, col: 0};
  expect(projectStructuralNameInstance(workbook, {sheetId: "data", cell: point}, sheets, "data", "row", splice, budget()))
    .toEqual({cell: {row: 11, col: 0}, formula: "=A17+Report!A16"});
  expect(projectStructuralNameInstance(workbook, {sheetId: "report", cell: point}, sheets, "data", "row", splice, budget()))
    .toEqual({cell: point, formula: "=A16+Report!A16"});
  expect(name.baseCell).toEqual({row: 0, col: 0});
});
