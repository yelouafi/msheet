import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {checkMoveRangeProtection} from "../features/move-range-protection";
import type {RangeReplacementProtectionInput} from "../features/copy-range-protection";
import {CellEditor} from "../internal/cell-store";
import type {AuthoredCell} from "../model/workbook";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}};
const store = (cell?: AuthoredCell) => {
  const editor = new CellEditor<AuthoredCell>(null); if (cell) editor.set(0, 0, cell); return editor.finish().cells;
};
const cell: AuthoredCell = {content: {kind: "literal", input: "source", value: "source"}};
const replacement = (before = store(cell), after = store()): RangeReplacementProtectionInput => ({before, after, bounds, rulesChanged: false, bordersChanged: false});
const protection = {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS};
const granted = {...protection, editableRanges: [{name: "Open", ranges: [{start: bounds.topLeft, end: bounds.bottomRight}], access: {kind: "open" as const}}]};

it("checks locked source and destination cells separately using the original stores", () => {
  const source = replacement(), target = replacement(store(), store(cell));
  expect(checkMoveRangeProtection({...source, protection}, target, budget())).toMatchObject({code: "worksheetProtected", message: expect.stringContaining("source")});
  expect(checkMoveRangeProtection(source, {...target, protection}, budget())).toMatchObject({code: "worksheetProtected", message: expect.stringContaining("destination")});
  const unlockedTarget = replacement(store(), store({...cell, format: {locked: false}}));
  expect(checkMoveRangeProtection(source, {...unlockedTarget, protection}, budget())).toMatchObject({code: "worksheetProtected"});
  expect(checkMoveRangeProtection({...source, protection: granted}, {...target, protection: granted}, budget())).toBeUndefined();
});

it("requires formatting, annotation and hyperlink permissions on vacated cells as well as targets", () => {
  for (const [field, permission, value] of [
    ["format", "formatCells", {bold: true}], ["note", "editObjects", {author: "Ada", text: "note"}],
    ["hyperlink", "insertHyperlinks", {kind: "external", target: "https://example.com"}],
  ] as const) {
    const source = {...replacement(store({...cell, [field]: value})), protection: granted};
    expect(checkMoveRangeProtection(source, replacement(), budget())).toMatchObject({code: "worksheetProtected"});
    expect(checkMoveRangeProtection({...source, protection: {...granted, permissions: {...granted.permissions, [permission]: true}}},
      replacement(), budget())).toBeUndefined();
  }
  const lockedFormat = {...replacement(store({...cell, format: {locked: false}})),
    protection: {...granted, permissions: {...granted.permissions, formatCells: true}}};
  expect(checkMoveRangeProtection(lockedFormat, replacement(), budget())).toMatchObject({code: "worksheetProtected"});
  for (const change of [{rulesChanged: true}, {bordersChanged: true}])
    expect(checkMoveRangeProtection({...replacement(), ...change, protection: granted}, replacement(), budget())).toMatchObject({code: "worksheetProtected"});
});

it("does not treat automatic reference rewrites outside the footprints as manual edits", () => {
  const original = new CellEditor<AuthoredCell>(store(cell));
  original.set(5, 5, {content: {kind: "formula", formula: "=A1"}});
  const before = original.finish().cells, rewritten = new CellEditor<AuthoredCell>(before);
  rewritten.delete(0, 0); rewritten.set(5, 5, {content: {kind: "formula", formula: "=B2"}});
  expect(checkMoveRangeProtection({...replacement(before, rewritten.finish().cells), protection: granted}, replacement(), budget())).toBeUndefined();
  expect(checkMoveRangeProtection({...replacement(), protection: {...granted, editableRanges: []}}, replacement(), budget())).toMatchObject({code: "worksheetProtected"});
});

it("bounds permission scans without changing authored state", () => {
  const source = {...replacement(), protection: granted};
  expect(() => checkMoveRangeProtection(source, replacement(), createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toThrow(/maxCellReads/);
  expect(source.before).not.toBeNull(); expect(source.after).toBeNull();
});
