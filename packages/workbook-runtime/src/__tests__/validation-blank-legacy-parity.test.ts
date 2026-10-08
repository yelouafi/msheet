import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";

const sheetId = "sheet-1";
const create = () => createWorkbookRuntime({rows: 20, cols: 8}, () => {});
const range = (row: number, end = row, col = 0) => ({start: {row, col}, end: {row: end, col}});

it("preserves allowBlank rejection through content writes and range clearing", async () => {
  const runtime = create();
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [range(0, 2)], condition: {kind: "list", source: {kind: "literal", values: ["North"]}},
      allowBlank: false, invalidBehavior: "reject",
    }})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId,
      writes: [0, 1, 2].map(row => ({row, col: 0, input: "North"}))})).status).toBe("committed");
    const before = runtime.snapshot();
    for (const [row, command] of [
      {kind: "cells.write" as const, sheetId, writes: [{row: 0, col: 0, input: ""}]},
      {kind: "cells.clearContent" as const, sheetId, ranges: [range(1)]},
      {kind: "cells.clearContent" as const, sheetId, ranges: [range(2)]},
    ].entries()) {
      expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "dataValidation",
        validation: [{ruleId: "rule-1", behavior: "reject", row, col: 0}]});
      expect(runtime.snapshot()).toBe(before);
      expect(runtime.snapshot().cell(sheetId, {row, col: 0})?.input).toBe("North");
    }
  } finally {runtime.dispose();}
});

it("preserves original case-insensitive list acceptance and custom blank warning details", async () => {
  const runtime = create();
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [range(0, 0, 1)], condition: {kind: "list", source: {kind: "literal", values: ["North"]}},
      allowBlank: false, invalidBehavior: "warn", errorMessage: {message: "Use North."},
    }})).status).toBe("committed");
    const write = (input: string) => runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input}]});
    expect(await write("")).toMatchObject({status: "unchanged", validation: [{behavior: "warn",
      message: {message: "Use North."}, row: 0, col: 1}]});
    const accepted = await write("north");
    expect(accepted.status).toBe("committed");
    expect(accepted.validation?.length ?? 0).toBe(0);
    for (const input of ["", "South"]) {
      expect(await write(input)).toMatchObject({status: "committed", validation: [{behavior: "warn",
        message: {message: "Use North."}, row: 0, col: 1}]});
      expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.input ?? "").toBe(input);
    }
  } finally {runtime.dispose();}
});

it("preserves original checkbox clear warning and empty cell semantics", async () => {
  const runtime = create();
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [range(0, 1)], condition: {kind: "boolean"}, allowBlank: false, invalidBehavior: "warn",
      errorMessage: {message: "Use a checkbox value."},
    }})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "TRUE"}]})).status).toBe("committed");
    const before = runtime.snapshot().document();
    const cleared = await runtime.execute({kind: "cells.clearContent", sheetId, ranges: [range(0)]});
    expect(cleared).toMatchObject({status: "committed", validation: [{behavior: "warn", message: {message: "Use a checkbox value."}}]});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.input ?? "").toBe("");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value ?? null).toBeNull();
    if (cleared.status !== "committed") throw new Error("Expected clear");
    const after = runtime.snapshot().document();
    await runtime.restore(cleared.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(cleared.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it("validates original duplicate writes against their final allowed blank", async () => {
  const runtime = create();
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [range(0)], condition: {kind: "customFormula", formula: "=FALSE", formulaAnchor: {row: 0, col: 0}},
      allowBlank: true, invalidBehavior: "reject",
    }})).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.[0]?.id).toBe("rule-1");
    const before = runtime.snapshot();
    const result = await runtime.execute({kind: "cells.write", sheetId,
      writes: [{row: 0, col: 0, input: "reject me"}, {row: 0, col: 0, input: ""}]});
    expect(result.status).toBe("unchanged");
    expect(result.validation?.length ?? 0).toBe(0);
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.input ?? "").toBe("");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value ?? null).toBeNull();
  } finally {runtime.dispose();}
});
