import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPasteSpecialReadModel} from "../workbook-paste-special";
import {getWorkbookCommandCatalogReadModel} from "../workbook-command-catalog";

it("says why Paste Special is unavailable: nothing copied, then an edit in progress, and none once it is available", () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    const catalogReasons = () => getWorkbookCommandCatalogReadModel(session.snapshot()).items
      .filter(item => item.id.startsWith("paste-special-")).map(item => [item.id, item.enabled, item.disabledReason ?? null]);
    expect(getWorkbookPasteSpecialReadModel(session.snapshot())).toMatchObject({enabled: false, disabledReason: "emptyClipboard"});
    expect(catalogReasons()).toEqual([
      ["paste-special-values", false, "emptyClipboard"], ["paste-special-formula", false, "emptyClipboard"],
      ["paste-special-formats", false, "emptyClipboard"], ["paste-special-validation", false, "emptyClipboard"],
      ["paste-special-column-width", false, "emptyClipboard"]]);
    session.copySelection();
    expect(getWorkbookPasteSpecialReadModel(session.snapshot())).toMatchObject({enabled: true, disabledReason: null});
    expect(catalogReasons()).toEqual([
      ["paste-special-values", true, null], ["paste-special-formula", true, null], ["paste-special-formats", true, null],
      ["paste-special-validation", true, null], ["paste-special-column-width", true, null]]);
    session.beginEdit();
    expect(getWorkbookPasteSpecialReadModel(session.snapshot())).toMatchObject({enabled: false, disabledReason: "editing"});
    expect(catalogReasons()).toEqual([
      ["paste-special-values", false, "editing"], ["paste-special-formula", false, "editing"],
      ["paste-special-formats", false, "editing"], ["paste-special-validation", false, "editing"],
      ["paste-special-column-width", false, "editing"]]);
  } finally {session.dispose();}
});

it("offers all captured modes, normalizes incompatible options and disables edits during cell editing", () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  expect(getWorkbookPasteSpecialReadModel(session.snapshot()).enabled).toBe(false);
  session.copySelection();
  const options = {mode: "values" as const, operation: "multiply" as const, skipBlanks: true, transpose: true};
  const values = getWorkbookPasteSpecialReadModel(session.snapshot(), options);
  expect(values.pasteTypeOptions.filter(option => option.enabled)).toHaveLength(5);
  expect(values.command.options.operation).toBe("multiply");
  for (const option of values.pasteTypeOptions) {
    expect(option.command).toEqual({kind: "session.pasteSpecial", options: {mode: option.mode, operation: "none", transpose: false, skipBlanks: false}});
    expect(Object.isFrozen(option.command.options)).toBe(true);
  }
  const widths = getWorkbookPasteSpecialReadModel(session.snapshot(), {...options, mode: "column-width"});
  expect(widths.command.options).toEqual({mode: "column-width", operation: "none", skipBlanks: false, transpose: false});
  expect(widths.operationOptions).toHaveLength(5);
  expect(widths.operationOptions.some(option => option.enabled)).toBe(false);
  session.beginEdit();
  expect(getWorkbookPasteSpecialReadModel(session.snapshot()).pasteTypeOptions).toHaveLength(5);
  expect(getWorkbookPasteSpecialReadModel(session.snapshot()).pasteTypeOptions.every(option => !option.enabled)).toBe(true);
  expect(values.enabled).toBe(true); session.dispose();
});

it("previews the same target as execution for transpose, tiling, axes and width clipping", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    expect(getWorkbookPasteSpecialReadModel(session.snapshot()).rangeSummary).toBeNull();
    await session.pasteText("2"); session.goTo("A1:A2"); session.copySelection();
    for (const [selection, options, label] of [
      ["D4", {mode: "values", operation: "add", transpose: true, skipBlanks: true}, "D4:E4"],
      ["D4:G5", {mode: "values", operation: "none", transpose: true, skipBlanks: false}, "D4:G5"],
      ["D4:F4", {mode: "values", operation: "none", transpose: true, skipBlanks: false}, "D4:E4"],
      ["A4:J4", {mode: "values", operation: "none", transpose: true, skipBlanks: false}, "A4:B4"],
      ["J20", {mode: "column-width", operation: "divide", transpose: true, skipBlanks: true}, "J20"],
    ] as const) {
      session.goTo(selection); const before = session.snapshot();
      const model = getWorkbookPasteSpecialReadModel(before, options);
      expect(model.rangeSummary).toEqual({source: "A1:A2", target: label}); expect(session.snapshot()).toBe(before);
      expect((await session.execute(model.command)).status).not.toBe("rejected");
      const {coordToLabel} = await import("@msheet/core/cell-address");
      const range = session.snapshot().selection.ranges[0], start = coordToLabel(range.start), end = coordToLabel(range.end);
      expect(start === end ? start : `${start}:${end}`).toBe(label);
    }
    session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 2, col: 0}, end: {row: 2, col: 0}}]});
    session.copySelection(); session.goTo("D4");
    expect(getWorkbookPasteSpecialReadModel(session.snapshot(), {mode: "values", operation: "none", transpose: true, skipBlanks: false}).rangeSummary).toEqual({source: "A1:A3", target: "D4:F4"});
  } finally {session.dispose();}
});
