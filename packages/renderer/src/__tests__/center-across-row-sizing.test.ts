import {describe, expect, it} from "vitest";
import type {CellFormat} from "@msheet/core/types";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createCenterAcrossRunWidthReader} from "../center-across-run-width";
import {createWorkbookHeaderAutoFitResolver} from "../workbook-header-auto-fit";
import {createWorkbookRowHeightResolver, type WorkbookTextMeasurementViewModel} from "../workbook-row-height-resolver";

const sheetId = "sheet-1", text = "x".repeat(40);
type Path = "automatic" | "header";
async function setup(path: Path, cols = 8, owner = 0, rows = 3) {
  const session = createWorkbookSession({rows, cols}, error => {throw error;});
  const execute = async (command: Parameters<typeof session.execute>[0]) => {
    expect((await session.execute(command)).status).toBe("committed");
  };
  const format = (col: number, patch: Partial<CellFormat>, end = col) => execute({kind: "cells.formatRanges", sheetId,
    ranges: [{start: {row: 0, col}, end: {row: 0, col: end}}], format: patch});
  const width = (col: number, size: number) => execute({kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: col, size}]});
  const visible = (col: number, hidden: boolean) => execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: col, hidden}]});
  const write = (col: number, input: string) => execute({kind: "cells.write", sheetId, writes: [{row: 0, col, input}]});
  await format(owner, {align: "centerAcrossSelection"}, Math.min(cols - 1, owner + 2));
  await format(owner, {wrapStyle: "wrap"});
  if (cols === 8) {await width(0, 60); await width(1, 80);}
  const measured: WorkbookTextMeasurementViewModel[] = [];
  const measureText = (model: WorkbookTextMeasurementViewModel) => {
    measured.push(model);
    const lineHeight = parseFloat(model.style.lineHeight), size = parseFloat(model.style.fontSize);
    const lines = model.text.split(/\r?\n/).reduce((count, line) => count + Math.max(1,
      model.wrapStyle === "wrap" ? Math.ceil(line.length * 8 * size / 13 / Math.max(1, model.availableTextWidth)) : 1), 0);
    return {width: model.text.length * 8 + 8, height: 4 + lines * lineHeight};
  };
  const header = createWorkbookHeaderAutoFitResolver({measureText, yieldExecution: async () => {}});
  if (path === "automatic") session.attachRowHeightResolver(createWorkbookRowHeightResolver({measureText, yieldExecution: async () => {}}));
  const size = async (input = text) => {
    measured.length = 0;
    await write(owner, input);
    if (path === "header") expect((await session.autoFitHeader("row", 0, header)).status).toBe("committed");
  };
  const height = () => session.snapshot().workbook.sheet(sheetId).rowHeights[0] ?? 24;
  return {session, execute, format, width, visible, write, size, height, measured, header};
}

for (const path of ["automatic", "header"] as const) describe(`${path} centre-across row sizing`, () => {
  it("isolates different row blockers on adjacent and distant owner rows", async () => {
    const f = await setup(path, 8, 0, 66);
    try {
      f.measured.length = 0;
      await f.execute({kind: "workbook.batch", commands: [
        {kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 0, col: 0}, end: {row: 65, col: 2}}],
          format: {align: "centerAcrossSelection"}},
        {kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 0, col: 0}, end: {row: 65, col: 0}}],
          format: {wrapStyle: "wrap"}},
        {kind: "cells.format", sheetId, writes: [{row: 2, col: 1, format: {align: "left"}},
          {row: 64, col: 1, format: {align: "left"}}]},
        {kind: "cells.merge", sheetId, range: {start: {row: 3, col: 2}, end: {row: 3, col: 3}}, mode: "all", coveredContent: "reject"},
        {kind: "cells.write", sheetId, writes: [
          {row: 0, col: 0, input: text}, {row: 1, col: 0, input: text}, {row: 2, col: 0, input: text},
          {row: 3, col: 0, input: text}, {row: 63, col: 0, input: text}, {row: 64, col: 0, input: text}, {row: 65, col: 0, input: text},
          {row: 1, col: 2, input: "stop"}, {row: 63, col: 2, input: "stop"},
        ]},
      ]});
      if (path === "header") {
        await f.session.selectHeader(sheetId, {kind: "row", index: 0});
        for (const index of [1, 2, 3, 63, 64, 65]) await f.session.selectHeader(sheetId, {kind: "row", index}, false, true);
        expect((await f.session.autoFitHeader("row", 0, f.header)).status).toBe("committed");
      }
      const owners = f.measured.filter(model => model.text === text);
      expect(owners).toHaveLength(7);
      expect(owners.map(model => model.availableTextWidth)).toEqual([232, 132, 52, 132, 132, 52, 232]);
      const workbook = f.session.snapshot().workbook;
      expect(workbook.sheet(sheetId).rowHeights).toEqual({0: 44, 1: 64, 2: 144, 3: 64, 63: 64, 64: 144, 65: 44});
      expect(workbook.nonBlankCells(sheetId, [{start: {row: 0, col: 0}, end: {row: 65, col: 7}}])).toHaveLength(9);
    } finally {f.session.dispose();}
  });

  it("uses effective owner alignment and restores run width after removing its conditional rule", async () => {
    const f = await setup(path);
    try {
      await f.execute({kind: "conditionalFormat.create", sheetId, definition: {
        ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
        condition: {type: "formula", formula: "=TRUE"}, format: {align: "left"},
      }});
      await f.size();
      expect(f.measured).toHaveLength(1);
      expect(f.measured[0].availableTextWidth).toBe(52);
      expect(f.height()).toBe(144);
      const rules = f.session.snapshot().workbook.sheet(sheetId).conditionalFormats!;
      expect(rules).toHaveLength(1);
      expect(f.session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.format?.align).toBe("centerAcrossSelection");
      f.measured.length = 0;
      await f.execute({kind: "conditionalFormat.remove", sheetId, ruleIds: [rules[0].id]});
      if (path === "header") expect((await f.session.autoFitHeader("row", 0, f.header)).status).toBe("committed");
      expect(f.measured).toHaveLength(1);
      expect(f.measured[0].availableTextWidth).toBe(232);
      expect(f.height()).toBe(44);
      expect(f.session.snapshot().workbook.sheet(sheetId).conditionalFormats).toEqual([]);
    } finally {f.session.dispose();}
  });

  it("treats spill children as blockers and restores automatic height through exact history", async () => {
    const f = await setup(path);
    try {
      await f.execute({kind: "workbook.batch", commands: [
        {kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 2}}],
          format: {align: "centerAcrossSelection"}},
        {kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {wrapStyle: "wrap"}}]},
        {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "={1;2}"}, {row: 1, col: 0, input: text}]},
      ]});
      if (path === "header") expect((await f.session.autoFitHeader("row", 1, f.header)).status).toBe("committed");
      const owners = f.measured.filter(model => model.text === text);
      expect(owners).toHaveLength(1);
      expect(owners[0].availableTextWidth).toBe(52);
      expect(f.session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({1: 144});
      if (path === "automatic") {
        const grown = f.session.snapshot().workbook.document();
        expect(grown.results.automaticRows).toEqual([{sheetId, row: 1, baseSize: null, size: 144}]);
        f.measured.length = 0;
        await f.write(1, "");
        expect(f.measured).toHaveLength(1);
        expect(f.measured[0].availableTextWidth).toBe(232);
        expect(f.session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({1: 44});
        const cleared = f.session.snapshot().workbook.document();
        expect(cleared.results.automaticRows).toEqual([{sheetId, row: 1, baseSize: null, size: 44}]);
        expect(await f.session.undo()).toMatchObject({status: "committed"});
        expect(f.session.snapshot().workbook.document()).toEqual(grown);
        expect(await f.session.redo()).toMatchObject({status: "committed"});
        expect(f.session.snapshot().workbook.document()).toEqual(cleared);
      }
    } finally {f.session.dispose();}
  });

  it.each([
    {name: "base run with formatted blank followers", change: "none", width: 232, height: 44},
    {name: "content break in C", change: "content", width: 132, height: 64},
    {name: 'empty formula in B breaks by hasContent', change: "formula", width: 52, height: 144},
    {name: "hidden B is skipped within the run", change: "hidden", width: 152, height: 64},
    {name: "non-centre C breaks the run", change: "left", width: 132, height: 64},
    {name: "merge in C breaks the run", change: "merge", width: 132, height: 64},
    {name: "cell-level left B breaks the run", change: "leftB", width: 52, height: 144},
    {name: "conditional left B breaks the run", change: "conditionalLeft", width: 52, height: 144},
    {name: "ordinary wrapped cell uses its own width", change: "ordinary", width: 52, height: 144},
    {name: "centre-across ignores indent on the run", change: "indent", width: 232, height: 44},
  ])("$name", async ({change, width, height}) => {
    const f = await setup(path);
    try {
      if (change === "content") await f.write(2, "stop");
      if (change === "formula") await f.write(1, '=""');
      if (change === "hidden") await f.visible(1, true);
      if (change === "left") await f.format(2, {align: "left"});
      if (change === "leftB") await f.format(1, {align: "left"});
      if (change === "conditionalLeft") {
        await f.execute({kind: "conditionalFormat.create", sheetId, definition: {
          ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 1}}],
          condition: {type: "formula", formula: "=TRUE"},
          format: {align: "left"},
        }});
      }
      if (change === "ordinary") await f.format(0, {align: "left"});
      if (change === "indent") await f.format(0, {indent: 1});
      if (change === "merge") await f.execute({kind: "cells.merge", sheetId,
        range: {start: {row: 0, col: 2}, end: {row: 0, col: 3}}, mode: "all", coveredContent: "reject"});
      await f.size();
      const owners = f.measured.filter(model => model.text === text);
      expect(owners).toHaveLength(1);
      expect(owners[0].availableTextWidth).toBe(width);
      expect(f.height()).toBe(height);
      expect(f.session.snapshot().workbook.nonBlankCells(sheetId, [{start: {row: 0, col: 0}, end: {row: 0, col: 7}}]))
        .toHaveLength(change === "content" || change === "formula" ? 2 : 1);
      if (change === "none") {
        expect(f.session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})).toMatchObject({value: null, format: {align: "centerAcrossSelection"}});
        expect(f.session.snapshot().workbook.cell(sheetId, {row: 0, col: 2})).toMatchObject({value: null, format: {align: "centerAcrossSelection"}});
      }
    } finally {f.session.dispose();}
  });

  it.each([{owner: 0, width: 25592}, {owner: 298, width: 192}])("caps a whole-row run at owner $owner", async ({owner, width}) => {
    const f = await setup(path, 300, owner);
    try {
      await f.format(0, {align: "centerAcrossSelection"}, 16383);
      await f.size();
      expect(f.measured).toHaveLength(1);
      expect(f.measured[0].availableTextWidth).toBe(width);
      expect(f.height()).toBe(owner === 0 ? 24 : 44);
    } finally {f.session.dispose();}
  });

  it("keeps merged owners at the merge width", async () => {
    const f = await setup(path);
    try {
      await f.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, mode: "all", coveredContent: "discard"});
      await f.size();
      expect(f.measured).toHaveLength(1);
      expect(f.measured[0].availableTextWidth).toBe(132);
      expect(f.height()).toBe(64);
    } finally {f.session.dispose();}
  });

  it("preserves hidden-owner measurement behavior", async () => {
    const f = await setup(path);
    try {
      await f.visible(0, true); await f.size();
      if (path === "automatic") {
        expect(f.measured).toHaveLength(0); expect(f.height()).toBe(24);
      } else {
        expect(f.measured).toHaveLength(1);
        // Pre-existing width-0 behaviour: known defect deferred, not the desired height.
        expect(f.measured[0].availableTextWidth).toBe(0); expect(f.height()).toBe(6404);
      }
    } finally {f.session.dispose();}
  });

  it.each(["overflow", "clip"] as const)("keeps %s centre-across line-count height cell-local", async wrapStyle => {
    const f = await setup(path);
    try {
      await f.format(0, {wrapStyle});
      await f.size("first\nsecond");
      expect(f.height()).toBe(44);
      if (path === "header") {
        expect(f.measured).toHaveLength(1);
        expect(f.measured[0]).toMatchObject({wrapStyle: "overflow", availableTextWidth: 0});
      } else expect(f.measured).toHaveLength(0);
    } finally {f.session.dispose();}
  });

  it.each(["dataBar", "iconSet"] as const)("keeps a wrapped %s owner at its own width", async kind => {
    const f = await setup(path);
    try {
      await f.format(0, {displayFormat: '"' + text + '"'});
      await f.execute({kind: "conditionalFormat.create", sheetId, definition: {
        ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: kind === "dataBar" ? {type: "dataBar", color: "#ff0000"}
          : {type: "iconSet", iconSet: "3Arrows", thresholds: [{type: "percent", value: 33}, {type: "percent", value: 67}]}, format: {},
      }});
      await f.size("42");
      expect(f.measured).toHaveLength(1);
      expect(f.measured[0].availableTextWidth).toBe(52);
      expect(f.height()).toBe(144);
    } finally {f.session.dispose();}
  });
});

it("rescans follower content, visibility, alignment and width with exact automatic history", async () => {
  const f = await setup("automatic");
  try {
    await f.size("x".repeat(20));
    expect(f.height()).toBe(24);
    expect(f.session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({});
    await f.write(1, "stop"); expect(f.height()).toBe(84);
    const grown = f.session.snapshot().workbook.document();
    expect(grown.results.automaticRows).toEqual([{sheetId, row: 0, baseSize: null, size: 84}]);
    await f.write(1, ""); expect(f.height()).toBe(24);
    expect(f.session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({});
    expect(f.session.snapshot().workbook.document().results.automaticRows ?? []).toEqual([]);
    const cleared = f.session.snapshot().workbook.document();
    await f.session.undo(); expect(f.session.snapshot().workbook.document()).toEqual(grown);
    await f.session.redo(); expect(f.session.snapshot().workbook.document()).toEqual(cleared);
    await f.visible(1, true); expect(f.height()).toBe(44);
    await f.visible(1, false); expect(f.height()).toBe(24);
    const visible = f.session.snapshot().workbook.document();
    await f.format(1, {align: "left"}); expect(f.height()).toBe(84);
    await f.session.undo(); expect(f.session.snapshot().workbook.document()).toEqual(visible);
    await f.size(); expect(f.height()).toBe(44);
    await f.width(2, 300); expect(f.height()).toBe(24);
  } finally {f.session.dispose();}
});

it("leaves column-axis auto-fit at its natural-width literal", async () => {
  const f = await setup("header");
  try {
    await f.size(); f.measured.length = 0;
    expect((await f.session.autoFitHeader("column", 0, f.header)).status).toBe("committed");
    expect(f.measured).toHaveLength(1);
    expect(f.measured[0]).toMatchObject({wrapStyle: "overflow", availableTextWidth: 0});
    expect(f.session.snapshot().workbook.sheet(sheetId).columnWidths[0]).toBe(328);
  } finally {f.session.dispose();}
});

it.each(["automatic", "header"] as const)("%s does no extra public snapshot reads for ordinary wrapped cells", async path => {
  const f = await setup("header");
  try {
    await f.format(0, {align: "left"}); await f.write(0, text);
    const workbook = f.session.snapshot().workbook;
    let denseReads = 0, sheetReads = 0;
    const candidate = {...workbook,
      sheet: (...args: Parameters<typeof workbook.sheet>) => {sheetReads++; return workbook.sheet(...args);},
      referenceCells: (...args: Parameters<typeof workbook.referenceCells>) => {denseReads++; return workbook.referenceCells(...args);},
    };
    const host = {measureText: () => ({width: 328, height: 144}), yieldExecution: async () => {}};
    if (path === "automatic") {
      expect(await createWorkbookRowHeightResolver(host)({before: workbook, candidate, command: null, structure: [], automaticRows: [], isCanceled: () => false}))
        .toEqual({updates: [{sheetId, writes: [{index: 0, size: 144}]}], automaticRows: [{sheetId, row: 0, baseSize: null, size: 144}]});
    } else {
      expect(await createWorkbookHeaderAutoFitResolver(host)({workbook: candidate, sheetId, axis: "row", bands: [{start: 0, end: 0}], isCanceled: () => false}))
        .toEqual([{index: 0, size: 144}]);
    }
    expect(denseReads).toBe(0); expect(sheetReads).toBe(3);
  } finally {f.session.dispose();}
});

it.each([
  {path: "automatic", cols: 8, cancelYield: 3, measuredOwners: 230, width: 792},
  {path: "header", cols: 8, cancelYield: 2, measuredOwners: 230, width: 792},
  {path: "automatic", cols: 256, cancelYield: 2, measuredOwners: 25, width: 25592},
  {path: "header", cols: 256, cancelYield: 1, measuredOwners: 25, width: 25592},
] as const)("$path carries fractional cell-read work across yields ($cols columns)", async ({path, cols, cancelYield, measuredOwners, width}) => {
  const session = createWorkbookSession({rows: 260, cols}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 0, col: 0}, end: {row: 259, col: 16383}}], format: {align: "centerAcrossSelection", wrapStyle: "wrap"}},
      {kind: "cells.write", sheetId, writes: Array.from({length: 260}, (_, row) => ({row, col: 0, input: text}))},
    ]})).status).toBe("committed");
    const workbook = session.snapshot().workbook, document = workbook.document();
    let canceled = false, yields = 0;
    const widths: number[] = [];
    const host = {measureText: (model: WorkbookTextMeasurementViewModel) => {widths.push(model.availableTextWidth); return {width: 328, height: 24};},
      yieldExecution: async () => {if (++yields === cancelYield) canceled = true;}};
    if (path === "automatic") {
      expect(await createWorkbookRowHeightResolver(host)({before: workbook, candidate: workbook, command: null, structure: [], automaticRows: [], isCanceled: () => canceled}))
        .toEqual({updates: [], automaticRows: []});
    } else {
      expect(await createWorkbookHeaderAutoFitResolver(host)({workbook, sheetId, axis: "row", bands: [{start: 0, end: 259}], isCanceled: () => canceled})).toEqual([]);
    }
    // Each owner costs 1 + 7/64. The first yield carries 37/64 work,
    // so the second budget yield cancels before owner 231 is measured.
    // A 256-column run costs 1 + 255/64: cancel after 26 reads, 25 measurements.
    expect(widths).toHaveLength(measuredOwners);
    expect(new Set(widths)).toEqual(new Set([width]));
    expect(session.snapshot().workbook.document()).toEqual(document);
  } finally {session.dispose();}
});

it.each(["automatic", "header"] as const)("%s cancels at the post-run-read yield before any measurement", async path => {
  const session = createWorkbookSession({rows: 143, cols: 65}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 0, col: 0}, end: {row: 142, col: 16383}}],
        format: {align: "centerAcrossSelection", wrapStyle: "wrap"}},
      {kind: "cells.write", sheetId, writes: Array.from({length: 143}, (_, row) => ({row, col: 0, input: row < 126 ? '=""' : text}))},
    ]})).status).toBe("committed");
    const published = session.snapshot(), workbook = published.workbook;
    let canceled = false, yields = 0;
    const measured: WorkbookTextMeasurementViewModel[] = [];
    const host = {measureText: (model: WorkbookTextMeasurementViewModel) => {measured.push(model); return {width: 328, height: 44};},
      yieldExecution: async () => {if (++yields === (path === "automatic" ? 2 : 1)) canceled = true;}};
    // 126 invisible formula cells + the first visible owner + 64/64 read
    // work reach 128 only after resolving the run (before measuring it).
    if (path === "automatic") {
      expect(await createWorkbookRowHeightResolver(host)({before: workbook, candidate: workbook, command: null,
        structure: [], automaticRows: [], isCanceled: () => canceled})).toEqual({updates: [], automaticRows: []});
    } else {
      expect(await createWorkbookHeaderAutoFitResolver(host)({workbook, sheetId, axis: "row",
        bands: [{start: 0, end: 142}], isCanceled: () => canceled})).toEqual([]);
    }
    expect(canceled).toBe(true);
    expect(measured).toEqual([]);
    expect(session.snapshot()).toBe(published);
    expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({});
    expect(session.snapshot().workbook.document().results.automaticRows ?? []).toEqual([]);
  } finally {session.dispose();}
});

it("preserves capped runs and backward scans on adjacent and distant owner rows", async () => {
  const session = createWorkbookSession({rows: 66, cols: 300}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 0, col: 0}, end: {row: 65, col: 16383}}], format: {align: "centerAcrossSelection"}},
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "first"}, {row: 0, col: 298, input: "last"},
        {row: 63, col: 0, input: "edge"}, {row: 64, col: 0, input: "next"}, {row: 65, col: 0, input: "final"}]},
    ]})).status).toBe("committed");
    const workbook = session.snapshot().workbook;
    const read = createCenterAcrossRunWidthReader(workbook, sheetId, () => {});
    expect(read(0, 0)).toBe(25600);
    expect(read(0, 298)).toBe(200);
    expect(read(63, 0)).toBe(25600);
    expect(read(64, 0)).toBe(25600);
    expect(read(65, 0)).toBe(25600);
    expect(session.snapshot().workbook.nonBlankCells(sheetId, [{start: {row: 0, col: 0}, end: {row: 65, col: 299}}])).toHaveLength(5);
  } finally {session.dispose();}
});


it.each([
  {name: "reads only the owner row for a three-column run", owner: 0, end: 2, width: 300, charges: [8],
    regions: [{start: {row: 64, col: 1}, end: {row: 64, col: 8}}]},
  {name: "grows the forward window only after reaching its edge", owner: 0, end: 19, width: 2000, charges: [8, 16],
    regions: [{start: {row: 64, col: 1}, end: {row: 64, col: 8}},
      {start: {row: 64, col: 9}, end: {row: 64, col: 24}}]},
  {name: "starts backward scans with a small window", owner: 10, end: 12, width: 300, charges: [8, 8],
    regions: [{start: {row: 64, col: 2}, end: {row: 64, col: 9}},
      {start: {row: 64, col: 11}, end: {row: 64, col: 18}}]},
  {name: "grows backward windows only when scanLeft reaches their edge", owner: 30, start: 0, end: 32, width: 300, charges: [8, 16, 6, 8],
    regions: [{start: {row: 64, col: 22}, end: {row: 64, col: 29}},
      {start: {row: 64, col: 6}, end: {row: 64, col: 21}},
      {start: {row: 64, col: 0}, end: {row: 64, col: 5}},
      {start: {row: 64, col: 31}, end: {row: 64, col: 38}}]},
])("$name", async ({owner, start, end, width, charges: expectedCharges, regions: expected}) => {
  const session = createWorkbookSession({rows: 128, cols: 300}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 64, col: start ?? owner}, end: {row: 64, col: end}}],
        format: {align: "centerAcrossSelection"}},
      {kind: "cells.write", sheetId, writes: [{row: 64, col: owner, input: "title"}]},
    ]})).status).toBe("committed");
    const workbook = session.snapshot().workbook, published = session.snapshot();
    const regions: unknown[] = [], charges: number[] = [];
    const read = createCenterAcrossRunWidthReader({...workbook,
      cellLayoutFacts: (id, range) => {regions.push(range); return workbook.cellLayoutFacts(id, range);},
    }, sheetId, cellsRead => {charges.push(cellsRead);});
    expect(read(64, owner)).toBe(width);
    expect(regions).toEqual(expected);
    expect(charges).toEqual(expectedCharges);
    expect(session.snapshot()).toBe(published);
    expect(workbook.nonBlankCells(sheetId, [{start: {row: 0, col: 0}, end: {row: 127, col: 299}}])).toHaveLength(1);
  } finally {session.dispose();}
});

it("header still yields while writing dimensions after fractional run work", async () => {
  const f = await setup("header", 8, 0, 2050);
  try {
    await f.write(0, text);
    const published = f.session.snapshot(), workbook = published.workbook;
    const measured: number[] = [];
    let canceled = false;
    const resolve = createWorkbookHeaderAutoFitResolver({
      measureText: model => {measured.push(model.availableTextWidth); return {width: 328, height: 44};},
      yieldExecution: async () => {canceled = true;},
    });
    expect(await resolve({workbook, sheetId, axis: "row", bands: [{start: 0, end: 2049}], isCanceled: () => canceled})).toEqual([]);
    expect(measured).toEqual([232]);
    expect(canceled).toBe(true);
    expect(f.session.snapshot()).toBe(published);
    expect(workbook.sheet(sheetId).rowHeights).toEqual({});
  } finally {f.session.dispose();}
});
