import {expect, it} from "vitest";
import {createWorkbookSession, getWorkbookCenterAcrossRunFacts} from "@msheet/session/runtime";
import {createCenterAcrossRunWidthReader} from "../center-across-run-width";
import {createWorkbookHeaderAutoFitResolver} from "../workbook-header-auto-fit";
import {createWorkbookRowHeightResolver} from "../workbook-row-height-resolver";

it("sizes the new merge width after merge undo and unmerge redo without stale sheet indexes", async () => {
  const sheetId = "sheet-1", session = createWorkbookSession({rows: 4, cols: 4}, error => {throw error;});
  const execute = async (command: Parameters<typeof session.execute>[0]) => expect((await session.execute(command)).status).toBe("committed");
  const widths: number[] = [], host = {
    measureText: (model: {availableTextWidth: number; text: string}) => {
      if (model.text === "title") widths.push(model.availableTextWidth);
      return {width: 300, height: model.availableTextWidth < 150 ? 84 : 44};
    }, yieldExecution: async () => {},
  };
  const fit = createWorkbookHeaderAutoFitResolver(host);
  try {
    await execute({kind: "workbook.batch", commands: [
      {kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 2}}], format: {align: "centerAcrossSelection"}},
      {kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {wrapStyle: "wrap"}}]},
      {kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "title"}]},
    ]});
    session.attachRowHeightResolver(createWorkbookRowHeightResolver(host));
    const size = async (width: number, height: number, merges: number) => {
      widths.length = 0;
      const published = session.snapshot();
      expect(await fit({workbook: published.workbook, sheetId, axis: "row", bands: [{start: 1, end: 1}], isCanceled: () => false}))
        .toEqual([{index: 1, size: height}]);
      expect(widths).toEqual([width]);
      expect(Object.keys(published.workbook.sheet(sheetId).merges ?? {})).toHaveLength(merges);
      expect(session.snapshot()).toBe(published);
    };
    await size(292, 44, 0);
    await execute({kind: "cells.merge", sheetId, range: {start: {row: 1, col: 1}, end: {row: 1, col: 2}}, mode: "all", coveredContent: "discard"});
    expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({1: 84});
    await size(92, 84, 1);
    expect((await session.undo())?.status).toBe("committed");
    await size(292, 44, 0);
    expect((await session.redo())?.status).toBe("committed");
    expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({1: 84});
    await size(92, 84, 1);
    // B retains its authored alignment; discarded C remains a run boundary.
    await execute({kind: "cells.unmerge", sheetId, range: {start: {row: 1, col: 1}, end: {row: 1, col: 2}}});
    expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({1: 44});
    await size(192, 44, 0);
    expect((await session.undo())?.status).toBe("committed");
    expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({1: 84});
    await size(92, 84, 1);
    expect((await session.redo())?.status).toBe("committed");
    expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({1: 44});
    await size(192, 44, 0);
  } finally {session.dispose();}
});


it("stops each owner run at its disjoint merge including the rightmost indexed row", async () => {
  const sheetId = "sheet-1", session = createWorkbookSession({rows: 7, cols: 6}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.formatRanges", sheetId, ranges: [
        {start: {row: 0, col: 0}, end: {row: 0, col: 5}},
        {start: {row: 3, col: 0}, end: {row: 3, col: 5}},
        {start: {row: 6, col: 0}, end: {row: 6, col: 5}},
      ], format: {align: "centerAcrossSelection"}},
      {kind: "cells.write", sheetId, writes: [
        {row: 0, col: 0, input: "first"}, {row: 3, col: 0, input: "middle"}, {row: 6, col: 0, input: "last"},
      ]},
      {kind: "cells.merge", sheetId, range: {start: {row: 0, col: 1}, end: {row: 0, col: 2}}, mode: "all", coveredContent: "discard"},
      {kind: "cells.merge", sheetId, range: {start: {row: 3, col: 2}, end: {row: 3, col: 3}}, mode: "all", coveredContent: "discard"},
      {kind: "cells.merge", sheetId, range: {start: {row: 6, col: 3}, end: {row: 6, col: 4}}, mode: "all", coveredContent: "discard"},
    ]})).status).toBe("committed");
    const published = session.snapshot(), workbook = published.workbook;
    const read = createCenterAcrossRunWidthReader(workbook, sheetId, () => {});
    expect(read(0, 0)).toBe(100);
    expect(read(3, 0)).toBe(200);
    expect(read(6, 0)).toBe(300);
    expect(Object.keys(workbook.sheet(sheetId).merges ?? {})).toHaveLength(3);
    expect(workbook.nonBlankCells(sheetId, [{start: {row: 0, col: 0}, end: {row: 6, col: 5}}])).toHaveLength(3);
    expect(session.snapshot()).toBe(published);
  } finally {session.dispose();}
});

it.each(["FALSE", "0"])("a formatted centre-across follower holding %s blocks run extension", async input => {
  const sheetId = "sheet-1", session = createWorkbookSession({rows: 1, cols: 4}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 2}}],
        format: {align: "centerAcrossSelection"}},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {wrapStyle: "wrap"}}]},
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "title"}, {row: 0, col: 1, input}]},
    ]})).status).toBe("committed");
    const published = session.snapshot(), workbook = published.workbook;
    expect(workbook.cell(sheetId, {row: 0, col: 1})).toMatchObject({
      value: input === "FALSE" ? false : {kind: "number", value: 0}, format: {align: "centerAcrossSelection"},
    });
    expect(getWorkbookCenterAcrossRunFacts(workbook, sheetId, {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 2}})).toEqual([
      {row: 0, col: 0, hasContent: true, centerAcrossSelection: true, isMerged: false},
      {row: 0, col: 1, hasContent: true, centerAcrossSelection: true, isMerged: false},
      {row: 0, col: 2, hasContent: false, centerAcrossSelection: true, isMerged: false},
    ]);
    expect(createCenterAcrossRunWidthReader(workbook, sheetId, () => {})(0, 0)).toBe(100);
    const widths: number[] = [];
    const fit = createWorkbookHeaderAutoFitResolver({measureText: model => {
      widths.push(model.availableTextWidth); return {width: 300, height: model.availableTextWidth < 150 ? 84 : 44};
    }, yieldExecution: async () => {}});
    expect((await session.autoFitHeader("row", 0, fit)).status).toBe("committed");
    // The unwrapped follower is also measured at natural width (0).
    expect(widths).toEqual([92, 0]);
    expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({0: 84});
    expect(session.snapshot().workbook.nonBlankCells(sheetId, [{start: {row: 0, col: 0}, end: {row: 0, col: 3}}])).toHaveLength(2);
  } finally {session.dispose();}
});
