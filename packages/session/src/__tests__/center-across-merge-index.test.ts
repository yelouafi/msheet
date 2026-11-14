import {expect, it} from "vitest";
import {createWorkbookSession, getWorkbookCenterAcrossRunFacts} from "../runtime";

it("finds a merge starting above the owner and projects its anchor through retained history", async () => {
  const session = createWorkbookSession({rows: 6, cols: 4}, error => {throw error;});
  const sheetId = "sheet-1", bounds = {topLeft: {row: 1, col: 0}, bottomRight: {row: 1, col: 2}};
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.formatRanges", sheetId, ranges: [{start: bounds.topLeft, end: bounds.bottomRight}], format: {align: "centerAcrossSelection"}},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 1, format: {align: "right"}}]},
      {kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "title"}, {row: 0, col: 1, input: "anchor"}]},
    ]})).status).toBe("committed");
    const before = session.snapshot(), plain = [
      {row: 1, col: 0, hasContent: true, centerAcrossSelection: true, isMerged: false},
      {row: 1, col: 1, hasContent: false, centerAcrossSelection: true, isMerged: false},
      {row: 1, col: 2, hasContent: false, centerAcrossSelection: true, isMerged: false},
    ];
    expect(getWorkbookCenterAcrossRunFacts(before.workbook, sheetId, bounds)).toEqual(plain);
    expect((await session.execute({kind: "cells.merge", sheetId,
      range: {start: {row: 0, col: 1}, end: {row: 2, col: 2}}, mode: "all", coveredContent: "discard"})).status).toBe("committed");
    const merged = session.snapshot(), blocked = [
      {row: 1, col: 0, hasContent: true, centerAcrossSelection: true, isMerged: false},
      {row: 1, col: 1, hasContent: true, centerAcrossSelection: false, isMerged: true},
      {row: 1, col: 2, hasContent: true, centerAcrossSelection: false, isMerged: true},
    ];
    expect(Object.keys(merged.workbook.sheet(sheetId).merges ?? {})).toHaveLength(1);
    expect(getWorkbookCenterAcrossRunFacts(merged.workbook, sheetId, bounds)).toEqual(blocked);
    expect(getWorkbookCenterAcrossRunFacts(before.workbook, sheetId, bounds)).toEqual(plain);
    expect((await session.undo())?.status).toBe("committed");
    expect(getWorkbookCenterAcrossRunFacts(session.snapshot().workbook, sheetId, bounds)).toEqual(plain);
    expect((await session.redo())?.status).toBe("committed");
    expect(getWorkbookCenterAcrossRunFacts(session.snapshot().workbook, sheetId, bounds)).toEqual(blocked);
    // Discarded covered record formats stay discarded after unmerge.
    expect((await session.execute({kind: "cells.unmerge", sheetId, range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}})).status).toBe("committed");
    expect(getWorkbookCenterAcrossRunFacts(session.snapshot().workbook, sheetId, bounds)).toEqual([
      {row: 1, col: 0, hasContent: true, centerAcrossSelection: true, isMerged: false},
    ]);
    expect((await session.undo())?.status).toBe("committed");
    expect(getWorkbookCenterAcrossRunFacts(session.snapshot().workbook, sheetId, bounds)).toEqual(blocked);
    expect((await session.redo())?.status).toBe("committed");
    expect(getWorkbookCenterAcrossRunFacts(session.snapshot().workbook, sheetId, bounds)).toEqual([
      {row: 1, col: 0, hasContent: true, centerAcrossSelection: true, isMerged: false},
    ]);
    expect(Object.keys(session.snapshot().workbook.sheet(sheetId).merges ?? {})).toHaveLength(0);
    expect(getWorkbookCenterAcrossRunFacts(merged.workbook, sheetId, bounds)).toEqual(blocked);
  } finally {session.dispose();}
});


it("finds each of three disjoint merges in separate owner-row windows including the right subtree", async () => {
  const session = createWorkbookSession({rows: 7, cols: 6}, error => {throw error;});
  const sheetId = "sheet-1";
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
    expect(Object.keys(workbook.sheet(sheetId).merges ?? {})).toHaveLength(3);
    expect(getWorkbookCenterAcrossRunFacts(workbook, sheetId, {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 5}})).toEqual([
      {row: 0, col: 0, hasContent: true, centerAcrossSelection: true, isMerged: false},
      {row: 0, col: 1, hasContent: false, centerAcrossSelection: true, isMerged: true},
      {row: 0, col: 2, hasContent: false, centerAcrossSelection: true, isMerged: true},
      {row: 0, col: 3, hasContent: false, centerAcrossSelection: true, isMerged: false},
      {row: 0, col: 4, hasContent: false, centerAcrossSelection: true, isMerged: false},
      {row: 0, col: 5, hasContent: false, centerAcrossSelection: true, isMerged: false},
    ]);
    expect(getWorkbookCenterAcrossRunFacts(workbook, sheetId, {topLeft: {row: 3, col: 0}, bottomRight: {row: 3, col: 5}})).toEqual([
      {row: 3, col: 0, hasContent: true, centerAcrossSelection: true, isMerged: false},
      {row: 3, col: 1, hasContent: false, centerAcrossSelection: true, isMerged: false},
      {row: 3, col: 2, hasContent: false, centerAcrossSelection: true, isMerged: true},
      {row: 3, col: 3, hasContent: false, centerAcrossSelection: true, isMerged: true},
      {row: 3, col: 4, hasContent: false, centerAcrossSelection: true, isMerged: false},
      {row: 3, col: 5, hasContent: false, centerAcrossSelection: true, isMerged: false},
    ]);
    expect(getWorkbookCenterAcrossRunFacts(workbook, sheetId, {topLeft: {row: 6, col: 0}, bottomRight: {row: 6, col: 5}})).toEqual([
      {row: 6, col: 0, hasContent: true, centerAcrossSelection: true, isMerged: false},
      {row: 6, col: 1, hasContent: false, centerAcrossSelection: true, isMerged: false},
      {row: 6, col: 2, hasContent: false, centerAcrossSelection: true, isMerged: false},
      {row: 6, col: 3, hasContent: false, centerAcrossSelection: true, isMerged: true},
      {row: 6, col: 4, hasContent: false, centerAcrossSelection: true, isMerged: true},
      {row: 6, col: 5, hasContent: false, centerAcrossSelection: true, isMerged: false},
    ]);
    expect(session.snapshot()).toBe(published);
  } finally {session.dispose();}
});
